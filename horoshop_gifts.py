from __future__ import annotations

import io
import json
import re
from dataclasses import dataclass, replace
from datetime import date, datetime
from itertools import chain
from pathlib import Path
from typing import Any
from urllib.parse import urljoin
from zipfile import BadZipFile

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException


DEFAULT_EXPORT_LIMIT = 500
CAMPAIGN_PERIOD_SHEET = "Період акції"
CATALOG_FIELDS = ["article", "article_for_display", "gifts", "brand", "parent", "alt_parent"]
GROUP_SELECTORS = {"brand", "category", "main-category", "additional-category"}
PUBLIC_LOG_PATH_JSON_PATTERN = re.compile(r'("public_log_path"\s*:\s*")(?P<value>[^"]*)(")')
MAPPING_HEADER_MARKERS = (
    "артикул",
    "article",
    "варіант",
    "вариант",
    "variant",
    "подартикул",
    "підартикул",
    "субартикул",
    "source",
    "target",
    "ключ",
)


class HoroshopGiftsError(RuntimeError):
    pass


@dataclass(frozen=True)
class Settings:
    domain: str
    host: str
    port: int
    batch_size: int
    request_timeout_seconds: int
    public_log_path: Path
    public_log_name: str
    login: str = ""
    password: str = ""
    auth_enabled: bool = True
    auth_login: str = "admin"
    auth_password: str = "Bublik44"
    images_xml_url: str = "http://176.104.6.149:8080/xml/images_export.xml"

    @property
    def public_log_file(self) -> Path:
        return self.public_log_path / self.public_log_name


@dataclass(frozen=True)
class Credentials:
    login: str = ""
    password: str = ""
    token: str = ""


@dataclass(frozen=True)
class GiftRow:
    primary_display: str
    gift_display: str
    row_number: int
    action: str = "upsert"


@dataclass(frozen=True)
class CatalogProduct:
    article: str
    article_for_display: str
    gifts: tuple[Any, ...]
    brands: tuple[str, ...] = ()
    main_categories: tuple[str, ...] = ()
    additional_categories: tuple[str, ...] = ()


@dataclass(frozen=True)
class GiftPlan:
    primary_display: str
    gift_display: str
    primary_article: str
    gift_article: str
    row_number: int
    action: str = "upsert"
    error: str = ""
    user_primary: str = ""
    user_gift: str = ""
    existing_gifts: tuple[str, ...] = ()
    updated_gifts: tuple[str, ...] = ()

    @property
    def ready(self) -> bool:
        return not self.error


@dataclass(frozen=True)
class GiftAssociation:
    primary_display: str
    gift_display: str
    primary_article: str
    gift_article: str


def normalize(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def leading_zeros_count(text: str) -> int:
    count = 0
    for character in text:
        if character == "0":
            count += 1
        else:
            break
    return count


def normalize_article_code(value: Any) -> str:
    text = normalize(value)
    if not text:
        return ""
    raw_alpha = "".join(character if character.isalnum() else "-" for character in text).strip("-")
    zeros = leading_zeros_count(raw_alpha)
    cleaned = re.sub(r"-{2,}", "-", raw_alpha)
    if zeros > 0 and not cleaned.startswith("0" * zeros):
        cleaned = ("0" * zeros) + cleaned.lstrip("0")
    return cleaned


def header_key(value: Any) -> str:
    return " ".join(normalize(value).casefold().split())


_COLOR_WORDS = frozenset((
    "black white blue green yellow red pink grey gray magenta orange purple violet silver gold brown "
    "beige cyan turquoise чорний білий синій зелений жовтий червоний рожевий сірий бежевий "
    "блакитний помаранчевий фіолетовий коричневий черный белый синий зеленый желтый "
    "красный розовый серый бежевый голубой оранжевый фиолетовый коричневый"
).split())


def _legacy_family(article: str, targets: tuple[str, ...]):
    def code(value):
        return re.sub(r"[\s_-]+", "-", value.strip().casefold())

    def color(value):
        words = code(value).split("-")
        return any(w in _COLOR_WORDS for w in words) and all(
            w in _COLOR_WORDS or w in {"dark", "light", "met", "metallic", "matt"} for w in words)

    key = code(article)
    if color(article):
        return ()
    codes = {code(value) for value in targets}
    detached_color = any(color(v) for v in targets)
    qualified_color = any(v.rsplit("-", 1)[-1] in _COLOR_WORDS for v in codes)
    family_roots = {p for p in codes if sum(v.startswith(p + "-") for v in codes) >= 2}
    if not detached_color and not qualified_color and not family_roots:
        return None
    parents = [p for p in codes if key.startswith(p + "-") and p != key]
    if parents:
        parent = max(parents, key=len)
        # Some catalogues repeat the model before the colour, e.g. S107H-S107H-Red.
        def variant(value):
            text = code(value)
            while text.startswith(parent + "-" + parent + "-"):
                text = text[len(parent) + 1:]
            return text
        return tuple(dict.fromkeys([article, *(v for v in targets if variant(v) == variant(article) and v.casefold() != article.casefold())]))
    children = [v for v in targets if code(v).startswith(key + "-")]
    if children and (detached_color or any(p != key and not p.startswith(key + "-") for p in family_roots)):
        return tuple(dict.fromkeys([article, *children]))
    if detached_color:
        # Detached colours in old files joined unrelated models. Only an exact
        # catalogue code remains actionable until explicit links are supplied.
        return (article,)
    return None


@dataclass(frozen=True)
class ArticleMappings:
    entries: dict[str, tuple[str, ...]]

    def __post_init__(self):
        folded = {}
        normalized = {}
        for source, targets in self.entries.items():
            folded.setdefault(source.casefold(), []).append(targets)
            key = normalize_article_code(source).casefold()
            normalized.setdefault((key, leading_zeros_count(key)), []).append(targets)
        object.__setattr__(self, "_folded", folded)
        object.__setattr__(self, "_normalized", normalized)

    @classmethod
    def empty(cls) -> "ArticleMappings":
        return cls({})

    def merged_with(self, other: "ArticleMappings") -> "ArticleMappings":
        combined = {source: list(targets) for source, targets in self.entries.items()}
        for source, targets in other.entries.items():
            combined.setdefault(source, []).extend(targets)
        result: dict[str, tuple[str, ...]] = {}
        for source, targets in combined.items():
            deduped = tuple(dict.fromkeys(targets))
            if any(target.casefold() != source.casefold() for target in deduped):
                result[source] = deduped
        return ArticleMappings(result)

    def targets_for(self, article: str, use_normalized: bool) -> tuple[str, ...]:
        if not self.entries:
            return (article,)
        exact = self.entries.get(article)
        if exact:
            return exact
        case_matches = self._folded.get(article.casefold(), ())
        if len(case_matches) == 1:
            return case_matches[0]
        if use_normalized:
            key = normalize_article_code(article).casefold()
            matches = self._normalized.get((key, leading_zeros_count(key)), ())
            if len(matches) == 1:
                return matches[0]
        return (article,)

    def rule_targets(self, article: str, use_normalized: bool = True) -> tuple[str, ...]:
        """Use direct rule members. A reverse edge to a broader parent is not a sibling."""
        if re.fullmatch(r"[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}", article, re.IGNORECASE):
            return (article,)
        targets = self.targets_for(article, use_normalized)
        members = {value.casefold() for value in targets} | {article.casefold()}
        # Legacy Excel exports flattened entire connected components into one row.
        # Narrow those components only when their codes give a verifiable family.
        if len(members) > 2:
            peers = [t for t in targets if t.casefold() != article.casefold()]
            dense = any({v.casefold() for v in self.targets_for(t, False)} == members for t in peers)
            if dense:
                narrowed = _legacy_family(article, targets)
                if narrowed is not None:
                    return narrowed
        result = [article]
        for target in targets:
            if target.casefold() == article.casefold():
                continue
            adjacent = {value.casefold() for value in self.targets_for(target, False)}
            if members < adjacent:
                continue
            result.append(target)
        return tuple(result)



def mapping_column_indexes(headers: tuple[Any, ...]) -> tuple[int, ...]:
    indexes = tuple(index for index, value in enumerate(headers) if normalize(value))
    if len(indexes) < 2:
        raise ValueError("У файлі сопоставлень має бути мінімум два стовпці з варіантами артикула.")
    return indexes


def is_mapping_header(row: tuple[Any, ...]) -> bool:
    return any(marker in header_key(value) for value in row for marker in MAPPING_HEADER_MARKERS)


def parse_article_mappings(data: bytes) -> ArticleMappings:
    workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        worksheet = workbook.worksheets[0]
        iterator = worksheet.iter_rows(values_only=True)
        try:
            first_row = next(iterator)
        except StopIteration as error:
            raise ValueError("Файл сопоставлень порожній.") from error
        color_columns = {i for i, label in enumerate(first_row)
                         if header_key(label) in {"колір", "цвет", "color", "colour"}}
        if header_key(first_row[0]) == "ключ правила":
            directed = {}
            for number, row in enumerate(iterator, 2):
                if not any(value is not None for value in row):
                    continue
                source = normalize(row[0])
                targets = [normalize(value) for value in row[1:] if normalize(value)]
                if not source or not targets:
                    raise ValueError(f"Рядок {number}: вкажіть ключ правила та відповідності")
                codes = [source, *targets]
                zeros = {}
                for code in codes:
                    stripped = code.lstrip("0").casefold()
                    if stripped in zeros and zeros[stripped] != code.casefold():
                        raise ValueError(f"Рядок {number}: різні початкові нулі")
                    zeros[stripped] = code.casefold()
                directed.setdefault(source, []).extend(targets)
            return ArticleMappings({key: tuple(dict.fromkeys(values)) for key, values in directed.items()})

        has_header = is_mapping_header(first_row)
        if has_header:
            column_indexes = mapping_column_indexes(first_row)
            rows = iterator
            start_row = 2
        else:
            column_indexes = tuple(range(len(first_row)))
            rows = chain((first_row,), iterator)
            start_row = 1
        mappings: dict[str, list[str]] = {}
        for row_number, row in enumerate(rows, start=start_row):
            if not row or all(value is None for value in row):
                continue
            if has_header:
                raw_articles = [
                    normalize(row[index] if index < len(row) else None)
                    for index in column_indexes
                    if normalize(row[index] if index < len(row) else None)
                ]
            else:
                raw_articles = [normalize(value) for value in row if normalize(value)]
            if has_header and color_columns:
                codes = [normalize(row[i]) for i in column_indexes if i < len(row) and i not in color_columns and normalize(row[i])]
                if not codes:
                    continue
                parent_column = next((i for i in column_indexes if "куп" in header_key(first_row[i])
                                      or header_key(first_row[i]) in {"артикул", "артикул 1с"}), None)
                base = normalize(row[parent_column]) if parent_column is not None and parent_column < len(row) else codes[0]
                raw_articles = codes + [f"{base}_{normalize(row[i])}" for i in sorted(color_columns)
                                        if base and i < len(row) and normalize(row[i])]
            unique_articles: list[str] = list(dict.fromkeys(raw_articles))
            if len(unique_articles) < 2:
                continue
            if len({a.casefold() for a in unique_articles}) < 2:
                continue
            for i in range(len(unique_articles)):
                for j in range(i + 1, len(unique_articles)):
                    a, b = unique_articles[i], unique_articles[j]
                    if a.lstrip("0") == b.lstrip("0") and a != b:
                        raise ValueError(
                            f"Рядок {row_number}: артикули «{a}» та «{b}» відрізняються лише початковими нулями (це різні бренди/товари). "
                            f"Їх заборонено зіставляти один з одним."
                        )
            for source in unique_articles:
                mappings.setdefault(source, []).extend(unique_articles)

        final_entries: dict[str, tuple[str, ...]] = {}
        for source, targets in mappings.items():
            deduped = tuple(dict.fromkeys(targets))
            if any(target.casefold() != source.casefold() for target in deduped):
                final_entries[source] = deduped

        if not final_entries:
            raise ValueError(
                "У файлі сопоставлень немає жодного корисного правила (усі рядки порожні, містять лише один артикул або однакові значення)."
            )
        return ArticleMappings(final_entries)
    finally:
        workbook.close()


def load_article_mappings(path: Path) -> ArticleMappings:
    if not path.exists():
        return ArticleMappings.empty()
    try:
        raw_entries = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as error:
        raise HoroshopGiftsError(f"Не вдалося прочитати базу сопоставлень: {path}.") from error
    if not isinstance(raw_entries, dict):
        raise HoroshopGiftsError("База сопоставлень має некоректний формат.")
    entries: dict[str, tuple[str, ...]] = {}
    for source, targets in raw_entries.items():
        source_article = normalize(source)
        if not source_article or not isinstance(targets, list):
            raise HoroshopGiftsError("База сопоставлень має некоректний формат.")
        target_articles = tuple(dict.fromkeys(normalize(target) for target in targets if normalize(target)))
        if not target_articles:
            raise HoroshopGiftsError("База сопоставлень має некоректний формат.")
        if any(target.casefold() != source_article.casefold() for target in target_articles):
            entries[source_article] = target_articles
    return ArticleMappings(entries)


def save_article_mappings(path: Path, mappings: ArticleMappings) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    serialized = {source: list(targets) for source, targets in mappings.entries.items()}
    temporary_path = path.with_suffix(path.suffix + ".tmp")
    try:
        temporary_path.write_text(json.dumps(serialized, ensure_ascii=False, indent=2), encoding="utf-8")
        temporary_path.replace(path)
    except OSError as error:
        raise HoroshopGiftsError(f"Не вдалося зберегти базу сопоставлень: {path}.") from error


def extract_clusters(mappings: ArticleMappings) -> list[list[str]]:
    visited: set[str] = set()
    clusters: list[list[str]] = []
    for source in sorted(mappings.entries.keys()):
        if source in visited:
            continue
        cluster: list[str] = []
        queue = [source]
        visited.add(source)
        while queue:
            current = queue.pop(0)
            cluster.append(current)
            for target in mappings.entries.get(current, ()):
                if target not in visited:
                    visited.add(target)
                    queue.append(target)
        if len(cluster) >= 2:
            clusters.append(sorted(cluster))
    clusters.sort(key=lambda item: item[0])
    return clusters


def endpoint_url(domain: str, endpoint: str) -> str:
    return urljoin(f"{domain.rstrip('/')}/", endpoint.lstrip("/"))


def repair_public_log_path_json(config_text: str) -> str:
    def replace_path(match: re.Match[str]) -> str:
        value = re.sub(r"(?<!\\)\\(?!\\)", lambda _: "\\\\", match.group("value"))
        return f'{match.group(1)}{value}{match.group(3)}'

    return PUBLIC_LOG_PATH_JSON_PATTERN.sub(replace_path, config_text)


def load_settings(config_file: Path) -> Settings:
    config_text = config_file.read_text(encoding="utf-8-sig")
    try:
        raw = json.loads(config_text)
    except json.JSONDecodeError as original_error:
        repaired = repair_public_log_path_json(config_text)
        if repaired == config_text:
            raise original_error
        try:
            raw = json.loads(repaired)
        except json.JSONDecodeError:
            raise original_error
        try:
            config_file.write_text(repaired, encoding="utf-8")
        except OSError:
            pass
    if not isinstance(raw, dict):
        raise ValueError("config.json must contain an object.")

    horoshop = raw.get("horoshop") or {}
    server = raw.get("server") or {}
    logging_config = raw.get("logging") or {}
    auth_config = raw.get("auth") or {}
    if not isinstance(horoshop, dict) or not isinstance(server, dict) or not isinstance(logging_config, dict):
        raise ValueError("Sections horoshop, server and logging must contain objects.")
    domain = normalize(horoshop.get("domain"))
    if not domain:
        raise ValueError("Set horoshop.domain in config.json.")

    public_log_path = Path(normalize(logging_config.get("public_log_path", "logs")) or "logs")
    if not public_log_path.is_absolute():
        public_log_path = config_file.parent / public_log_path
    public_log_name = normalize(logging_config.get("public_log_name", "horoshop_gifts.log")) or "horoshop_gifts.log"
    if Path(public_log_name).name != public_log_name:
        raise ValueError("logging.public_log_name must be a file name without a path.")

    login = normalize(horoshop.get("login"))
    password = normalize(horoshop.get("password"))

    auth_enabled = True
    auth_login = "admin"
    auth_password = "Bublik44"
    if isinstance(auth_config, dict):
        if "enabled" in auth_config:
            auth_enabled = bool(auth_config.get("enabled"))
        if normalize(auth_config.get("login")):
            auth_login = normalize(auth_config.get("login"))
        if normalize(auth_config.get("password")):
            auth_password = normalize(auth_config.get("password"))
    if (not auth_password or auth_password == "Bublik44") and normalize(raw.get("admin_password")):
        auth_password = normalize(raw.get("admin_password"))

    images_xml_url = normalize(raw.get("images_xml_url")) or "http://176.104.6.149:8080/xml/images_export.xml"

    return Settings(
        domain=domain.rstrip("/"),
        host=normalize(server.get("host", "0.0.0.0")) or "0.0.0.0",
        port=max(1, min(65535, int(server.get("port", 8094)))),
        batch_size=max(1, int(horoshop.get("batch_size", 50))),
        request_timeout_seconds=max(1, int(horoshop.get("request_timeout_seconds", 60))),
        public_log_path=public_log_path,
        public_log_name=public_log_name,
        login=login,
        password=password,
        auth_enabled=auth_enabled,
        auth_login=auth_login,
        auth_password=auth_password,
        images_xml_url=images_xml_url,
    )


def parse_action(value: Any) -> str:
    marker = normalize(value).casefold()
    if marker in {"", "ні", "нет", "no", "0"}:
        return "upsert"
    if marker in {"так", "да", "yes", "1", "видалити", "удалить", "delete"}:
        return "delete"
    raise ValueError("у колонці «Видалити (Так)» вкажіть Так або залиште її порожньою.")


def split_gift_articles(value: Any) -> list[str]:
    values = value if isinstance(value, list) else re.split(r"[;,\t\r\n]+", normalize(value))
    articles: dict[str, str] = {}
    for value in values:
        article = normalize(value)
        if article:
            articles.setdefault(article.casefold(), article)
    return list(articles.values())


def gift_rows_for_selection(primary: Any, gift: Any, row_number: int, action: str = "upsert") -> list[GiftRow]:
    gifts = split_gift_articles(gift)
    return [
        GiftRow(p, g, row_number, action)
        for p in split_gift_articles(primary)
        for g in gifts
    ]


def parse_excel_gifts(data: bytes) -> list[GiftRow]:
    rows, _, _ = read_gifts_workbook(data)
    return rows


def read_gifts_workbook(data: bytes) -> tuple[list[GiftRow], str | date | datetime | None, str | date | datetime | None]:
    try:
        workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    except (BadZipFile, InvalidFileException) as error:
        raise ValueError("Не вдалося відкрити Excel-файл. Завантажте файл у форматі .xlsx або .xlsm.") from error
    try:
        worksheet = workbook.worksheets[0]
        rows: list[GiftRow] = []
        seen: set[tuple[str, str]] = set()
        headers = {"основний товар", "артикул основного товару", "primary article", "основной товар"}
        for row_number, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
            if not row or all(value is None for value in row[:3]):
                continue
            primary = normalize(row[0] if len(row) > 0 else "")
            if primary.casefold() in headers:
                continue
            try:
                action = parse_action(row[2] if len(row) > 2 else "")
                pairs = gift_rows_for_selection(primary, row[1] if len(row) > 1 else "", row_number, action)
                if not pairs:
                    raise ValueError("вкажіть основні товари та подарунки.")
                for pair in pairs:
                    key = (pair.primary_display.casefold(), pair.gift_display.casefold())
                    if key in seen:
                        raise ValueError(f"зв'язок «{pair.primary_display} → {pair.gift_display}» повторюється.")
                    seen.add(key)
                    rows.append(pair)
            except ValueError as error:
                raise ValueError(f"Рядок {row_number}: {error}") from error
        if not rows:
            raise ValueError("Excel не містить жодного зв'язку подарунка.")
        if CAMPAIGN_PERIOD_SHEET in workbook.sheetnames:
            period = workbook[CAMPAIGN_PERIOD_SHEET]
            return rows, period["A2"].value, period["B2"].value
        return rows, None, None
    finally:
        workbook.close()


def _style_header(worksheet: Any) -> None:
    fill = PatternFill("solid", fgColor="166534")
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center")


def build_excel_template(*, campaign: bool = False) -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Подарунки"
    worksheet.append(["Артикул основного товару", "Артикул подарунка"])
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = "A1:B1"
    worksheet.column_dimensions["A"].width = 36
    worksheet.column_dimensions["B"].width = 36
    _style_header(worksheet)
    for row in range(2, 102):
        worksheet.cell(row=row, column=1).number_format = "@"
        worksheet.cell(row=row, column=2).number_format = "@"

    if campaign:
        period = workbook.create_sheet(CAMPAIGN_PERIOD_SHEET)
        period.append(["Дата й час початку", "Дата й час завершення"])
        for column in ("A", "B"):
            period.column_dimensions[column].width = 30
            period[f"{column}2"].number_format = "dd.mm.yyyy hh:mm:ss"
        _style_header(period)

    guide = workbook.create_sheet("Інструкція")
    guide.column_dimensions["A"].width = 105
    guide["A1"] = "Шаблон для призначення подарунків"
    guide["A1"].font = Font(bold=True, size=14, color="FFFFFF")
    guide["A1"].fill = PatternFill("solid", fgColor="166534")
    guide.merge_cells("A1:B1")
    instructions = [
        "На аркуші «Подарунки» введіть артикул товару та один або кілька подарунків через крапку з комою. Приклад: GIFT-01; GIFT-02.",
        "В обох колонках можна вказувати article_for_display (артикул зі сайту), внутрішній article Хорошоп або артикул із бази сопоставлень.",
        "Сервіс знаходить внутрішні артикули в експорті каталогу та передає їх Хорошопу.",
        "Наявні подарунки основного товару не стираються. Сервіс додає зв'язок для кожного вказаного подарунка.",
        "Для масового видалення вивантажте поточний список: у ньому є колонка «Видалити (Так)».",
        "В обох стовпцях можна вказувати списки та групи. Приклади: brand:LEGO; category:123; main-category:123; additional-category:123.",
    ]
    if campaign:
        instructions[-2] = "На аркуші «Період акції» заповніть рядок 2. Дати можна також задати у формі акції."
    for row, instruction in enumerate(instructions, start=3):
        guide.cell(row=row, column=1, value=instruction).alignment = Alignment(wrap_text=True, vertical="top")
        guide.row_dimensions[row].height = 32
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def build_registry_excel(associations: list[GiftAssociation]) -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Подарунки"
    worksheet.append(["Артикул основного товару", "Артикул подарунка", "Видалити (Так)"])
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = "A1:C1"
    worksheet.column_dimensions["A"].width = 36
    worksheet.column_dimensions["B"].width = 36
    worksheet.column_dimensions["C"].width = 18
    _style_header(worksheet)
    for association in associations:
        worksheet.append([association.primary_display, association.gift_display, ""])
    for row in range(2, worksheet.max_row + 1):
        worksheet.cell(row=row, column=1).number_format = "@"
        worksheet.cell(row=row, column=2).number_format = "@"
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def build_mappings_excel(mappings: ArticleMappings) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Таблиця сопоставлень"

    rules = sorted(mappings.entries.items())
    max_cols = max((1 + len(targets) for _, targets in rules), default=2)
    headers = ["Ключ правила", *(f"Відповідність {i}" for i in range(1, max_cols))]
    sheet.append(headers)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{sheet.cell(row=1, column=len(headers)).coordinate}"
    _style_header(sheet)

    for row_index, (source, targets) in enumerate(rules, start=2):
        sheet.append([source, *targets])
        for column_index in range(1, max_cols + 1):
            sheet.cell(row=row_index, column=column_index).number_format = "@"

    for column_index in range(1, max_cols + 1):
        column_letter = sheet.cell(row=1, column=column_index).column_letter
        sheet.column_dimensions[column_letter].width = 30

    register_sheet = workbook.create_sheet("Повний реєстр")
    register_headers = ["Пошуковий артикул", "Кількість відповідностей", "Всі відповідні артикули"]
    register_sheet.append(register_headers)
    register_sheet.freeze_panes = "A2"
    register_sheet.auto_filter.ref = "A1:C1"
    _style_header(register_sheet)

    for row_index, (source, targets) in enumerate(sorted(mappings.entries.items()), start=2):
        register_sheet.append([source, len(targets), ", ".join(targets)])
        register_sheet.cell(row=row_index, column=1).number_format = "@"
        register_sheet.cell(row=row_index, column=3).number_format = "@"

    register_sheet.column_dimensions["A"].width = 28
    register_sheet.column_dimensions["B"].width = 24
    register_sheet.column_dimensions["C"].width = 60

    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def build_failed_excel(failures: list[tuple[GiftPlan, str, str]]) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Не встановлено"
    headers = [
        "Статус",
        "Помилка",
        "Рядок",
        "Операція",
        "Артикул основного товару (вхідний)",
        "Артикул подарунка (вхідний)",
        "Артикул основного товару (сайт)",
        "Внутрішній артикул основного товару",
        "Артикул подарунка (сайт)",
        "Внутрішній артикул подарунка",
        "Видалити (Так)",
    ]
    sheet.append(headers)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{sheet.cell(row=1, column=len(headers)).coordinate}"
    for row_index, (plan, status, message) in enumerate(failures, start=2):
        action_label = "Видалення" if plan.action == "delete" else "Додавання"
        delete_flag = "Так" if plan.action == "delete" else ""
        sheet.append([
            status,
            message,
            plan.row_number,
            action_label,
            plan.user_primary or plan.primary_display,
            plan.user_gift or plan.gift_display,
            plan.primary_display if plan.primary_article else "",
            plan.primary_article,
            plan.gift_display if plan.gift_article else "",
            plan.gift_article,
            delete_flag,
        ])
        for col_idx in (5, 6, 7, 8, 9, 10):
            sheet.cell(row=row_index, column=col_idx).number_format = "@"

    widths = {
        "A": 16,
        "B": 52,
        "C": 10,
        "D": 16,
        "E": 32,
        "F": 32,
        "G": 32,
        "H": 32,
        "I": 32,
        "J": 32,
        "K": 18,
    }
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    _style_header(sheet)
    for row in sheet.iter_rows(min_row=2):
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def build_report_excel(entries: list[tuple[GiftPlan, str, str]]) -> bytes:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Детальний звіт подарунків"
    headers = [
        "Рядок",
        "Операція",
        "Артикул основного товару (вхідний)",
        "Артикул основного товару (сайт)",
        "Внутрішній артикул основного товару",
        "Артикул подарунка (вхідний)",
        "Артикул подарунка (сайт)",
        "Внутрішній артикул подарунка",
        "Подарунки до операції",
        "Подарунки після операції",
        "Статус",
        "Примітки",
    ]
    sheet.append(headers)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:{sheet.cell(row=1, column=len(headers)).coordinate}"

    for row_index, (plan, status, message) in enumerate(entries, start=2):
        action_label = "Видалення" if plan.action == "delete" else "Додавання"
        sheet.append([
            plan.row_number,
            action_label,
            plan.user_primary or plan.primary_display,
            plan.primary_display,
            plan.primary_article,
            plan.user_gift or plan.gift_display,
            plan.gift_display,
            plan.gift_article,
            ", ".join(plan.existing_gifts),
            ", ".join(plan.updated_gifts),
            status,
            message,
        ])
        for col_idx in (3, 4, 5, 6, 7, 8, 9, 10):
            sheet.cell(row=row_index, column=col_idx).number_format = "@"

    widths = {
        "A": 10,
        "B": 16,
        "C": 32,
        "D": 32,
        "E": 32,
        "F": 32,
        "G": 32,
        "H": 32,
        "I": 38,
        "J": 38,
        "K": 20,
        "L": 46,
    }
    for column, width in widths.items():
        sheet.column_dimensions[column].width = width
    _style_header(sheet)
    for row_cells in sheet.iter_rows(min_row=2):
        row_cells[-1].alignment = Alignment(wrap_text=True, vertical="top")
        row_cells[-3].alignment = Alignment(wrap_text=True, vertical="top")
        row_cells[-4].alignment = Alignment(wrap_text=True, vertical="top")
    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()


def gift_article(value: Any) -> str:
    if isinstance(value, dict):
        return normalize(value.get("article"))
    return normalize(value)


def catalog_labels(value: Any) -> tuple[str, ...]:
    if isinstance(value, dict):
        return tuple(label for key in ("id", "value", "ua", "ru", "uk", "en") for label in catalog_labels(value.get(key)))
    if isinstance(value, list):
        return tuple(label for entry in value for label in catalog_labels(entry))
    label = normalize(value)
    return (label,) if label and label != "0" else ()


def category_key(value: str) -> str:
    return "/".join(part.strip().casefold() for part in re.split(r"[\\/]", value) if part.strip())


def catalog_category_directory(products: list[dict[str, Any]]) -> list[dict[str, Any]]:
    categories: dict[str, dict[str, Any]] = {}
    for product in products:
        article = normalize(product.get("article"))
        if not article:
            continue
        additional = product.get("alt_parent")
        groups = (("main", [product.get("parent")]), ("additional", additional if isinstance(additional, list) else []))
        for kind, references in groups:
            for reference in references:
                if not isinstance(reference, dict):
                    continue
                category_id = normalize(reference.get("id"))
                if not category_id.isdecimal() or int(category_id) <= 0:
                    continue
                category = categories.setdefault(category_id, {"path": "", "main": set(), "additional": set()})
                if not category["path"]:
                    category["path"] = next(iter(catalog_labels(reference.get("value"))), "")
                category[kind].add(article)

    return [
        {"id": category_id, "path": category["path"], "main_count": len(category["main"]), "additional_count": len(category["additional"])}
        for category_id, category in sorted(categories.items(), key=lambda entry: int(entry[0]))
    ]


class CatalogIndex:
    def __init__(self, products: list[CatalogProduct]) -> None:
        products = [product for product in products if not is_box_copy(product.article)]
        self.products = products
        self.by_article = {product.article: product for product in products}
        self.by_display: dict[str, list[CatalogProduct]] = {}
        self.by_display_folded: dict[str, list[CatalogProduct]] = {}
        self.by_exact: dict[str, list[CatalogProduct]] = {}
        self.by_folded: dict[str, list[CatalogProduct]] = {}
        self.by_normalized: dict[str, list[CatalogProduct]] = {}
        for product in products:
            if product.article_for_display:
                self.by_display.setdefault(product.article_for_display, []).append(product)
                self.by_display_folded.setdefault(product.article_for_display.casefold(), []).append(product)
            for key in {product.article, product.article_for_display} - {""}:
                self.by_exact.setdefault(key, []).append(product)
                self.by_folded.setdefault(key.casefold(), []).append(product)
                normalized = normalize_article_code(key)
                if normalized:
                    self.by_normalized.setdefault(normalized.casefold(), []).append(product)

    @classmethod
    def from_raw(cls, raw_products: list[dict[str, Any]]) -> "CatalogIndex":
        products: list[CatalogProduct] = []
        for raw in raw_products:
            article = normalize(raw.get("article")) if isinstance(raw, dict) else ""
            if not article:
                continue
            gifts = raw.get("gifts", [])
            products.append(
                CatalogProduct(
                    article=article,
                    article_for_display=normalize(raw.get("article_for_display")),
                    gifts=tuple(gifts) if isinstance(gifts, list) else (),
                    brands=catalog_labels(raw.get("brand")),
                    main_categories=catalog_labels(raw.get("parent")),
                    additional_categories=catalog_labels(raw.get("alt_parent")),
                )
            )
        return cls(products)

    def group(self, kind: str, value: str) -> tuple[list[CatalogProduct], str]:
        key = value.casefold() if kind == "brand" else category_key(value)
        exact: dict[str, CatalogProduct] = {}
        paths: dict[str, dict[str, CatalogProduct]] = {}
        for product in self.products:
            if kind == "brand":
                aliases = (brand.casefold() for brand in product.brands)
            else:
                labels = product.main_categories if kind != "additional-category" else ()
                if kind != "main-category":
                    labels += product.additional_categories
                aliases = (category_key(label) for label in labels)
            for alias in aliases:
                if key == alias:
                    exact[product.article] = product
                elif kind != "brand" and alias.rsplit("/", 1)[-1] == key:
                    paths.setdefault(alias, {})[product.article] = product
        if exact:
            return list(exact.values()), ""
        if len(paths) == 1:
            return list(next(iter(paths.values())).values()), ""
        if paths:
            return [], f"Категорія «{value}» має кілька збігів. Вкажіть ID або повний шлях."
        return [], f"Для «{kind}:{value}» у каталозі немає товарів."

    def resolve(self, value: str, use_normalized: bool = False) -> tuple[CatalogProduct | None, str]:
        display_exact = list({item.article: item for item in self.by_display.get(value, [])}.values())
        if len(display_exact) == 1:
            return display_exact[0], ""
        if len(display_exact) > 1:
            return None, f"Артикул відображення '{value}' не є унікальним."

        exact = list({item.article: item for item in self.by_exact.get(value, [])}.values())
        if len(exact) == 1:
            return exact[0], ""
        if len(exact) > 1:
            return None, f"Артикул відображення '{value}' не є унікальним."

        display_folded = list({item.article: item for item in self.by_display_folded.get(value.casefold(), [])}.values())
        if len(display_folded) == 1:
            return display_folded[0], ""
        if len(display_folded) > 1:
            return None, f"Артикул відображення '{value}' не є унікальним."

        folded = list({item.article: item for item in self.by_folded.get(value.casefold(), [])}.values())
        if len(folded) == 1:
            return folded[0], ""
        if len(folded) > 1:
            return None, f"Артикул відображення '{value}' не є унікальним."

        if use_normalized:
            norm_val = normalize_article_code(value)
            zeros = leading_zeros_count(norm_val)
            normalized = norm_val.casefold()
            candidates = self.by_normalized.get(normalized, [])
            valid_candidates: list[CatalogProduct] = []
            for item in candidates:
                for key in {item.article, item.article_for_display} - {""}:
                    norm_k = normalize_article_code(key)
                    if norm_k.casefold() == normalized and leading_zeros_count(norm_k) == zeros:
                        valid_candidates.append(item)
                        break
            normalized_matches = list({item.article: item for item in valid_candidates}.values())
            if len(normalized_matches) == 1:
                return normalized_matches[0], ""
            if len(normalized_matches) > 1:
                return None, f"Нормалізований артикул '{norm_val}' для '{value}' не є унікальним."

        return None, f"Артикул відображення '{value}' не знайдений у каталозі."

    def resolve_display(self, value: str, use_normalized: bool = False) -> tuple[CatalogProduct | None, str]:
        return self.resolve(value, use_normalized=use_normalized)

    def display_for_article(self, article: str) -> str:
        product = self.by_article.get(article)
        if product is None:
            return article
        return product.article_for_display or product.article

    def associations(self) -> list[GiftAssociation]:
        pairs: list[GiftAssociation] = []
        for primary in self.products:
            for raw_gift in primary.gifts:
                article = gift_article(raw_gift)
                if not article:
                    continue
                gift = self.by_article.get(article)
                pairs.append(
                    GiftAssociation(
                        primary_display=primary.article_for_display or primary.article,
                        gift_display=(gift.article_for_display or gift.article) if gift else article,
                        primary_article=primary.article,
                        gift_article=article,
                    )
                )
        return sorted(pairs, key=lambda pair: (pair.primary_display.casefold(), pair.gift_display.casefold()))


def _resolve_targets(
    raw_value: str,
    catalog: CatalogIndex,
    normalize_articles: bool,
    mappings: ArticleMappings,
) -> tuple[list[CatalogProduct], str, bool]:
    kind, _, value = raw_value.partition(":")
    kind = kind.strip().casefold()
    if kind in GROUP_SELECTORS:
        products, error = catalog.group(kind, value.strip())
        return products, error, True
    targets = mappings.rule_targets(raw_value, normalize_articles)
    mapped = len(targets) > 1 or (len(targets) == 1 and targets[0] != raw_value)
    products: dict[str, CatalogProduct] = {}
    errors: list[str] = []
    for target in targets:
        product, error = catalog.resolve(target, use_normalized=normalize_articles)
        if product is not None:
            products[product.article] = product
        elif error and "не знайдений у каталозі" not in error:
            errors.append(error)
    if not products:
        if errors:
            return [], errors[0], mapped
        if mapped:
            return [], f"Жоден варіант артикула для '{raw_value}' не знайдений у каталозі.", mapped
        return [], f"Артикул відображення '{raw_value}' не знайдений у каталозі.", mapped
    return list(products.values()), "", mapped


def _format_gift_list(raw_gifts: tuple[Any, ...] | list[Any], catalog: CatalogIndex) -> tuple[str, ...]:
    result: list[str] = []
    for item in raw_gifts:
        art = gift_article(item)
        if art:
            result.append(catalog.display_for_article(art))
    return tuple(result)


def prepare_plan(
    rows: list[GiftRow],
    catalog: CatalogIndex,
    normalize_articles: bool = False,
    mappings: ArticleMappings | None = None,
    *,
    include_gift_lists: bool = True,
) -> list[GiftPlan]:
    active_mappings = mappings or ArticleMappings.empty()
    plan: list[GiftPlan] = []
    seen_pairs: set[tuple[str, str, str]] = set()
    existing_by_primary: dict[str, tuple[str, ...]] = {}
    resolved: dict[str, tuple[list[CatalogProduct], str, bool]] = {}

    def targets(value: str) -> tuple[list[CatalogProduct], str, bool]:
        if value not in resolved:
            resolved[value] = _resolve_targets(value, catalog, normalize_articles, active_mappings)
        return resolved[value]

    for row in rows:
        primaries, primary_error, primary_mapped = targets(row.primary_display)
        if primary_error:
            plan.append(
                GiftPlan(
                    primary_display=row.primary_display,
                    gift_display=row.gift_display,
                    primary_article="",
                    gift_article="",
                    row_number=row.row_number,
                    action=row.action,
                    error=primary_error,
                    user_primary=row.primary_display,
                    user_gift=row.gift_display,
                )
            )
            continue

        gifts, gift_error, gift_mapped = targets(row.gift_display)
        if gift_error:
            single_primary_article = primaries[0].article if len(primaries) == 1 else ""
            plan.append(
                GiftPlan(
                    primary_display=row.primary_display,
                    gift_display=row.gift_display,
                    primary_article=single_primary_article,
                    gift_article="",
                    row_number=row.row_number,
                    action=row.action,
                    error=gift_error,
                    user_primary=row.primary_display,
                    user_gift=row.gift_display,
                )
            )
            continue

        multi_expanded = len(primaries) > 1 or len(gifts) > 1 or primary_mapped or gift_mapped
        row_plans: list[GiftPlan] = []
        same_product_skipped = False

        for primary in primaries:
            for gift in gifts:
                if primary.article == gift.article:
                    same_product_skipped = True
                    continue
                pair_key = (primary.article, gift.article, row.action)
                if pair_key in seen_pairs:
                    continue
                seen_pairs.add(pair_key)

                primary_disp = (
                    (primary.article_for_display or primary.article)
                    if multi_expanded
                    else row.primary_display
                )
                gift_disp = (
                    (gift.article_for_display or gift.article)
                    if multi_expanded
                    else row.gift_display
                )
                if include_gift_lists and primary.article not in existing_by_primary:
                    existing_by_primary[primary.article] = _format_gift_list(primary.gifts, catalog)
                existing_display = existing_by_primary.get(primary.article, ())
                row_plans.append(
                    GiftPlan(
                        primary_display=primary_disp,
                        gift_display=gift_disp,
                        primary_article=primary.article,
                        gift_article=gift.article,
                        row_number=row.row_number,
                        action=row.action,
                        error="",
                        user_primary=row.primary_display,
                        user_gift=row.gift_display,
                        existing_gifts=existing_display,
                        updated_gifts=existing_display,
                    )
                )

        if not row_plans and same_product_skipped:
            primary = primaries[0]
            gift = gifts[0]
            plan.append(
                GiftPlan(
                    primary_display=row.primary_display,
                    gift_display=row.gift_display,
                    primary_article=primary.article,
                    gift_article=gift.article,
                    row_number=row.row_number,
                    action=row.action,
                    error="Основний товар і подарунок не можуть бути одним товаром.",
                    user_primary=row.primary_display,
                    user_gift=row.gift_display,
                )
            )
        else:
            plan.extend(row_plans)

    if not include_gift_lists:
        return plan

    grouped_ready: dict[str, list[GiftPlan]] = {}
    for item in plan:
        if item.ready:
            grouped_ready.setdefault(item.primary_article, []).append(item)

    updated_by_primary: dict[str, tuple[str, ...]] = {}
    for primary_article, group in grouped_ready.items():
        product = catalog.by_article.get(primary_article)
        if product is not None:
            mutated, _ = mutate_gifts(product.gifts, group)
            updated_by_primary[primary_article] = _format_gift_list(mutated, catalog)

    return [
        replace(item, updated_gifts=updated_by_primary.get(item.primary_article, item.existing_gifts))
        if item.ready
        else item
        for item in plan
    ]


def mutate_gifts(existing: tuple[Any, ...], plans: list[GiftPlan]) -> tuple[list[Any], dict[tuple[str, str], str]]:
    gifts = dict(enumerate(existing))
    positions_by_article: dict[str, list[int]] = {}
    for index, value in gifts.items():
        positions_by_article.setdefault(gift_article(value).casefold(), []).append(index)
    next_position = len(gifts)
    messages: dict[tuple[str, str], str] = {}
    for plan in plans:
        key = plan.gift_article.casefold()
        positions = positions_by_article.get(key)
        row_key = (plan.primary_article, plan.gift_article)
        if plan.action == "delete":
            if positions:
                for index in positions:
                    del gifts[index]
                del positions_by_article[key]
                messages[row_key] = "Подарунок буде видалено."
            else:
                messages[row_key] = "Цей подарунок не був призначений товару."
        elif positions:
            messages[row_key] = "Подарунок уже призначений товару."
        else:
            gifts[next_position] = plan.gift_article
            positions_by_article[key] = [next_position]
            next_position += 1
            messages[row_key] = "Подарунок буде додано."
    return list(gifts.values()), messages


class HoroshopClient:
    def __init__(self, settings: Settings, credentials: Credentials) -> None:
        self.settings = settings
        self.credentials = credentials
        self.session = requests.Session()
        self._token = credentials.token

    def _post(self, endpoint: str, payload: dict[str, Any]) -> dict[str, Any]:
        try:
            response = self.session.post(
                endpoint_url(self.settings.domain, endpoint),
                json=payload,
                timeout=self.settings.request_timeout_seconds,
            )
            response.raise_for_status()
            data = response.json()
        except requests.RequestException as error:
            raise HoroshopGiftsError(f"Horoshop API request failed: {error}") from error
        except ValueError as error:
            raise HoroshopGiftsError("Horoshop API returned a non-JSON response.") from error
        if not isinstance(data, dict):
            raise HoroshopGiftsError("Horoshop API returned an invalid JSON response.")
        if str(data.get("status", "")).upper() in {"ERROR", "EXCEPTION"}:
            raise HoroshopGiftsError(str(data))
        return data

    def token(self) -> str:
        if self._token:
            return self._token
        login_val = self.credentials.login or self.settings.login
        password_val = self.credentials.password or self.settings.password
        if not login_val or not password_val:
            raise HoroshopGiftsError("Вкажіть логін і пароль API або чинний токен.")
        response = self._post("/api/auth/", {"login": login_val, "password": password_val})
        token = response.get("response", {}).get("token")
        if not token:
            raise HoroshopGiftsError("Хорошоп не повернув токен авторизації.")
        self._token = str(token)
        return self._token

    def export_catalog(self, force_refresh: bool = False) -> list[dict[str, Any]]:
        try:
            from exporthub_bridge import ExportHubBridge, ExportHubUnavailableError
            bridge = ExportHubBridge(client_name="gift_Horoshop", hub_url="http://10.10.100.3:8111", enabled=True)
            try:
                prods, _meta = bridge.fetch_catalog(
                    export_type="light",
                    max_age_seconds=None if force_refresh else 3600,
                    force=force_refresh,
                    fields=CATALOG_FIELDS,
                    trigger="manual" if force_refresh else "auto",
                )
                return [item for item in prods if isinstance(item, dict)]
            except ExportHubUnavailableError as exc:
                bridge.notify_fallback(reason=str(exc), export_type="light")
        except ImportError:
            pass
        return self._export_direct()

    def export_campaign_catalog(self, *, fresh: bool = False) -> list[dict[str, Any]]:
        if fresh:
            return self._export_direct()
        return export_cached_catalog(CATALOG_FIELDS)

    def _export_direct(self, articles: list[str] | None = None) -> list[dict[str, Any]]:
        offset = 0
        products: list[dict[str, Any]] = []
        while True:
            response = self._post(
                "/api/catalog/export/",
                {
                    "token": self.token(),
                    "offset": offset,
                    "limit": DEFAULT_EXPORT_LIMIT,
                    "includedParams": CATALOG_FIELDS[1:],
                    **({"expr": {"article": articles}} if articles else {}),
                },
            )
            nested = response.get("response")
            page = nested.get("products") if isinstance(nested, dict) else response.get("products")
            if articles and page is None and str(response.get("status", "")).upper() == "EMPTY":
                return products
            if not isinstance(page, list):
                raise HoroshopGiftsError("Експорт каталогу не містить товарів.")
            products.extend(item for item in page if isinstance(item, dict))
            if len(page) < DEFAULT_EXPORT_LIMIT or (articles and len(products) >= len(articles)):
                return products
            offset += DEFAULT_EXPORT_LIMIT

    def export_products(self, articles: list[str]) -> list[dict[str, Any]]:
        return [
            product
            for start in range(0, len(articles), DEFAULT_EXPORT_LIMIT)
            for product in self._export_direct(articles[start : start + DEFAULT_EXPORT_LIMIT])
        ]

    def import_products(self, products: list[dict[str, Any]]) -> dict[str, Any]:
        originals, skipped = [], []
        for product in products:
            article = normalize(product.get("article"))
            if is_box_copy(article):
                skipped.append({"article": article, "info": [{"code": 1, "message": "Подарунки копії оновлює BOX-DAMAGE."}]})
            else:
                originals.append(product)
        result = (self._post("/api/catalog/import/", {"token": self.token(), "products": originals})
                  if originals else {"status": "OK", "response": {"log": []}})
        if skipped:
            response = result.get("response") or {}
            result["response"] = {**response, "log": [*(response.get("log") or []), *skipped]}
        return result


def is_box_copy(article: Any) -> bool:
    return normalize(article).upper().endswith("-BOX-DMG")


def export_cached_catalog(fields: list[str]) -> list[dict[str, Any]]:
    from exporthub_bridge import ExportHubBridge, ExportHubUnavailableError

    try:
        products, _ = ExportHubBridge(client_name="gift_Horoshop").fetch_catalog(
            fields=fields, cache_only=True, max_age_seconds=None,
        )
    except ExportHubUnavailableError as error:
        raise HoroshopGiftsError(f"Збережений експорт Хаба недоступний: {error}") from error
    return [product for product in products if isinstance(product, dict) and not is_box_copy(product.get("article"))]


def import_results(response: dict[str, Any]) -> dict[str, tuple[bool, str]]:
    status = str(response.get("status", "")).upper()
    nested = response.get("response")
    log_items = nested.get("log", []) if isinstance(nested, dict) else []
    results: dict[str, tuple[bool, str]] = {}
    if not isinstance(log_items, list):
        return results
    for entry in log_items:
        if not isinstance(entry, dict):
            continue
        article = normalize(entry.get("article"))
        info = entry.get("info", [])
        codes: list[Any] = []
        messages: list[str] = []
        if isinstance(info, list):
            for item in info:
                if isinstance(item, dict):
                    codes.append(item.get("code"))
                    messages.append(normalize(item.get("message")))
        results[article] = (0 in codes or (status == "OK" and not codes), "; ".join(message for message in messages if message))
    return results
