from __future__ import annotations

import datetime
import io
import json
import logging
import threading
import time
import uuid
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Callable

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

from horoshop_gifts import (
    ArticleMappings,
    CatalogIndex,
    Credentials,
    GiftPlan,
    GiftRow,
    HoroshopClient,
    HoroshopGiftsError,
    Settings,
    import_results,
    mutate_gifts,
    normalize,
    prepare_plan,
)

logger = logging.getLogger("campaign_manager")


def parse_datetime(value: str | datetime.datetime) -> datetime.datetime:
    if isinstance(value, datetime.datetime):
        return value.replace(tzinfo=None) if value.tzinfo else value
    text = normalize(value).replace("T", " ")
    # Strip any timezone suffix like +02:00 or Z for local comparison
    if "+" in text:
        text = text.split("+")[0].strip()
    if text.endswith("Z"):
        text = text[:-1].strip()

    formats = (
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%d.%m.%Y %H:%M:%S",
        "%d.%m.%Y %H:%M",
        "%Y-%m-%d",
        "%d.%m.%Y",
    )
    for fmt in formats:
        try:
            return datetime.datetime.strptime(text, fmt)
        except ValueError:
            continue
    raise ValueError(f"Невірний формат дати/часу: '{value}'. Використовуйте РРРР-ММ-ДД ГГ:ХХ або ДД.ММ.РРРР ГГ:ХХ.")


def format_display_dt(dt: datetime.datetime | str | None) -> str:
    if not dt:
        return ""
    if isinstance(dt, str):
        try:
            dt = parse_datetime(dt)
        except Exception:
            return dt
    return dt.strftime("%d.%m.%Y %H:%M")


def format_iso_dt(dt: datetime.datetime | str) -> str:
    if isinstance(dt, str):
        dt = parse_datetime(dt)
    return dt.strftime("%Y-%m-%d %H:%M:%S")


@dataclass
class CampaignLogEntry:
    timestamp: str
    message: str
    level: str = "info"  # "info" | "success" | "error" | "warning"


@dataclass
class ScheduledCampaign:
    id: str
    name: str
    start_at: str
    end_at: str
    status: str = "pending"  # "pending" | "active" | "completed" | "cancelled" | "error"
    normalize_articles: bool = True
    use_mappings: bool = True
    raw_rows: list[dict[str, str]] = field(default_factory=list)  # [{"primary": "...", "gift": "..."}]
    resolved_plans: list[dict[str, Any]] = field(default_factory=list)
    applied_items: list[dict[str, str]] = field(default_factory=list)  # [{"primary_article": "...", "gift_article": "...", "primary_display": "...", "gift_display": "..."}]
    created_at: str = field(default_factory=lambda: datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    applied_at: str | None = None
    completed_at: str | None = None
    cancelled_at: str | None = None
    error_message: str | None = None
    logs: list[dict[str, str]] = field(default_factory=list)

    def add_log(self, message: str, level: str = "info") -> None:
        entry = {
            "timestamp": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "message": message,
            "level": level,
        }
        self.logs.insert(0, entry)
        if len(self.logs) > 200:
            self.logs = self.logs[:200]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "ScheduledCampaign":
        # Filter only expected fields
        valid_keys = {
            "id", "name", "start_at", "end_at", "status", "normalize_articles",
            "use_mappings", "raw_rows", "resolved_plans", "applied_items",
            "created_at", "applied_at", "completed_at", "cancelled_at",
            "error_message", "logs"
        }
        filtered = {k: v for k, v in data.items() if k in valid_keys}
        return cls(**filtered)


class CampaignStorage:
    def __init__(self, file_path: Path) -> None:
        self.file_path = file_path
        self._lock = threading.RLock()

    def load_all(self) -> list[ScheduledCampaign]:
        with self._lock:
            if not self.file_path.exists():
                return []
            try:
                raw = json.loads(self.file_path.read_text(encoding="utf-8"))
                if not isinstance(raw, list):
                    return []
                return [ScheduledCampaign.from_dict(item) for item in raw if isinstance(item, dict)]
            except Exception as exc:
                logger.error("Failed to load campaigns from %s: %s", self.file_path, exc)
                return []

    def save_all(self, campaigns: list[ScheduledCampaign]) -> None:
        with self._lock:
            self.file_path.parent.mkdir(parents=True, exist_ok=True)
            data = [c.to_dict() for c in campaigns]
            tmp = self.file_path.with_suffix(".tmp")
            tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
            tmp.replace(self.file_path)

    def get(self, campaign_id: str) -> ScheduledCampaign | None:
        for c in self.load_all():
            if c.id == campaign_id:
                return c
        return None

    def save(self, campaign: ScheduledCampaign) -> None:
        with self._lock:
            all_c = self.load_all()
            updated = False
            for idx, c in enumerate(all_c):
                if c.id == campaign.id:
                    all_c[idx] = campaign
                    updated = True
                    break
            if not updated:
                all_c.insert(0, campaign)
            self.save_all(all_c)

    def delete(self, campaign_id: str) -> bool:
        with self._lock:
            all_c = self.load_all()
            filtered = [c for c in all_c if c.id != campaign_id]
            if len(filtered) != len(all_c):
                self.save_all(filtered)
                return True
            return False


def calculate_campaign_plan(
    raw_rows: list[dict[str, str]],
    catalog: CatalogIndex,
    normalize_articles: bool = True,
    mappings: ArticleMappings | None = None,
) -> list[GiftPlan]:
    gift_rows: list[GiftRow] = []
    seen = set()
    for idx, item in enumerate(raw_rows, start=1):
        primary = normalize(item.get("primary"))
        gift = normalize(item.get("gift"))
        if not primary or not gift:
            continue
        key = (primary.casefold(), gift.casefold())
        if key in seen:
            continue
        seen.add(key)
        gift_rows.append(GiftRow(primary, gift, idx, action="upsert"))

    if not gift_rows:
        return []
    return prepare_plan(gift_rows, catalog, normalize_articles=normalize_articles, mappings=mappings)


def countdown_info(start_dt: datetime.datetime, end_dt: datetime.datetime, status: str, now: datetime.datetime | None = None) -> dict[str, Any]:
    if now is None:
        now = datetime.datetime.now()

    if status == "completed":
        return {"badge": "Завершено", "color": "gray", "detail": "Подарунки видалено з сайту"}
    if status == "cancelled":
        return {"badge": "Скасовано", "color": "gray", "detail": "Акція скасована"}
    if status == "error":
        return {"badge": "Помилка", "color": "red", "detail": "Потрібна увага"}

    if status == "pending":
        if now < start_dt:
            delta = start_dt - now
            detail = _format_delta(delta)
            return {"badge": f"Почнеться через {detail}", "color": "blue", "detail": f"Старт: {format_display_dt(start_dt)}"}
        elif now < end_dt:
            return {"badge": "Очікує активації", "color": "amber", "detail": "Запуск найближчим часом"}
        else:
            return {"badge": "Прострочено", "color": "gray", "detail": "Час дії минув"}

    if status == "active":
        if now < end_dt:
            delta = end_dt - now
            detail = _format_delta(delta)
            return {"badge": f"Діє (ще {detail})", "color": "green", "detail": f"Автовидалення: {format_display_dt(end_dt)}"}
        else:
            return {"badge": "Видалення...", "color": "amber", "detail": "Виконується автовидалення"}

    return {"badge": status, "color": "gray", "detail": ""}


def _format_delta(delta: datetime.timedelta) -> str:
    total_seconds = int(delta.total_seconds())
    if total_seconds <= 0:
        return "0 хв"
    days = total_seconds // 86400
    hours = (total_seconds % 86400) // 3600
    minutes = (total_seconds % 3600) // 60
    parts = []
    if days > 0:
        parts.append(f"{days} дн")
    if hours > 0 or days > 0:
        parts.append(f"{hours} год")
    parts.append(f"{minutes} хв")
    return " ".join(parts[:2])


class CampaignScheduler:
    def __init__(
        self,
        storage: CampaignStorage,
        get_settings: Callable[[], Settings],
        stored_mappings: Callable[[], ArticleMappings],
        check_interval_seconds: int = 30,
    ) -> None:
        self.storage = storage
        self.get_settings = get_settings
        self.stored_mappings = stored_mappings
        self.check_interval_seconds = check_interval_seconds
        self._thread: threading.Thread | None = None
        self._stop_event = threading.Event()
        self._action_lock = threading.Lock()

    def start(self) -> None:
        if self._thread and self._thread.is_alive():
            return
        self._stop_event.clear()
        self._thread = threading.Thread(target=self._run_loop, name="CampaignScheduler", daemon=True)
        self._thread.start()
        logger.info("CampaignScheduler background thread started (interval=%ds).", self.check_interval_seconds)

    def stop(self) -> None:
        self._stop_event.set()
        if self._thread and self._thread.is_alive():
            self._thread.join(timeout=5)
        logger.info("CampaignScheduler stopped.")

    def _run_loop(self) -> None:
        while not self._stop_event.is_set():
            try:
                self.tick()
            except Exception as exc:
                logger.exception("Error in CampaignScheduler tick: %s", exc)
            self._stop_event.wait(self.check_interval_seconds)

    def tick(self) -> None:
        now = datetime.datetime.now()
        campaigns = self.storage.load_all()

        for c in campaigns:
            try:
                start_dt = parse_datetime(c.start_at)
                end_dt = parse_datetime(c.end_at)
            except Exception as exc:
                logger.error("Campaign %s has invalid date: %s", c.id, exc)
                continue

            # 1. Activation check
            if c.status == "pending":
                if start_dt <= now < end_dt:
                    logger.info("Triggering scheduled activation for campaign '%s' (ID: %s)", c.name, c.id)
                    self.activate_campaign(c.id)
                elif now >= end_dt:
                    c.status = "completed"
                    c.error_message = "Час дії акції минув без активації."
                    c.add_log("Час дії акції минув без активації (сервер був офлайн або кінцева дата в минулому).", "warning")
                    self.storage.save(c)

            # 2. Deactivation / Auto-removal check
            elif c.status == "active":
                if now >= end_dt:
                    logger.info("Triggering scheduled auto-removal for campaign '%s' (ID: %s)", c.name, c.id)
                    self.complete_campaign(c.id)

    def activate_campaign(self, campaign_id: str) -> tuple[bool, str]:
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign:
                return False, "Кампанію не знайдено."
            if campaign.status not in {"pending", "error"}:
                return False, f"Кампанія має статус '{campaign.status}', активація неможлива."

            campaign.add_log("Початок активації: експорт каталогу Хорошоп...", "info")
            self.storage.save(campaign)
            try:
                settings = self.get_settings()
                credentials = Credentials(login=settings.login, password=settings.password)
                client = HoroshopClient(settings, credentials)
                catalog = CatalogIndex.from_raw(client.export_catalog(force_refresh=True))
            except Exception as exc:
                err_msg = f"Помилка експорту каталогу Хорошоп: {exc}"
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

            # Prepare plan
            try:
                mappings = self.stored_mappings() if campaign.use_mappings else ArticleMappings.empty()
                plans = calculate_campaign_plan(
                    campaign.raw_rows,
                    catalog,
                    normalize_articles=campaign.normalize_articles,
                    mappings=mappings,
                )
            except Exception as exc:
                err_msg = f"Помилка підготовки зв'язків акції: {exc}"
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

            ready_plans = [p for p in plans if p.ready]
            for item in plans:
                if not item.ready:
                    campaign.add_log(f"{item.user_primary} → {item.user_gift}: {item.error}", "warning")
            if not ready_plans:
                err_msg = "Жоден товар із списку акції не знайдено в каталозі Хорошоп."
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

            # Group by primary product and mutate
            grouped: dict[str, list[GiftPlan]] = {}
            for item in ready_plans:
                grouped.setdefault(item.primary_article, []).append(item)

            payload: list[dict[str, Any]] = []
            applied_pairs: list[dict[str, str]] = []
            for primary_article, group in grouped.items():
                product = catalog.by_article.get(primary_article)
                if product is None:
                    continue
                new_gifts, _ = mutate_gifts(product.gifts, group)
                payload.append({"article": primary_article, "gifts": new_gifts})
                for g in group:
                    applied_pairs.append({
                        "primary_article": g.primary_article,
                        "gift_article": g.gift_article,
                        "primary_display": g.primary_display,
                        "gift_display": g.gift_display,
                    })

            # Send import to Horoshop
            campaign.add_log(f"Надсилання {len(payload)} оновлених товарів у Хорошоп...", "info")
            self.storage.save(campaign)
            api_results: dict[str, tuple[bool, str]] = {}
            try:
                for start in range(0, len(payload), settings.batch_size):
                    batch = payload[start : start + settings.batch_size]
                    api_results.update(import_results(client.import_products(batch)))
            except Exception as exc:
                campaign.add_log(f"Помилка імпорту в Хорошоп API: {exc}", "error")

            confirmed_articles = set()
            for item in payload:
                article = item["article"]
                success, message = api_results.get(article, (False, "API не повернуло результат."))
                if success:
                    confirmed_articles.add(article)
                else:
                    campaign.add_log(f"{article}: {message or 'Хорошоп відхилив оновлення.'}", "warning")

            if not confirmed_articles:
                err_msg = "Хорошоп не підтвердив оновлення жодного товару. Перегляньте журнал акції."
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

            campaign.status = "active"
            campaign.applied_at = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            campaign.applied_items = [pair for pair in applied_pairs if pair["primary_article"] in confirmed_articles]
            fail_count = len(payload) - len(confirmed_articles)
            invalid_count = len(plans) - len(ready_plans)
            warnings = []
            if fail_count:
                warnings.append(f"Хорошоп не підтвердив оновлення для {fail_count} товарів.")
            if invalid_count:
                warnings.append(f"Зв'язків з помилками перевірки: {invalid_count}.")
            campaign.error_message = " ".join(warnings) or None
            summary = f"Акцію застосовано: товарів — {len(confirmed_articles)}, зв'язків — {len(campaign.applied_items)}."
            if campaign.error_message:
                summary = f"{summary} {campaign.error_message}"
            campaign.add_log(summary, "warning" if warnings else "success")
            self.storage.save(campaign)
            logger.info("Campaign '%s': %s", campaign.name, summary)
            return True, summary

    def complete_campaign(self, campaign_id: str) -> tuple[bool, str]:
        """Automatically or manually removes gifts added by this campaign from Horoshop."""
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign:
                return False, "Кампанію не знайдено."
            if campaign.status not in {"active", "error"}:
                return False, f"Кампанія має статус '{campaign.status}', видалення не потрібне."

            settings = self.get_settings()
            credentials = Credentials(login=settings.login, password=settings.password)

            campaign.add_log("Початок автовидалення подарунків: експорт каталогу Хорошоп...", "info")
            try:
                client = HoroshopClient(settings, credentials)
                raw_catalog = client.export_catalog(force_refresh=True)
                catalog = CatalogIndex.from_raw(raw_catalog)
            except Exception as exc:
                err_msg = f"Помилка експорту каталогу для видалення: {exc}"
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

            # Find if other active campaigns share any of these gifts
            all_other_active = [
                c for c in self.storage.load_all()
                if c.id != campaign.id and c.status == "active"
            ]
            shared_pairs = set()
            for other in all_other_active:
                for item in other.applied_items:
                    shared_pairs.add((item.get("primary_article", ""), item.get("gift_article", "")))

            # Items to remove
            pairs_to_remove: list[tuple[str, str]] = []
            for item in campaign.applied_items:
                pair = (item.get("primary_article", ""), item.get("gift_article", ""))
                if not pair[0] or not pair[1]:
                    continue
                if pair in shared_pairs:
                    # Still needed by another active campaign!
                    campaign.add_log(
                        f"Подарунок {pair[1]} для товару {pair[0]} не видаляється, бо задіяний в іншій активній акції.",
                        "info"
                    )
                    continue
                pairs_to_remove.append(pair)

            if not pairs_to_remove:
                campaign.status = "completed"
                campaign.completed_at = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                campaign.add_log("Усі подарунки або вже видалені, або підтримуються іншими діючими акціями.", "success")
                self.storage.save(campaign)
                return True, "Успішно завершено."

            # Construct delete plans
            plans = [
                GiftPlan(
                    primary_display=p,
                    gift_display=g,
                    primary_article=p,
                    gift_article=g,
                    row_number=idx,
                    action="delete",
                )
                for idx, (p, g) in enumerate(pairs_to_remove, start=1)
            ]

            grouped: dict[str, list[GiftPlan]] = {}
            for item in plans:
                grouped.setdefault(item.primary_article, []).append(item)

            payload: list[dict[str, Any]] = []
            for primary_article, group in grouped.items():
                product = catalog.by_article.get(primary_article)
                if product is None:
                    continue
                new_gifts, _ = mutate_gifts(product.gifts, group)
                payload.append({"article": primary_article, "gifts": new_gifts})

            campaign.add_log(f"Видалення подарунків із {len(payload)} товарів у Хорошоп...", "info")
            try:
                api_results: dict[str, tuple[bool, str]] = {}
                for start in range(0, len(payload), settings.batch_size):
                    batch = payload[start : start + settings.batch_size]
                    api_results.update(import_results(client.import_products(batch)))

                success_count = sum(1 for success, _ in api_results.values() if success)
                fail_count = len(api_results) - success_count

                campaign.status = "completed"
                campaign.completed_at = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                campaign.error_message = None
                succ_msg = f"Успішно завершено: видалено подарунки з {success_count} товарів на сайті."
                if fail_count > 0:
                    succ_msg += f" (помилок у {fail_count} товарів)"
                campaign.add_log(succ_msg, "success")
                self.storage.save(campaign)
                logger.info("Campaign '%s' completed, gifts removed (%d products updated).", campaign.name, success_count)
                return True, succ_msg
            except Exception as exc:
                err_msg = f"Помилка видалення подарунків через Хорошоп API: {exc}"
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

    def cancel_campaign(self, campaign_id: str, remove_gifts: bool = True) -> tuple[bool, str]:
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign:
                return False, "Кампанію не знайдено."
            if campaign.status == "cancelled":
                return True, "Кампанія вже була скасована."

            if campaign.status == "active" and remove_gifts:
                campaign.add_log("Скасування акції користувачем: видалення подарунків...", "info")
                ok, msg = self.complete_campaign(campaign_id)
                # Re-fetch after complete
                campaign = self.storage.get(campaign_id) or campaign

            campaign.status = "cancelled"
            campaign.cancelled_at = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            campaign.add_log("Акція скасована користувачем.", "warning")
            self.storage.save(campaign)
            return True, "Акцію скасовано."


def build_campaign_excel(campaign: ScheduledCampaign) -> bytes:
    workbook = Workbook()

    # Sheet 1: Загальна інформація
    info_sheet = workbook.active
    info_sheet.title = "Інформація про акцію"
    info_sheet.column_dimensions["A"].width = 28
    info_sheet.column_dimensions["B"].width = 50

    header_fill = PatternFill("solid", fgColor="166534")
    info_sheet["A1"] = "Параметр"
    info_sheet["B1"] = "Значення"
    info_sheet["A1"].font = Font(bold=True, color="FFFFFF")
    info_sheet["B1"].font = Font(bold=True, color="FFFFFF")
    info_sheet["A1"].fill = header_fill
    info_sheet["B1"].fill = header_fill

    rows = [
        ("ID акції", campaign.id),
        ("Назва акції", campaign.name),
        ("Статус", campaign.status),
        ("Дата початку", format_display_dt(campaign.start_at)),
        ("Дата завершення (автовидалення)", format_display_dt(campaign.end_at)),
        ("Дата створення", format_display_dt(campaign.created_at)),
        ("Фактичний час активації", format_display_dt(campaign.applied_at) if campaign.applied_at else "—"),
        ("Фактичний час завершення", format_display_dt(campaign.completed_at) if campaign.completed_at else "—"),
        ("Враховувати базу сопоставлень", "Так" if campaign.use_mappings else "Ні"),
        ("Нормалізація артикулів", "Так" if campaign.normalize_articles else "Ні"),
        ("Кількість вхідних зв'язків", len(campaign.raw_rows)),
        ("Кількість застосованих зв'язків", len(campaign.applied_items)),
        ("Остання помилка", campaign.error_message or "—"),
    ]
    for r_idx, (param, val) in enumerate(rows, start=2):
        info_sheet.cell(row=r_idx, column=1, value=param).font = Font(bold=True)
        info_sheet.cell(row=r_idx, column=2, value=str(val))

    # Sheet 2: Товари та подарунки
    items_sheet = workbook.create_sheet("Товари та подарунки")
    headers = [
        "Артикул основного товару (сайт)",
        "Внутрішній артикул основного товару",
        "Артикул подарунка (сайт)",
        "Внутрішній артикул подарунка",
        "Статус зв'язку",
    ]
    items_sheet.append(headers)
    items_sheet.freeze_panes = "A2"
    for cell in items_sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    widths = [32, 32, 32, 32, 24]
    for idx, w in enumerate(widths, start=1):
        items_sheet.column_dimensions[items_sheet.cell(row=1, column=idx).column_letter].width = w

    items_to_display = campaign.applied_items if campaign.applied_items else [
        {
            "primary_display": p.get("primary_display", p.get("user_primary", "")),
            "primary_article": p.get("primary_article", ""),
            "gift_display": p.get("gift_display", p.get("user_gift", "")),
            "gift_article": p.get("gift_article", ""),
        }
        for p in campaign.resolved_plans
    ]

    for r_idx, item in enumerate(items_to_display, start=2):
        items_sheet.append([
            item.get("primary_display", ""),
            item.get("primary_article", ""),
            item.get("gift_display", ""),
            item.get("gift_article", ""),
            "Задіяно на сайті" if campaign.status == "active" else campaign.status,
        ])
        for c_idx in range(1, 5):
            items_sheet.cell(row=r_idx, column=c_idx).number_format = "@"

    # Sheet 3: Журнал подій
    log_sheet = workbook.create_sheet("Журнал подій")
    log_sheet.append(["Час", "Рівень", "Повідомлення"])
    log_sheet.freeze_panes = "A2"
    for cell in log_sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    log_sheet.column_dimensions["A"].width = 22
    log_sheet.column_dimensions["B"].width = 14
    log_sheet.column_dimensions["C"].width = 70

    for entry in reversed(campaign.logs):
        if isinstance(entry, str):
            log_sheet.append(["", "", entry])
            continue
        log_sheet.append([
            entry.get("timestamp", ""),
            entry.get("level", "info").upper(),
            entry.get("message", ""),
        ])

    output = io.BytesIO()
    workbook.save(output)
    workbook.close()
    return output.getvalue()
