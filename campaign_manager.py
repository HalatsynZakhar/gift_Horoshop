from __future__ import annotations

import datetime
import io
import json
import logging
import threading
import time
import uuid
from dataclasses import asdict, dataclass, field, fields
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
    gift_article,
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
    frozen_plan: bool = False
    fresh_export: bool = False
    raw_rows: list[dict[str, str]] = field(default_factory=list)  # [{"primary": "...", "gift": "..."}]
    resolved_plans: list[dict[str, Any]] = field(default_factory=list)
    applied_items: list[dict[str, Any]] = field(default_factory=list)
    article_end_at: dict[str, str] = field(default_factory=dict)
    article_states: dict[str, str] = field(default_factory=dict)
    cleanup_retry_at: str | None = None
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

    def open_articles(self) -> set[str]:
        if self.status in {"completed", "cancelled"}:
            return set()
        items = self.applied_items or [item for item in self.resolved_plans if item.get("status", "ready") == "ready"]
        return {item["primary_article"] for item in items if item.get("primary_article")} - self.article_states.keys()

    def end_for(self, article: str) -> datetime.datetime:
        return parse_datetime(self.article_end_at.get(article, self.end_at))

    def effective_end(self) -> datetime.datetime:
        return max((self.end_for(article) for article in self.open_articles()), default=parse_datetime(self.end_at))

    def active_items(self) -> list[dict[str, Any]]:
        if self.status not in {"active", "error"}:
            return []
        return [item for item in self.applied_items if item["primary_article"] not in self.article_states]

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "ScheduledCampaign":
        valid_keys = {entry.name for entry in fields(cls)}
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
    return prepare_plan(gift_rows, catalog, normalize_articles=normalize_articles, mappings=mappings, include_gift_lists=False)


def frozen_campaign_plan(campaign: ScheduledCampaign) -> list[GiftPlan]:
    return [
        GiftPlan(
            primary_display=item.get("primary_display", ""), gift_display=item.get("gift_display", ""),
            primary_article=item.get("primary_article", ""), gift_article=item.get("gift_article", ""),
            row_number=item.get("row_number", 0), user_primary=item.get("user_primary", ""),
            user_gift=item.get("user_gift", ""), error=item.get("message", "") if item.get("status") == "error" else "",
        )
        for item in campaign.resolved_plans
    ]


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
                end_dt = c.effective_end()
            except Exception as exc:
                logger.error("Campaign %s has invalid date: %s", c.id, exc)
                continue

            # 1. Activation check
            if c.status == "pending":
                if start_dt <= now < end_dt:
                    logger.info("Triggering scheduled activation for campaign '%s' (ID: %s)", c.name, c.id)
                    self.activate_campaign(c.id)
                elif now >= end_dt:
                    with self._action_lock:
                        current = self.storage.get(c.id)
                        if current and current.status == "pending" and now >= current.effective_end():
                            current.status = "completed"
                            current.error_message = "Час дії акції минув без активації."
                            current.add_log(current.error_message, "warning")
                            self.storage.save(current)

            # 2. Deactivation / Auto-removal check
            elif c.active_items():
                if c.cleanup_retry_at and now < parse_datetime(c.cleanup_retry_at):
                    continue
                if any(now >= c.end_for(article) for article in c.open_articles()):
                    self.complete_campaign(c.id, expired_only=True)

    def activate_campaign(self, campaign_id: str, fresh: bool | None = None) -> tuple[bool, str]:
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign:
                return False, "Кампанію не знайдено."
            if campaign.status not in {"pending", "error"} or campaign.applied_items:
                return False, f"Кампанія має статус '{campaign.status}', активація неможлива."

            use_fresh = campaign.fresh_export if fresh is None else fresh
            source = "прямий експорт Хорошоп" if use_fresh else "збережений експорт Хаба"
            campaign.add_log(f"Початок активації: {source}.", "info")
            self.storage.save(campaign)
            try:
                settings = self.get_settings()
                credentials = Credentials(login=settings.login, password=settings.password)
                client = HoroshopClient(settings, credentials)
                catalog = CatalogIndex.from_raw(client.export_campaign_catalog(fresh=use_fresh))
            except Exception as exc:
                err_msg = f"Помилка експорту каталогу Хорошоп: {exc}"
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

            # Prepare plan
            try:
                if campaign.frozen_plan or campaign.resolved_plans:
                    plans = frozen_campaign_plan(campaign)
                else:
                    mappings = self.stored_mappings() if campaign.use_mappings else ArticleMappings.empty()
                    plans = calculate_campaign_plan(campaign.raw_rows, catalog, campaign.normalize_articles, mappings)
            except Exception as exc:
                err_msg = f"Помилка підготовки зв'язків акції: {exc}"
                campaign.status = "error"
                campaign.error_message = err_msg
                campaign.add_log(err_msg, "error")
                self.storage.save(campaign)
                return False, err_msg

            now = datetime.datetime.now()
            ready_plans = [p for p in plans if p.ready and p.primary_article not in campaign.article_states]
            expired = {p.primary_article for p in ready_plans if now >= campaign.end_for(p.primary_article)}
            campaign.article_states.update(dict.fromkeys(expired, "completed"))
            ready_plans = [p for p in ready_plans if p.primary_article not in expired]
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
            applied_pairs: list[dict[str, Any]] = []
            other_gifts, controlled = self._other_gifts(campaign.id)
            for primary_article, group in grouped.items():
                product = catalog.by_article.get(primary_article)
                if product is None:
                    campaign.add_log(f"{primary_article}: товар відсутній в експорті каталогу.", "warning")
                    continue
                existing = {gift_article(gift).casefold() for gift in product.gifts}
                other = other_gifts.get(primary_article, {})
                held = [gift for key, gift in other.items() if key not in existing]
                known = existing | other.keys()
                new_gifts, _ = mutate_gifts((*product.gifts, *held), group)
                payload.append({"article": primary_article, "gifts": new_gifts})
                for g in group:
                    applied_pairs.append({
                        "primary_article": g.primary_article,
                        "gift_article": g.gift_article,
                        "primary_display": g.primary_display,
                        "gift_display": g.gift_display,
                        "preexisting": g.gift_article.casefold() in known
                        and (primary_article, g.gift_article.casefold()) not in controlled,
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
            fail_count = len(grouped) - len(confirmed_articles)
            invalid_count = sum(not plan.ready for plan in plans)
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

    def _other_gifts(self, campaign_id: str) -> tuple[dict[str, dict[str, str]], set[tuple[str, str]]]:
        gifts: dict[str, dict[str, str]] = {}
        controlled = set()
        for other in self.storage.load_all():
            if other.id == campaign_id:
                continue
            for item in other.active_items():
                primary, gift = item["primary_article"], item["gift_article"]
                key = gift.casefold()
                gifts.setdefault(primary, {})[key] = gift
                if not item.get("preexisting"):
                    controlled.add((primary, key))
        return gifts, controlled

    def extend_campaign(self, campaign_id: str, end_at: datetime.datetime, article: str = "") -> tuple[bool, str]:
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign or campaign.status in {"completed", "cancelled"}:
                return False, "Акцію завершено або не знайдено."
            articles = campaign.open_articles()
            if article and article not in articles:
                return False, "Цей артикул більше не діє в акції."
            current_end = campaign.end_for(article) if article else parse_datetime(campaign.end_at)
            if end_at <= max(current_end, datetime.datetime.now(), parse_datetime(campaign.start_at)):
                return False, "Новий термін має бути пізнішим за чинний термін, початок акції та поточний час."

            end_text = format_iso_dt(end_at)
            if article:
                campaign.article_end_at[article] = end_text
            else:
                campaign.end_at = end_text
                for open_article in articles:
                    if campaign.end_for(open_article) <= end_at:
                        campaign.article_end_at.pop(open_article, None)
            message = f"{article + ': ' if article else 'Акцію '}продовжено до {format_display_dt(end_at)}."
            campaign.add_log(message, "success")
            self.storage.save(campaign)
            return True, message

    def complete_campaign(self, campaign_id: str, *, expired_only: bool = False) -> tuple[bool, str]:
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign or campaign.status not in {"active", "error"}:
                return False, "Акція ще не діє, вже завершена або не знайдена."
            targets = campaign.open_articles()
            if expired_only:
                now = datetime.datetime.now()
                targets = {article for article in targets if now >= campaign.end_for(article)}
                if not targets:
                    return True, "Подарунки ще діють."
            return self._close_articles(campaign, targets, "completed")

    def cancel_campaign(self, campaign_id: str, remove_gifts: bool = True, article: str = "") -> tuple[bool, str]:
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign or campaign.status == "completed":
                return False, "Акцію завершено або не знайдено."
            if campaign.status == "cancelled":
                return True, "Акцію вже скасовано."
            targets = campaign.open_articles()
            if article and article not in targets:
                return False, "Цей артикул більше не діє в акції."
            return self._close_articles(campaign, {article} if article else targets, "cancelled", remove_gifts)

    def delete_campaign(self, campaign_id: str) -> tuple[bool, str]:
        with self._action_lock:
            campaign = self.storage.get(campaign_id)
            if not campaign:
                return False, "Акцію не знайдено."
            if campaign.active_items():
                ok, message = self._close_articles(campaign, campaign.open_articles(), "completed")
                if not ok:
                    return False, message
            return self.storage.delete(campaign_id), "Акцію видалено."

    def _close_articles(
        self, campaign: ScheduledCampaign, targets: set[str], state: str, remove_gifts: bool = True,
    ) -> tuple[bool, str]:
        held, _ = self._other_gifts(campaign.id) if remove_gifts and campaign.applied_items else ({}, set())
        removals: dict[str, list[GiftPlan]] = {}
        for item in campaign.active_items() if remove_gifts else []:
            primary, gift = item["primary_article"], item["gift_article"]
            if primary in targets and not item.get("preexisting") and gift.casefold() not in held.get(primary, {}):
                removals.setdefault(primary, []).append(GiftPlan(primary, gift, primary, gift, 0, action="delete"))

        confirmed = targets - removals.keys()
        if removals:
            try:
                settings = self.get_settings()
                client = HoroshopClient(settings, Credentials(login=settings.login, password=settings.password))
                catalog = CatalogIndex.from_raw(client.export_products(sorted(removals)))
                payload = []
                for article, plans in removals.items():
                    product = catalog.by_article.get(article)
                    if product is None:
                        confirmed.add(article)
                        continue
                    revised, _ = mutate_gifts(product.gifts, plans)
                    if revised == list(product.gifts):
                        confirmed.add(article)
                    else:
                        payload.append({"article": article, "gifts": revised})
                for start in range(0, len(payload), settings.batch_size):
                    batch = payload[start : start + settings.batch_size]
                    results = import_results(client.import_products(batch))
                    for product in batch:
                        article = product["article"]
                        ok, message = results.get(article, (False, "API не повернуло результат."))
                        if ok:
                            confirmed.add(article)
                        else:
                            campaign.add_log(f"{article}: {message or 'Хорошоп відхилив оновлення.'}", "error")
            except Exception as error:
                campaign.add_log(f"Помилка під час видалення подарунків: {error}", "error")

        campaign.article_states.update(dict.fromkeys(confirmed, state))
        failed = targets - confirmed
        action = "Скасовано" if state == "cancelled" else "Завершено"
        message = f"{action} для {len(confirmed)} артикулів."
        if len(confirmed) == 1:
            message = f"{action} для артикула {next(iter(confirmed))}."
        if failed:
            campaign.error_message = f"Потрібно повторити видалення для {len(failed)} артикулів."
            campaign.cleanup_retry_at = format_iso_dt(datetime.datetime.now() + datetime.timedelta(minutes=5))
            message += f" {campaign.error_message}"
        else:
            campaign.error_message = None
            campaign.cleanup_retry_at = None
            if not campaign.open_articles():
                campaign.status = state
                if state == "cancelled":
                    campaign.cancelled_at = format_iso_dt(datetime.datetime.now())
                else:
                    campaign.completed_at = format_iso_dt(datetime.datetime.now())
        campaign.add_log(message, "warning" if failed else "success")
        self.storage.save(campaign)
        return not failed, message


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
        "Дата й час завершення",
    ]
    items_sheet.append(headers)
    items_sheet.freeze_panes = "A2"
    for cell in items_sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    widths = [32, 32, 32, 32, 24, 25]
    for idx, w in enumerate(widths, start=1):
        items_sheet.column_dimensions[items_sheet.cell(row=1, column=idx).column_letter].width = w

    applied_keys = {(row["primary_article"], row["gift_article"]) for row in campaign.applied_items}
    items_to_display = [*campaign.applied_items, *(
        row for row in campaign.resolved_plans if (row.get("primary_article"), row.get("gift_article")) not in applied_keys
    )]

    for r_idx, item in enumerate(items_to_display, start=2):
        primary = item.get("primary_article", "")
        gift = item.get("gift_article", "")
        state = campaign.article_states.get(primary, campaign.status)
        status = {
            "cancelled": "Скасовано", "completed": "Завершено", "pending": "Заплановано", "error": "Помилка",
        }.get(state, "Задіяно на сайті" if (primary, gift) in applied_keys else "Не застосовано")
        items_sheet.append([
            item.get("primary_display", ""),
            primary,
            item.get("gift_display", ""),
            gift,
            status,
            campaign.article_end_at.get(primary, campaign.end_at),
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
