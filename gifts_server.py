from __future__ import annotations

import asyncio
import base64
import datetime
import hashlib
import hmac
import logging
import sys
import threading
import uuid
from pathlib import Path
from typing import Any
from urllib.parse import quote

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import HTMLResponse, JSONResponse, RedirectResponse, Response

from horoshop_gifts import (
    ArticleMappings,
    CatalogIndex,
    Credentials,
    GiftAssociation,
    GiftPlan,
    GiftRow,
    HoroshopClient,
    HoroshopGiftsError,
    Settings,
    build_excel_template,
    build_failed_excel,
    build_mappings_excel,
    build_registry_excel,
    build_report_excel,
    catalog_category_directory,
    export_cached_catalog,
    gift_rows_for_selection,
    import_results,
    load_article_mappings,
    load_settings,
    mutate_gifts,
    normalize,
    parse_article_mappings,
    parse_excel_gifts,
    prepare_plan,
    read_gifts_workbook,
    save_article_mappings,
    gift_article,
)
from images_feed import images_feed
from campaign_manager import (
    CampaignScheduler,
    CampaignStorage,
    ScheduledCampaign,
    build_campaign_excel,
    calculate_campaign_plan,
    countdown_info,
    format_display_dt,
    format_iso_dt,
    parse_datetime,
)


PROJECT_DIR = Path(__file__).resolve().parent
CONFIG_FILE = PROJECT_DIR / "config.json"
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
MAPPINGS_FILE = PROJECT_DIR / "data" / "article_mappings.json"
CAMPAIGNS_FILE = PROJECT_DIR / "data" / "scheduled_campaigns.json"

SESSION_COOKIE_NAME = "gifts_session"
ALT_COOKIE_NAME = "admin_session"
SESSION_SALT = "gifts_horoshop_auth_salt_v1"


def get_session_token(login: str, password: str) -> str:
    key = f"{login}:{password}:{SESSION_SALT}".encode("utf-8")
    return hashlib.sha256(key).hexdigest()


def is_request_authenticated(request: Request, runtime_settings: Settings) -> bool:
    if not runtime_settings.auth_enabled:
        return True

    expected_token = get_session_token(runtime_settings.auth_login, runtime_settings.auth_password)
    cookie_token = request.cookies.get(SESSION_COOKIE_NAME) or request.cookies.get(ALT_COOKIE_NAME)
    if cookie_token and hmac.compare_digest(cookie_token, expected_token):
        return True

    auth_header = request.headers.get("Authorization", "")
    if auth_header.startswith("Basic "):
        try:
            encoded = auth_header.split(" ", 1)[1].strip()
            decoded = base64.b64decode(encoded).decode("utf-8")
            username, password = decoded.split(":", 1)
            if hmac.compare_digest(username, runtime_settings.auth_login) and hmac.compare_digest(password, runtime_settings.auth_password):
                return True
        except Exception:
            pass

    return False

settings: Settings | None = None
logger = logging.getLogger(__name__)
service_output_stream: "PublicLogStream | None" = None
mapping_lock = threading.Lock()


class PublicLogStream:
    def __init__(self, path: Path, fallback_path: Path) -> None:
        self.path = path
        self.fallback_path = fallback_path
        self.encoding = "utf-8"

    def write(self, message: str) -> int:
        if not message:
            return 0
        for path in (self.path, self.fallback_path):
            try:
                path.parent.mkdir(parents=True, exist_ok=True)
                with path.open("a", encoding=self.encoding) as file:
                    file.write(message)
                break
            except OSError:
                continue
        return len(message)

    def flush(self) -> None:
        return None

    def isatty(self) -> bool:
        return False


def get_settings() -> Settings:
    global settings
    if settings is None:
        if not CONFIG_FILE.exists():
            raise RuntimeError(
                f"Configuration file was not found: {CONFIG_FILE}. "
                "Create config.json from config.example.json and enter the actual settings."
            )
        settings = load_settings(CONFIG_FILE)
    return settings


def configure_service_output(runtime_settings: Settings) -> None:
    global service_output_stream
    fallback_path = PROJECT_DIR / "logs" / "horoshop_gifts.log"
    selected_path = runtime_settings.public_log_file
    try:
        selected_path.parent.mkdir(parents=True, exist_ok=True)
        selected_path.touch(exist_ok=True)
    except OSError:
        selected_path = fallback_path
        selected_path.parent.mkdir(parents=True, exist_ok=True)
        selected_path.touch(exist_ok=True)
    service_output_stream = PublicLogStream(selected_path, fallback_path)
    sys.stdout = service_output_stream
    sys.stderr = service_output_stream
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
        stream=service_output_stream,
        force=True,
    )
    logger.info("Service output is writing to %s", selected_path)


def credentials_from_json(data: dict[str, Any]) -> Credentials:
    runtime_settings = get_settings()
    login = normalize(data.get("login")) or runtime_settings.login
    password = normalize(data.get("password")) or runtime_settings.password
    token = normalize(data.get("token"))
    if not token and (not login or not password):
        raise HoroshopGiftsError("Вкажіть логін і пароль API або чинний токен.")
    return Credentials(login=login, password=password, token=token)


def parse_bool(value: Any, default: bool = False) -> bool:
    text = normalize(value).casefold()
    if not text:
        return default
    return text not in {"0", "false", "ні", "нет", "no", "off"}


def stored_mappings() -> ArticleMappings:
    with mapping_lock:
        return load_article_mappings(MAPPINGS_FILE)


campaign_storage = CampaignStorage(CAMPAIGNS_FILE)
campaign_scheduler = CampaignScheduler(
    campaign_storage,
    get_settings=get_settings,
    stored_mappings=stored_mappings,
    check_interval_seconds=30,
)


def add_to_stored_mappings(uploaded_mappings: ArticleMappings) -> ArticleMappings:
    with mapping_lock:
        combined = load_article_mappings(MAPPINGS_FILE).merged_with(uploaded_mappings)
        save_article_mappings(MAPPINGS_FILE, combined)
        return combined


async def uploaded_mappings(form: Any) -> ArticleMappings | None:
    mapping_file = form.get("mapping_file")
    if mapping_file is None or not hasattr(mapping_file, "read") or not normalize(getattr(mapping_file, "filename", "")):
        return None
    if not str(getattr(mapping_file, "filename", "")).lower().endswith((".xlsx", ".xlsm")):
        raise HoroshopGiftsError("Файл сопоставлень має бути .xlsx або .xlsm.")
    mapping_contents = await mapping_file.read()
    if not mapping_contents or len(mapping_contents) > MAX_UPLOAD_BYTES:
        raise HoroshopGiftsError("Файл сопоставлень порожній або перевищує 20 МБ.")
    return await asyncio.to_thread(parse_article_mappings, mapping_contents)


async def upload_bytes(request: Request) -> tuple[bytes, Credentials, bool, ArticleMappings]:
    form = await request.form()
    uploaded = form.get("file")
    if uploaded is None or not hasattr(uploaded, "read"):
        raise HoroshopGiftsError("Оберіть Excel-файл .xlsx або .xlsm.")
    filename = str(getattr(uploaded, "filename", "")).lower()
    if not filename.endswith((".xlsx", ".xlsm")):
        raise HoroshopGiftsError("Підтримуються лише Excel-файли .xlsx та .xlsm.")
    contents = await uploaded.read()
    if not contents:
        raise HoroshopGiftsError("Завантажений Excel-файл порожній.")
    if len(contents) > MAX_UPLOAD_BYTES:
        raise HoroshopGiftsError("Excel-файл перевищує обмеження 20 МБ.")
    mappings = stored_mappings()
    additional_mappings = await uploaded_mappings(form)
    if additional_mappings is not None:
        mappings = await asyncio.to_thread(add_to_stored_mappings, additional_mappings)
    normalize_articles = parse_bool(form.get("normalize_articles"), True)
    return contents, credentials_from_json(dict(form)), normalize_articles, mappings


def serialise_plan(
    item: GiftPlan, status: str | None = None, message: str | None = None, *, include_images: bool = True,
) -> dict[str, Any]:
    primary_key = item.primary_display or item.user_primary or item.primary_article
    gift_key = item.gift_display or item.user_gift or item.gift_article
    return {
        "primary_display": item.primary_display,
        "gift_display": item.gift_display,
        "user_primary": item.user_primary or item.primary_display,
        "user_gift": item.user_gift or item.gift_display,
        "primary_article": item.primary_article,
        "gift_article": item.gift_article,
        **({"primary_info": images_feed.get_product_meta(primary_key), "gift_info": images_feed.get_product_meta(gift_key)} if include_images else {}),
        "row_number": item.row_number,
        "action": item.action,
        "status": status or ("ready" if item.ready else "error"),
        "message": item.error if message is None else message,
    }


def with_failed_excel(result: dict[str, Any], failures: list[tuple[GiftPlan, str, str]]) -> dict[str, Any]:
    if failures:
        result["failed_excel"] = base64.b64encode(build_failed_excel(failures)).decode("ascii")
        result["failed_excel_name"] = "horoshop_gifts_failed.xlsx"
    return result


def with_report_excel(
    result: dict[str, Any],
    entries: list[tuple[GiftPlan, str, str]],
    filename: str = "horoshop_gifts_report.xlsx",
) -> dict[str, Any]:
    if entries:
        result["report_excel"] = base64.b64encode(build_report_excel(entries)).decode("ascii")
        result["report_excel_name"] = filename
    return result


def catalog_for(credentials: Credentials, *, force_refresh: bool = False) -> tuple[CatalogIndex, HoroshopClient]:
    client = HoroshopClient(get_settings(), credentials)
    return CatalogIndex.from_raw(client.export_catalog(force_refresh=force_refresh)), client


def campaign_catalog_for(credentials: Credentials, *, fresh: bool) -> CatalogIndex:
    client = HoroshopClient(get_settings(), credentials)
    return CatalogIndex.from_raw(client.export_campaign_catalog(fresh=fresh))


def preview_rows(
    rows: list[GiftRow],
    credentials: Credentials,
    normalize_articles: bool = True,
    mappings: ArticleMappings | None = None,
) -> dict[str, Any]:
    catalog, _ = catalog_for(credentials)
    plan = prepare_plan(rows, catalog, normalize_articles=normalize_articles, mappings=mappings)
    grouped: dict[str, list[GiftPlan]] = {}
    for item in plan:
        if item.ready:
            grouped.setdefault(item.primary_article, []).append(item)
    pending_messages: dict[tuple[str, str], str] = {}
    for primary_article, group in grouped.items():
        product = catalog.by_article.get(primary_article)
        if product is not None:
            _, messages = mutate_gifts(product.gifts, group)
            pending_messages.update(messages)

    items: list[dict[str, Any]] = []
    failures: list[tuple[GiftPlan, str, str]] = []
    report_entries: list[tuple[GiftPlan, str, str]] = []
    for item in plan:
        if item.ready:
            msg = pending_messages.get((item.primary_article, item.gift_article), "")
            serialized = serialise_plan(item, "ready", msg)
            items.append(serialized)
            report_entries.append((item, "Готово до операції", msg))
        else:
            serialized = serialise_plan(item, "error")
            items.append(serialized)
            failures.append((item, "Помилка", serialized["message"]))

    result: dict[str, Any] = {
        "items": items,
        "ready": sum(item.ready for item in plan),
        "errors": sum(not item.ready for item in plan),
    }
    result = with_failed_excel(result, failures)
    result = with_report_excel(result, report_entries, "horoshop_gifts_preview.xlsx")
    return result


def execute_rows(
    rows: list[GiftRow],
    credentials: Credentials,
    normalize_articles: bool = True,
    mappings: ArticleMappings | None = None,
) -> dict[str, Any]:
    runtime_settings = get_settings()
    catalog, client = catalog_for(credentials)
    plan = prepare_plan(rows, catalog, normalize_articles=normalize_articles, mappings=mappings)
    grouped: dict[str, list[GiftPlan]] = {}
    for item in plan:
        if item.ready:
            grouped.setdefault(item.primary_article, []).append(item)

    with campaign_scheduler.mutation_lock:
        api_results, pending_messages = update_permanent_gifts(grouped, client, runtime_settings.batch_size)

    result_items: list[dict[str, Any]] = []
    failures: list[tuple[GiftPlan, str, str]] = []
    report_entries: list[tuple[GiftPlan, str, str]] = []
    for item in plan:
        if not item.ready:
            serialized = serialise_plan(item, "invalid")
            result_items.append(serialized)
            failures.append((item, "Помилка перевірки", serialized["message"]))
            continue
        success, api_message = api_results.get(
            item.primary_article, (False, "API не повернуло результат для основного товару.")
        )
        local_message = pending_messages.get((item.primary_article, item.gift_article), "")
        message = "; ".join(value for value in (local_message, api_message) if value)
        serialized = serialise_plan(item, "synced" if success else "error", message)
        result_items.append(serialized)
        if success:
            report_entries.append((item, "Виконано", message))
        else:
            failures.append((item, "Помилка API", message))

    result: dict[str, Any] = {
        "items": result_items,
        "imported": sum(item["status"] == "synced" for item in result_items),
        "errors": sum(item["status"] in {"error", "invalid"} for item in result_items),
    }
    result = with_failed_excel(result, failures)
    result = with_report_excel(result, report_entries, "horoshop_gifts_report.xlsx")
    return result


def update_permanent_gifts(
    grouped: dict[str, list[GiftPlan]], client: HoroshopClient, batch_size: int,
) -> tuple[dict[str, tuple[bool, str]], dict[tuple[str, str], str]]:
    if not grouped:
        return {}, {}
    catalog = CatalogIndex.from_raw(client.export_products(sorted(grouped)))
    temporary_pairs = campaign_scheduler.temporary_pairs()
    payload: list[dict[str, Any]] = []
    messages: dict[tuple[str, str], str] = {}
    results: dict[str, tuple[bool, str]] = {}
    expected: dict[str, dict[str, bool]] = {}
    for article, group in grouped.items():
        product = catalog.by_article.get(article)
        if product is None:
            results[article] = (False, "Товар відсутній у поточному каталозі Хорошоп.")
            continue
        actionable = []
        for item in group:
            if item.action == "delete" and (article, item.gift_article.casefold()) in temporary_pairs:
                messages[(article, item.gift_article)] = "Подарунок залишиться до завершення останньої активної акції."
            else:
                actionable.append(item)
        gifts, local_messages = mutate_gifts(product.gifts, actionable)
        messages.update(local_messages)
        if gifts == list(product.gifts):
            results[article] = (True, "")
        else:
            payload.append({"article": article, "gifts": gifts})
            expected[article] = {item.gift_article.casefold(): item.action != "delete" for item in actionable}

    uncertain: dict[str, str] = {}
    for start in range(0, len(payload), batch_size):
        batch = payload[start : start + batch_size]
        try:
            response = import_results(client.import_products(batch))
            results.update(response)
            for product in batch:
                if product["article"] not in response:
                    uncertain[product["article"]] = "API не повернуло результат для основного товару."
        except HoroshopGiftsError as error:
            for product in batch:
                uncertain[product["article"]] = str(error)
    if uncertain:
        try:
            latest = CatalogIndex.from_raw(client.export_products(sorted(uncertain)))
        except HoroshopGiftsError:
            for article, message in uncertain.items():
                results[article] = (False, message)
        else:
            for article, message in uncertain.items():
                product = latest.by_article.get(article)
                present = {gift_article(gift).casefold() for gift in product.gifts} if product else set()
                confirmed = product is not None and all((gift in present) == state for gift, state in expected[article].items())
                results[article] = (confirmed, "Підтверджено повторною звіркою." if confirmed else message)
    campaign_scheduler.set_permanent_pairs({
        (article, item.gift_article.casefold()): item.action != "delete"
        for article, group in grouped.items() if results.get(article, (False, ""))[0] for item in group
    })
    return results, messages


def list_associations(credentials: Credentials, *, force_refresh: bool = False) -> dict[str, Any]:
    catalog, _ = catalog_for(credentials, force_refresh=force_refresh)
    associations = catalog.associations()
    return {
        "items": [
            {
                "primary_display": item.primary_display,
                "gift_display": item.gift_display,
                "primary_article": item.primary_article,
                "gift_article": item.gift_article,
                "primary_info": images_feed.get_product_meta(item.primary_display or item.primary_article),
                "gift_info": images_feed.get_product_meta(item.gift_display or item.gift_article),
            }
            for item in associations
        ],
        "count": len(associations),
        "images_loaded": images_feed.is_loaded(),
    }


def rows_from_pairs(raw_pairs: Any, action: str) -> list[GiftRow]:
    if not isinstance(raw_pairs, list):
        raise HoroshopGiftsError("Передайте список зв'язків товарів і подарунків.")
    rows: list[GiftRow] = []
    for index, pair in enumerate(raw_pairs, start=1):
        if not isinstance(pair, dict):
            raise HoroshopGiftsError("Кожен зв'язок має бути об'єктом.")
        primary = normalize(pair.get("primary_display"))
        gift = normalize(pair.get("gift_display"))
        if not primary or not gift:
            raise HoroshopGiftsError("Вкажіть артикул основного товару та подарунка.")
        rows.append(GiftRow(primary, gift, index, action))
    if not rows:
        raise HoroshopGiftsError("Виберіть хоча б один зв'язок.")
    return rows


def page_html() -> str:
    return (PROJECT_DIR / "web_ui.html").read_text(encoding="utf-8")


def login_html() -> str:
    return (PROJECT_DIR / "login.html").read_text(encoding="utf-8")


app = FastAPI(title="Подарунки Хорошоп")


@app.on_event("startup")
def on_app_startup() -> None:
    campaign_scheduler.start()


@app.on_event("shutdown")
def on_app_shutdown() -> None:
    campaign_scheduler.stop()


@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    runtime_settings = get_settings()
    path = request.url.path

    if path in {"/login", "/api/login", "/favicon.ico", "/api/auth/status"}:
        return await call_next(request)

    if not is_request_authenticated(request, runtime_settings):
        if path.startswith("/api/"):
            return JSONResponse(
                status_code=401,
                content={"detail": "Потрібна авторизація (Необхідно увійти у систему)."},
            )
        return RedirectResponse(url=f"/login?next={path}", status_code=303)

    return await call_next(request)


@app.exception_handler(Exception)
async def unexpected_error(_: Request, error: Exception) -> JSONResponse:
    logger.exception("Unhandled web request error", exc_info=error)
    return JSONResponse(status_code=500, content={"detail": "Внутрішня помилка сервера. Перевірте публічний лог."})


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request) -> Response:
    runtime_settings = get_settings()
    if is_request_authenticated(request, runtime_settings):
        return RedirectResponse(url="/", status_code=303)
    return HTMLResponse(
        content=login_html(),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"},
    )


@app.post("/api/login")
async def login_endpoint(request: Request) -> Response:
    runtime_settings = get_settings()
    login_val = ""
    password_val = ""

    content_type = request.headers.get("content-type", "")
    if "application/json" in content_type:
        try:
            body = await request.json()
            if isinstance(body, dict):
                login_val = normalize(body.get("login") or body.get("username"))
                password_val = normalize(body.get("password"))
        except Exception:
            pass
    else:
        try:
            form = await request.form()
            login_val = normalize(form.get("login") or form.get("username"))
            password_val = normalize(form.get("password"))
        except Exception:
            pass

    expected_login = runtime_settings.auth_login
    expected_password = runtime_settings.auth_password

    if not (hmac.compare_digest(login_val, expected_login) and hmac.compare_digest(password_val, expected_password)):
        return JSONResponse(
            status_code=401,
            content={"success": False, "detail": "Невірний логін або пароль."},
        )

    token = get_session_token(expected_login, expected_password)
    response = JSONResponse(
        content={"success": True, "message": "Авторизація успішна.", "redirect": "/"},
    )
    response.set_cookie(
        key=SESSION_COOKIE_NAME,
        value=token,
        max_age=30 * 24 * 3600,
        httponly=True,
        samesite="lax",
        secure=False,
        path="/",
    )
    response.set_cookie(
        key=ALT_COOKIE_NAME,
        value=token,
        max_age=30 * 24 * 3600,
        httponly=True,
        samesite="lax",
        secure=False,
        path="/",
    )
    return response


@app.post("/api/logout")
def logout_endpoint() -> Response:
    response = JSONResponse(content={"success": True, "redirect": "/login"})
    response.delete_cookie(key=SESSION_COOKIE_NAME, path="/")
    response.delete_cookie(key=ALT_COOKIE_NAME, path="/")
    return response


@app.get("/api/auth/status")
def auth_status(request: Request) -> dict[str, Any]:
    runtime_settings = get_settings()
    authenticated = is_request_authenticated(request, runtime_settings)
    return {
        "authenticated": authenticated,
        "auth_enabled": runtime_settings.auth_enabled,
        "user": runtime_settings.auth_login if authenticated else None,
        "has_horoshop_credentials": bool(runtime_settings.login and runtime_settings.password),
        "horoshop_login": runtime_settings.login if authenticated else None,
        "domain": runtime_settings.domain if authenticated else None,
    }


@app.get("/", response_class=HTMLResponse)
def index(request: Request) -> Response:
    runtime_settings = get_settings()
    if not is_request_authenticated(request, runtime_settings):
        return RedirectResponse(url="/login", status_code=303)
    return HTMLResponse(
        content=page_html(),
        headers={"Cache-Control": "no-store, no-cache, must-revalidate, max-age=0"},
    )


@app.get("/api/template")
def download_template(campaign: bool = False) -> Response:
    filename = "horoshop_campaign_template.xlsx" if campaign else "horoshop_gifts_template.xlsx"
    return Response(
        content=build_excel_template(campaign=campaign),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{filename}"',
            "Cache-Control": "no-store",
        },
    )


@app.get("/api/mappings/info")
def mappings_info() -> dict[str, int]:
    mappings = stored_mappings()
    return {"sources": len(mappings.entries), "rules": sum(len(targets) for targets in mappings.entries.values())}


@app.get("/api/mappings/export")
def export_mappings() -> Response:
    content = build_mappings_excel(stored_mappings())
    return Response(
        content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": 'attachment; filename="horoshop_article_mappings.xlsx"',
            "Cache-Control": "no-store",
        },
    )


@app.post("/api/mappings")
async def upload_mappings_endpoint(request: Request) -> dict[str, int]:
    try:
        mappings = await uploaded_mappings(await request.form())
        if mappings is None:
            raise HoroshopGiftsError("Оберіть Excel-файл сопоставлень.")
        stored = await asyncio.to_thread(add_to_stored_mappings, mappings)
        return {"sources": len(stored.entries), "rules": sum(len(targets) for targets in stored.entries.values())}
    except (HoroshopGiftsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/mappings/clear")
async def clear_mappings() -> dict[str, Any]:
    with mapping_lock:
        backup_name = ""
        if MAPPINGS_FILE.exists():
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_file = MAPPINGS_FILE.with_name(f"article_mappings_{timestamp}.json.bak")
            latest_bak = MAPPINGS_FILE.with_suffix(".json.bak")
            try:
                content = MAPPINGS_FILE.read_text(encoding="utf-8")
                backup_file.write_text(content, encoding="utf-8")
                latest_bak.write_text(content, encoding="utf-8")
                backup_name = backup_file.name
            except OSError as error:
                logger.warning("Could not backup mappings file: %s", error)
        save_article_mappings(MAPPINGS_FILE, ArticleMappings.empty())
        return {"status": "cleared", "backup": backup_name}


@app.post("/api/server/restart")
async def restart_service() -> dict[str, str]:
    def do_exit() -> None:
        import os
        import time

        time.sleep(0.5)
        os._exit(0)

    threading.Thread(target=do_exit, daemon=True).start()
    return {"status": "restarting"}


@app.post("/api/gifts/list")
async def gifts_list(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        return await asyncio.to_thread(
            list_associations, credentials_from_json(data), force_refresh=parse_bool(data.get("force_refresh")),
        )
    except (HoroshopGiftsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/gifts/export")
async def export_gifts(request: Request) -> Response:
    try:
        data = await request.json()
        associations = await asyncio.to_thread(list_associations, credentials_from_json(data))
        contents = build_registry_excel([GiftAssociation(**item) for item in associations["items"]])
        return Response(
            content=contents,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={
                "Content-Disposition": 'attachment; filename="horoshop_gifts_registry.xlsx"',
                "Cache-Control": "no-store",
            },
        )
    except (HoroshopGiftsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/gifts/create")
async def create_gift(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        credentials = credentials_from_json(data)
        rows = gift_rows_for_selection(data.get("primary_display"), data.get("gift_display"), 1)
        if not rows:
            raise HoroshopGiftsError("Вкажіть основні товари та подарунки.")
        normalize_articles = parse_bool(data.get("normalize_articles"), True)
        return await asyncio.to_thread(execute_rows, rows, credentials, normalize_articles, stored_mappings())
    except (HoroshopGiftsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/gifts/delete")
async def delete_gifts(request: Request) -> dict[str, Any]:
    try:
        data = await request.json()
        credentials = credentials_from_json(data)
        normalize_articles = parse_bool(data.get("normalize_articles"), True)
        rows = rows_from_pairs(data.get("pairs"), "delete")
        use_mappings = parse_bool(data.get("use_mappings"), False)
        mappings = stored_mappings() if use_mappings else ArticleMappings.empty()
        return await asyncio.to_thread(execute_rows, rows, credentials, normalize_articles, mappings)
    except (HoroshopGiftsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/preview")
async def preview(request: Request) -> dict[str, Any]:
    try:
        contents, credentials, normalize_articles, mappings = await upload_bytes(request)
        return await asyncio.to_thread(
            preview_rows,
            parse_excel_gifts(contents),
            credentials,
            normalize_articles,
            mappings,
        )
    except (HoroshopGiftsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.post("/api/import")
async def import_gifts(request: Request) -> dict[str, Any]:
    try:
        contents, credentials, normalize_articles, mappings = await upload_bytes(request)
        return await asyncio.to_thread(
            execute_rows,
            parse_excel_gifts(contents),
            credentials,
            normalize_articles,
            mappings,
        )
    except (HoroshopGiftsError, ValueError) as error:
        raise HTTPException(status_code=400, detail=str(error)) from error


@app.get("/api/products/info")
def products_info(articles: str = "") -> dict[str, Any]:
    raw_list = [a.strip() for a in articles.replace(";", ",").split(",") if a.strip()]
    return {
        "items": [images_feed.get_product_meta(art) for art in raw_list],
        "images_loaded": images_feed.is_loaded(),
    }


@app.get("/api/catalog/categories")
def catalog_categories_endpoint() -> dict[str, Any]:
    try:
        products = export_cached_catalog(["article", "parent", "alt_parent"])
    except HoroshopGiftsError as error:
        raise HTTPException(status_code=502, detail=str(error)) from error
    return {"items": catalog_category_directory(products)}


@app.get("/api/images/status")
def images_status() -> dict[str, Any]:
    return {
        "loaded": images_feed.is_loaded(),
        "count": images_feed.count(),
        "url": images_feed.xml_url,
        "error": images_feed.last_error(),
    }


@app.post("/api/images/refresh")
def images_refresh() -> dict[str, Any]:
    threading.Thread(target=images_feed.load, kwargs={"force_refresh": True}, daemon=True).start()
    return {"status": "refreshing", "url": images_feed.xml_url}


# --- Campaign Endpoints ---


@app.get("/api/campaigns")
def list_campaigns_endpoint() -> dict[str, Any]:
    now = datetime.datetime.now()
    campaigns = campaign_storage.load_all()
    results = []
    for c in campaigns:
        effective_end_at = c.end_at
        try:
            start_dt = parse_datetime(c.start_at)
            end_dt = c.effective_end()
            effective_end_at = format_iso_dt(end_dt)
            cd = countdown_info(start_dt, end_dt, c.status, now=now)
        except Exception:
            cd = {"badge": c.status, "color": "gray", "detail": ""}

        items_cnt = len(c.applied_items) if c.applied_items else len(c.resolved_plans) if c.resolved_plans else len(c.raw_rows)
        results.append({
            "id": c.id,
            "name": c.name,
            "start_at": c.start_at,
            "end_at": c.end_at,
            "start_display": format_display_dt(c.start_at),
            "end_display": format_display_dt(c.end_at),
            "effective_end_at": effective_end_at,
            "status": c.status,
            "items_count": items_cnt,
            "raw_count": len(c.raw_rows),
            "applied_count": len(c.applied_items),
            "active_count": len(c.active_items()),
            "fresh_export": c.fresh_export,
            "use_mappings": c.use_mappings,
            "normalize_articles": c.normalize_articles,
            "created_at": c.created_at,
            "applied_at": format_display_dt(c.applied_at) if c.applied_at else None,
            "completed_at": format_display_dt(c.completed_at) if c.completed_at else None,
            "error_message": c.error_message,
            "countdown": cd,
        })
    return {"campaigns": results, "total": len(results)}


@app.get("/api/campaigns/{campaign_id}")
def get_campaign_endpoint(campaign_id: str) -> dict[str, Any]:
    c = campaign_storage.get(campaign_id)
    if not c:
        raise HTTPException(status_code=404, detail="Акцію не знайдено.")
    data = c.to_dict()
    now = datetime.datetime.now()
    try:
        data["effective_end_at"] = format_iso_dt(c.effective_end())
        data["countdown"] = countdown_info(parse_datetime(c.start_at), c.effective_end(), c.status, now=now)
    except Exception:
        data["countdown"] = {"badge": c.status, "color": "gray", "detail": ""}
    data["start_display"] = format_display_dt(c.start_at)
    data["end_display"] = format_display_dt(c.end_at)

    enriched_plans = []
    for plan in c.resolved_plans:
        p_item = dict(plan)
        p_item["primary_info"] = images_feed.get_product_meta(p_item.get("primary_display") or p_item.get("user_primary", ""))
        p_item["gift_info"] = images_feed.get_product_meta(p_item.get("gift_display") or p_item.get("user_gift", ""))
        enriched_plans.append(p_item)
    data["resolved_plans"] = enriched_plans

    enriched_applied = []
    for item in c.applied_items:
        a_item = dict(item)
        a_item["primary_info"] = images_feed.get_product_meta(a_item.get("primary_display") or a_item.get("primary_article", ""))
        a_item["gift_info"] = images_feed.get_product_meta(a_item.get("gift_display") or a_item.get("gift_article", ""))
        enriched_applied.append(a_item)
    data["applied_items"] = enriched_applied

    return data


@app.post("/api/campaigns/{campaign_id}/verify")
def verify_campaign_endpoint(campaign_id: str) -> dict[str, Any]:
    campaign = campaign_storage.get(campaign_id)
    if not campaign:
        raise HTTPException(status_code=404, detail="Акцію не знайдено.")
    active_items = campaign.active_items()
    if not active_items:
        raise HTTPException(status_code=409, detail="Немає застосованих зв'язків активної акції для звірки.")
    try:
        catalog, _ = catalog_for(credentials_from_json({}), force_refresh=True)
    except HoroshopGiftsError as exc:
        raise HTTPException(status_code=502, detail=f"Не вдалося звірити подарунки з Хорошоп: {exc}") from exc

    current_pairs = {(item.primary_article, item.gift_article.casefold()) for item in catalog.associations()}
    items = [
        {
            "primary_article": item["primary_article"],
            "gift_article": item["gift_article"],
            "present": (item["primary_article"], item["gift_article"].casefold()) in current_pairs,
        }
        for item in active_items
    ]
    return {"items": items, "present_count": sum(item["present"] for item in items)}


async def campaign_input(request: Request) -> tuple[Any, list[dict[str, str]], Any, Any]:
    if "multipart/form-data" not in request.headers.get("content-type", ""):
        body = await request.json()
        raw_rows = body.get("raw_rows", [])
        if not isinstance(raw_rows, list) or any(not isinstance(row, dict) for row in raw_rows):
            raise HTTPException(status_code=400, detail="Передайте список зв'язків товарів і подарунків.")
        rows = campaign_rows([
            pair for number, row in enumerate(raw_rows, start=1)
            for pair in gift_rows_for_selection(row.get("primary"), row.get("gift"), number)
        ])
        return body, rows, body.get("start_at"), body.get("end_at")

    form = await request.form()
    raw_rows = []
    excel_start = excel_end = None
    uploaded = form.get("file")
    if uploaded is not None and hasattr(uploaded, "read") and normalize(getattr(uploaded, "filename", "")):
        contents = await uploaded.read()
        if not contents:
            raise HTTPException(status_code=400, detail="Завантажений Excel-файл порожній.")
        try:
            gift_rows, excel_start, excel_end = await asyncio.to_thread(read_gifts_workbook, contents)
        except ValueError as error:
            raise HTTPException(status_code=400, detail=str(error)) from error
        raw_rows.extend(campaign_rows(gift_rows))

    primary_selection, gift_selection = form.get("primary_selection"), form.get("gift_selection")
    if normalize(primary_selection) or normalize(gift_selection):
        pairs = gift_rows_for_selection(primary_selection, gift_selection, 1)
        if not pairs:
            raise HTTPException(status_code=400, detail="Для правила вкажіть основні товари та подарунки.")
        raw_rows.extend(campaign_rows(pairs))

    for number, line in enumerate(normalize(form.get("pairs_text")).splitlines(), start=1):
        if not line.strip():
            continue
        # A tab from a spreadsheet or the first semicolon separates the sides.
        # Commas separate articles, or serve as the legacy delimiter when used alone.
        delimiter = next((char for char in ("\t", ";", ",") if char in line), ";")
        primary, _, gifts = line.partition(delimiter)
        pairs = gift_rows_for_selection(primary, gifts, number)
        if not pairs:
            raise HTTPException(status_code=400, detail=f"Рядок {number}: вкажіть артикул товару та подарунки.")
        raw_rows.extend(campaign_rows(pairs))

    return form, raw_rows, normalize(form.get("start_at")) or excel_start, normalize(form.get("end_at")) or excel_end


def campaign_rows(rows: list[GiftRow]) -> list[dict[str, str]]:
    return [{"primary": row.primary_display, "gift": row.gift_display} for row in rows]


def campaign_period(start: Any, end: Any) -> tuple[datetime.datetime | None, datetime.datetime | None]:
    try:
        start_dt = parse_datetime(start) if normalize(start) else None
        end_dt = parse_datetime(end) if normalize(end) else None
    except ValueError as error:
        raise HTTPException(status_code=400, detail=str(error)) from error
    if start_dt is not None and end_dt is not None and end_dt <= start_dt:
        raise HTTPException(status_code=400, detail="Дата завершення має бути пізнішою за дату початку.")
    return start_dt, end_dt


@app.post("/api/campaigns/preview")
async def preview_campaign_endpoint(request: Request) -> dict[str, Any]:
    fields, raw_rows, start, end = await campaign_input(request)
    start_dt, end_dt = campaign_period(start, end)
    normalize_articles = parse_bool(fields.get("normalize_articles"), True)
    use_mappings = parse_bool(fields.get("use_mappings"), True)
    fresh_export = parse_bool(fields.get("fresh_export"))

    if not raw_rows:
        raise HTTPException(status_code=400, detail="Не вказано жодного зв'язку товарів і подарунків.")

    runtime_settings = get_settings()
    credentials = Credentials(
        login=normalize(fields.get("login")) or runtime_settings.login,
        password=fields.get("password") or runtime_settings.password,
        token=normalize(fields.get("token")),
    )
    try:
        catalog = await asyncio.to_thread(campaign_catalog_for, credentials, fresh=fresh_export)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Помилка доступу до каталогу Хорошоп: {exc}")

    mappings = stored_mappings() if use_mappings else ArticleMappings.empty()
    plans = calculate_campaign_plan(raw_rows, catalog, normalize_articles=normalize_articles, mappings=mappings)

    ready_items = []
    error_items = []
    ready_count = sum(p.ready for p in plans)
    for p in plans:
        if p.ready:
            if len(ready_items) < 300:
                ready_items.append(serialise_plan(p))
        elif len(error_items) < 300:
            error_items.append(serialise_plan(p))

    return {
        "ready_items": ready_items,
        "error_items": error_items,
        "total_pairs": len(plans),
        "ready_count": ready_count,
        "error_count": len(plans) - ready_count,
        "start_at": start_dt.isoformat() if start_dt else None,
        "end_at": end_dt.isoformat() if end_dt else None,
        "catalog_source": "direct" if fresh_export else "hub",
    }


@app.post("/api/campaigns/create")
async def create_campaign_endpoint(request: Request) -> dict[str, Any]:
    fields, raw_rows, start, end = await campaign_input(request)
    name = normalize(fields.get("name"))
    if not name:
        raise HTTPException(status_code=400, detail="Вкажіть назву акції.")
    start_dt, end_dt = campaign_period(start, end)
    if start_dt is None:
        raise HTTPException(status_code=400, detail="Вкажіть дату та час початку у формі або на аркуші «Період акції».")
    if end_dt is None:
        raise HTTPException(status_code=400, detail="Вкажіть дату та час завершення у формі або на аркуші «Період акції».")

    if not raw_rows:
        raise HTTPException(status_code=400, detail="Додайте хоча б один зв'язок товару й подарунка (Excel або вручну).")

    normalize_articles = parse_bool(fields.get("normalize_articles"), True)
    use_mappings = parse_bool(fields.get("use_mappings"), True)
    activate_now = parse_bool(fields.get("activate_now"), False)
    fresh_export = parse_bool(fields.get("fresh_export"))
    runtime_settings = get_settings()
    credentials = Credentials(
        login=normalize(fields.get("login")) or runtime_settings.login,
        password=fields.get("password") or runtime_settings.password,
        token=normalize(fields.get("token")),
    )
    try:
        catalog = await asyncio.to_thread(campaign_catalog_for, credentials, fresh=fresh_export)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Помилка доступу до каталогу Хорошоп: {exc}")

    mappings = stored_mappings() if use_mappings else ArticleMappings.empty()
    plans = calculate_campaign_plan(raw_rows, catalog, normalize_articles=normalize_articles, mappings=mappings)

    ready_plans = [p for p in plans if p.ready]
    if not ready_plans:
        raise HTTPException(status_code=400, detail="Жоден товар із списку акції не знайдено в каталозі Хорошоп.")

    campaign_id = f"camp_{datetime.datetime.now().strftime('%Y%m%d')}_{uuid.uuid4().hex[:8]}"
    campaign = ScheduledCampaign(
        id=campaign_id,
        name=name,
        start_at=format_iso_dt(start_dt),
        end_at=format_iso_dt(end_dt),
        status="pending",
        normalize_articles=normalize_articles,
        use_mappings=use_mappings,
        frozen_plan=True,
        fresh_export=fresh_export,
        raw_rows=raw_rows,
        resolved_plans=[serialise_plan(p, include_images=False) for p in plans],
    )
    campaign.add_log(f"Акцію створено ({len(ready_plans)} валідних зв'язків з урахуванням варіацій).", "info")
    source = "прямий експорт Хорошоп" if fresh_export else "збережений експорт Хаба"
    campaign.add_log(f"Склад акції зафіксовано: {len({p.primary_article for p in ready_plans})} основних товарів. Джерело — {source}.", "info")
    now = datetime.datetime.now()
    start_immediately = activate_now or (start_dt <= now < end_dt)
    if start_immediately:
        campaign.add_log("Час початку настав або обрано негайний старт: запуск активації...", "info")
    campaign_storage.save(campaign)
    if start_immediately:
        await asyncio.to_thread(campaign_scheduler.activate_campaign, campaign_id)
        campaign = campaign_storage.get(campaign_id) or campaign

    return {"success": True, "campaign": campaign.to_dict()}


@app.post("/api/campaigns/{campaign_id}/activate")
async def activate_campaign_endpoint(campaign_id: str, request: Request) -> dict[str, Any]:
    body = await request.json() if await request.body() else {}
    fresh = parse_bool(body["fresh_export"]) if "fresh_export" in body else None
    ok, msg = await asyncio.to_thread(campaign_scheduler.activate_campaign, campaign_id, fresh)
    if not ok:
        raise HTTPException(status_code=400, detail=msg)
    c = campaign_storage.get(campaign_id)
    return {"success": True, "message": msg, "campaign": c.to_dict() if c else None}


@app.post("/api/campaigns/{campaign_id}/complete")
async def complete_campaign_endpoint(campaign_id: str) -> dict[str, Any]:
    ok, msg = await asyncio.to_thread(campaign_scheduler.complete_campaign, campaign_id)
    if not ok:
        raise HTTPException(status_code=400, detail=msg)
    c = campaign_storage.get(campaign_id)
    return {"success": True, "message": msg, "campaign": c.to_dict() if c else None}


@app.post("/api/campaigns/{campaign_id}/cancel")
async def cancel_campaign_endpoint(campaign_id: str, request: Request) -> dict[str, Any]:
    body = await request.json() if await request.body() else {}
    ok, msg = await asyncio.to_thread(
        campaign_scheduler.cancel_campaign, campaign_id,
        remove_gifts=parse_bool(body.get("remove_gifts"), True), article=normalize(body.get("primary_article")),
        gift=normalize(body.get("gift_article")),
    )
    if not ok:
        raise HTTPException(status_code=400, detail=msg)
    c = campaign_storage.get(campaign_id)
    return {"success": ok, "message": msg, "campaign": c.to_dict() if c else None}


@app.post("/api/campaigns/{campaign_id}/extend")
async def extend_campaign_endpoint(campaign_id: str, request: Request) -> dict[str, Any]:
    body = await request.json()
    _, end = campaign_period(None, body.get("end_at"))
    if end is None:
        raise HTTPException(status_code=400, detail="Вкажіть нову дату й час завершення.")
    ok, message = await asyncio.to_thread(
        campaign_scheduler.extend_campaign, campaign_id, end,
        normalize(body.get("primary_article")), normalize(body.get("gift_article")),
    )
    if not ok:
        raise HTTPException(status_code=400, detail=message)
    return {"success": True, "message": message}


@app.delete("/api/campaigns/{campaign_id}")
async def delete_campaign_endpoint(campaign_id: str) -> dict[str, Any]:
    c = campaign_storage.get(campaign_id)
    if not c:
        raise HTTPException(status_code=404, detail="Акцію не знайдено.")
    deleted, message = await asyncio.to_thread(campaign_scheduler.delete_campaign, campaign_id)
    if not deleted:
        raise HTTPException(status_code=400, detail=message)
    return {"success": True}


@app.get("/api/campaigns/{campaign_id}/export")
def export_campaign_endpoint(campaign_id: str) -> Response:
    c = campaign_storage.get(campaign_id)
    if not c:
        raise HTTPException(status_code=404, detail="Акцію не знайдено.")
    content = build_campaign_excel(c)
    ascii_name = "".join(ch if (ch.isascii() and ch.isalnum()) else "_" for ch in c.name)[:30].strip("_") or "campaign"
    filename_ascii = f"{ascii_name}_{c.id}.xlsx"
    filename_utf8 = quote(f"акція_{c.name}_{c.id}.xlsx")
    return Response(
        content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{filename_ascii}"; filename*=UTF-8\'\'{filename_utf8}',
            "Cache-Control": "no-store",
        },
    )


def run_server() -> None:
    import uvicorn

    runtime_settings = get_settings()
    configure_service_output(runtime_settings)
    threading.Thread(target=images_feed.load, daemon=True).start()
    campaign_scheduler.start()
    uvicorn.run(app, host=runtime_settings.host, port=runtime_settings.port)


if __name__ == "__main__":
    run_server()
