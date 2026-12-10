"""
Клієнт-міст до ATTOYS ExportHub (http://10.10.100.3:8111) із безпечним fallback,
Telegram-сповіщенням при прямому обході та звітуванням у ExportHub (/api/report-fallback).
"""

from __future__ import annotations

import datetime
import json
import os
import threading
import time
from typing import Any, Optional

import requests

DEFAULT_EXPORTHUB_URL = "http://10.10.100.3:8111"
DEFAULT_FALLBACK_TG_TOKEN = "8741386082:AAEwwOn-nGQeg6-mKB7w_kVSrInBc2B7OVM"
DEFAULT_FALLBACK_TG_CHAT = "378120807"


class ExportHubUnavailableError(RuntimeError):
    """Raised when ExportHub cannot serve the requested catalog snapshot."""


class ExportHubBridge:
    def __init__(
        self,
        client_name: str,
        hub_url: str = DEFAULT_EXPORTHUB_URL,
        enabled: bool = True,
        timeout_seconds: int = 120,
        fallback_tg_token: str = DEFAULT_FALLBACK_TG_TOKEN,
        fallback_tg_chats: Optional[list[str]] = None,
        alert_cooldown_seconds: int = 1200,
    ) -> None:
        self.client_name = client_name
        self.hub_url = str(hub_url or DEFAULT_EXPORTHUB_URL).rstrip("/")
        self.enabled = bool(enabled)
        self.timeout_seconds = max(5, int(timeout_seconds))
        self.fallback_tg_token = str(fallback_tg_token or "").strip()
        self.fallback_tg_chats = list(fallback_tg_chats or ([DEFAULT_FALLBACK_TG_CHAT] if self.fallback_tg_token else []))
        self.alert_cooldown_seconds = max(60, int(alert_cooldown_seconds))

        self._last_alert_ts: float = 0.0
        self._pending_fallback_reports: list[dict[str, Any]] = []
        self._lock = threading.Lock()

    def fetch_catalog(
        self,
        export_type: str = "light",
        max_age_seconds: Optional[int] = 3600,
        force: bool = False,
        fields: Optional[list[str]] = None,
        trigger: str = "auto",
        allow_stale_on_error: bool = False,
        cache_only: bool = False,
    ) -> tuple[list[dict[str, Any]], dict[str, Any]]:
        if not self.enabled:
            raise ExportHubUnavailableError("ExportHub вимкнено в конфігурації.")

        params: dict[str, Any] = {
            "type": export_type,
            "client": f"{self.client_name}:{trigger}" if trigger and trigger != "auto" else self.client_name,
        }
        if force:
            params["force"] = "true"
        elif max_age_seconds is not None:
            params["max_age"] = max(0, int(max_age_seconds))
        if fields:
            params["fields"] = ",".join(fields)
        if allow_stale_on_error:
            params["allow_stale_on_error"] = "true"

        url = f"{self.hub_url}/api/catalog" + ("/cached" if cache_only else "")
        try:
            resp = requests.get(url, params=params, timeout=self.timeout_seconds)
            if resp.status_code != 200:
                raise ExportHubUnavailableError(f"HTTP {resp.status_code}: {resp.text[:200]}")
            data = resp.json()
            if not isinstance(data, dict) or data.get("status") != "OK" or not isinstance(data.get("products"), list):
                raise ExportHubUnavailableError("Некоректний формат відповіді ExportHub.")
            if not data["products"]:
                raise ExportHubUnavailableError("ExportHub повернув порожній список товарів.")
            self._flush_pending_reports_async()
            return data["products"], dict(data.get("meta") or {})
        except ExportHubUnavailableError:
            raise
        except Exception as exc:
            raise ExportHubUnavailableError(str(exc)) from exc

    def fetch_pages(
        self,
        max_age_seconds: int = 86400,
        force: bool = False,
        trigger: str = "auto",
    ) -> tuple[list[dict[str, Any]], dict[str, Any]]:
        if not self.enabled:
            raise ExportHubUnavailableError("ExportHub вимкнено в конфігурації.")
        params: dict[str, Any] = {
            "client": f"{self.client_name}:{trigger}" if trigger and trigger != "auto" else self.client_name,
        }
        if force:
            params["force"] = "true"
        else:
            params["max_age"] = max(0, int(max_age_seconds))
        try:
            resp = requests.get(f"{self.hub_url}/api/pages", params=params, timeout=self.timeout_seconds)
            if resp.status_code != 200:
                raise ExportHubUnavailableError(f"HTTP {resp.status_code}: {resp.text[:200]}")
            data = resp.json()
            if not isinstance(data, dict) or data.get("status") != "OK" or not isinstance(data.get("pages"), list):
                raise ExportHubUnavailableError("Некоректний формат відповіді ExportHub /api/pages.")
            self._flush_pending_reports_async()
            return data["pages"], dict(data.get("meta") or {})
        except ExportHubUnavailableError:
            raise
        except Exception as exc:
            raise ExportHubUnavailableError(str(exc)) from exc

    def notify_fallback(
        self,
        reason: str,
        export_type: str = "light",
        notification_settings_path: Optional[str] = None,
    ) -> None:
        """
        1) Queues a fallback report to ExportHub (/api/report-fallback).
        2) Sends a Telegram warning alert (with cooldown) so the owner knows direct Horoshop fallback happened.
        """
        occurred_at = datetime.datetime.now().astimezone().isoformat(timespec="seconds")
        event = {
            "client": self.client_name,
            "reason": str(reason)[:300],
            "export_type": export_type,
            "occurred_at": occurred_at,
        }
        with self._lock:
            self._pending_fallback_reports.append(event)
            self._pending_fallback_reports = self._pending_fallback_reports[-20:]
            now = time.time()
            should_alert = (now - self._last_alert_ts) >= self.alert_cooldown_seconds
            if should_alert:
                self._last_alert_ts = now

        # Try reporting immediately in background (if hub returned 5xx, it may still accept report)
        self._flush_pending_reports_async()

        if should_alert:
            threading.Thread(
                target=self._send_telegram_fallback_alert,
                args=(event, notification_settings_path),
                daemon=True,
            ).start()

    def _flush_pending_reports_async(self) -> None:
        with self._lock:
            if not self._pending_fallback_reports:
                return
            batch = list(self._pending_fallback_reports)
            self._pending_fallback_reports.clear()

        def _send() -> None:
            failed: list[dict[str, Any]] = []
            for ev in batch:
                try:
                    r = requests.post(f"{self.hub_url}/api/report-fallback", json=ev, timeout=5)
                    if r.status_code != 200:
                        failed.append(ev)
                except Exception:
                    failed.append(ev)
            if failed:
                with self._lock:
                    self._pending_fallback_reports = (failed + self._pending_fallback_reports)[-20:]

        threading.Thread(target=_send, daemon=True).start()

    def _send_telegram_fallback_alert(
        self,
        event: dict[str, Any],
        notification_settings_path: Optional[str] = None,
    ) -> None:
        token = self.fallback_tg_token
        chats = list(self.fallback_tg_chats)

        # Optionally enrich from project's own notification_settings.json if available
        if notification_settings_path and os.path.exists(notification_settings_path):
            try:
                with open(notification_settings_path, "r", encoding="utf-8-sig") as f:
                    ns = json.load(f)
                tg = ns.get("urgent_telegram") if (ns.get("urgent_telegram") or {}).get("enabled") else ns.get("telegram")
                if isinstance(tg, dict) and tg.get("bot_token"):
                    token = str(tg["bot_token"]).strip()
                    c_ids = [
                        str(c.get("id")).strip()
                        for c in (tg.get("chats") or [])
                        if isinstance(c, dict) and c.get("enabled", True) and str(c.get("id") or "").strip()
                    ]
                    if c_ids:
                        chats = c_ids
            except Exception:
                pass

        if not token or not chats:
            return

        text = (
            f"⚠️ <b>[{event['client']}] Прямий обхід ExportHub (Fallback!)</b>\n"
            f"• ExportHub (<code>{self.hub_url}</code>) не відповів.\n"
            f"• Причина: <code>{event['reason']}</code>\n"
            f"• Тип експорту: <b>{event['export_type'].upper()}</b>\n"
            f"• Час: <code>{event['occurred_at']}</code>\n"
            f"• Виконано прямий експорт із Хорошоп, щоб робота сервісу не зупинилась."
        )
        for chat_id in chats:
            try:
                requests.post(
                    f"https://api.telegram.org/bot{token}/sendMessage",
                    json={"chat_id": chat_id, "text": text, "parse_mode": "HTML"},
                    timeout=10,
                )
            except Exception:
                pass
