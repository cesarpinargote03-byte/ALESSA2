"""
Fachada Unificada de Outlook (`OutlookGraphService`).

Compone los 3 módulos independientes del dominio Outlook:
- `OutlookInboxSyncMixin` (`m1_inbox_sync.py`): Módulo M1 — Bandeja Inteligente y Sincronización MAPI/Graph.
- `OutlookPlanningLifecycleMixin` (`m2_planning_lifecycle.py`): Módulo M2 — Planificación Semanal (4 Cupos), Postergación y Ciclo de Vida (`Planificación`, `Semana Caída`, `En Desarrollo`, `En Producción`).
- `OutlookExcelSchedulerMixin` (`m3_excel_scheduler.py`): Módulo M3 — Motor OpenXML Excel Marca Blanca y Planificador Automático COM (`umbral-outlook-scheduler`).
"""

from __future__ import annotations

import json
import os
import sys
import threading
from typing import Any

import httpx  # exported for unit test monkeypatching (app.outlook.service.httpx)

from app.outlook.common import (
    OutlookGraphError,
    _IGNORED_FOLDER_NAMES,
    _PR_SENDER_SMTP_ADDRESS,
    _REPLY_PREFIX_RE,
    _extract_conversation_topic,
)
from app.outlook.m1_inbox_sync import OutlookInboxSyncMixin
from app.outlook.m2_planning_lifecycle import OutlookPlanningLifecycleMixin
from app.outlook.m3_excel_scheduler import OutlookExcelSchedulerMixin

__all__ = [
    "OutlookGraphError",
    "OutlookGraphService",
    "OutlookInboxSyncMixin",
    "OutlookPlanningLifecycleMixin",
    "OutlookExcelSchedulerMixin",
    "_extract_conversation_topic",
    "httpx",
]


class OutlookGraphService(
    OutlookInboxSyncMixin,
    OutlookPlanningLifecycleMixin,
    OutlookExcelSchedulerMixin,
):
    MAX_REQUESTS_PER_WEEK = 4

    def __init__(self, admin_email: str | None = None) -> None:
        self.admin_email = (admin_email or "").strip().casefold()
        self.messages: list[dict[str, Any]] = []
        self.planned_events: dict[str, dict[str, Any]] = {}
        self.planned_by_message: dict[str, dict[str, Any]] = {}
        self.sent_batches: list[dict[str, Any]] = []
        self._scheduler_lock = threading.Lock()
        if not self._is_test_env():
            self._load_persisted_state()
            self._start_scheduler_thread()

    def _is_test_env(self) -> bool:
        return (
            self.admin_email in {"admin@example.com", "admin@empresa.com"}
            or "PYTEST_CURRENT_TEST" in os.environ
            or "pytest" in sys.modules
        )

    @staticmethod
    def _state_file_path() -> str:
        base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
        data_dir = os.path.join(base_dir, "data")
        os.makedirs(data_dir, exist_ok=True)
        return os.path.join(data_dir, "planning_state.json")

    def _load_persisted_state(self) -> None:
        if self._is_test_env():
            return
        path = self._state_file_path()
        if not os.path.isfile(path):
            return
        try:
            with open(path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            if isinstance(data.get("planned_by_message"), dict):
                raw_plans: dict[str, dict[str, Any]] = data["planned_by_message"]
                by_topic: dict[str, str] = {}
                for mid, pinfo in list(raw_plans.items()):
                    topic_cf = _extract_conversation_topic(str(pinfo.get("subject") or "")).casefold()
                    if topic_cf and topic_cf != "(sin asunto)":
                        prev_mid = by_topic.get(topic_cf)
                        if prev_mid and prev_mid != mid and prev_mid in raw_plans:
                            del raw_plans[prev_mid]
                        by_topic[topic_cf] = mid
                self.planned_by_message = raw_plans
            if isinstance(data.get("sent_batches"), list):
                self.sent_batches = data["sent_batches"]
        except Exception:
            pass

    def _save_persisted_state(self) -> None:
        if self._is_test_env():
            return
        path = self._state_file_path()
        try:
            with open(path, "w", encoding="utf-8") as fh:
                json.dump(
                    {
                        "planned_by_message": self.planned_by_message,
                        "sent_batches": self.sent_batches,
                    },
                    fh,
                    ensure_ascii=False,
                    indent=2,
                )
        except Exception:
            pass
