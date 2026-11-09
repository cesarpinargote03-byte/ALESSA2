from __future__ import annotations

import html
import io
import json
import os
import re
import shutil
import tempfile
import uuid
import zipfile
from collections import Counter
from datetime import date, datetime, time
from typing import Any
from zoneinfo import ZoneInfo

import httpx

# Folders generated internally by Outlook/Exchange or trash/junk that should not be mixed with user mail
_IGNORED_FOLDER_NAMES = frozenset(
    {
        "sync issues",
        "problemas de sincronización",
        "conflicts",
        "conflictos",
        "local failures",
        "errores locales",
        "server failures",
        "errores del servidor",
        "conversation action settings",
        "configuración de acciones de conversación",
        "quick step settings",
        "configuración de pasos rápidos",
        "rss feeds",
        "fuentes rss",
        "externalcontacts",
        "files",
        "archivos",
        "deleted items",
        "elementos eliminados",
        "junk email",
        "correo electrónico no deseado",
        "correo no deseado",
        "outbox",
        "bandeja de salida",
        "drafts",
        "borradores",
        "conversation history",
        "historial de conversaciones",
        "yammer root",
    }
)

# Cached SMTP address on the message header itself (no network call to Active Directory!)
_PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001E"
_REPLY_PREFIX_RE = re.compile(
    r"^(?:\s*(?:re|rv|fw|fwd|res|enc|tr|aw|wg)\s*(?:\[\d+\])?\s*:\s*)+",
    re.IGNORECASE,
)


def _extract_conversation_topic(subject: str, raw_topic: str = "") -> str:
    """Return clean conversation topic without RE:/RV:/FW: prefixes."""
    base = (raw_topic or subject or "").strip()
    cleaned = _REPLY_PREFIX_RE.sub("", base).strip()
    return cleaned or base or "(Sin asunto)"


class OutlookGraphError(RuntimeError):
    def __init__(self, message: str, *, status_code: int | None = None) -> None:
        self.message = message
        self.status_code = status_code
        super().__init__(message)


class OutlookGraphService:
    MAX_REQUESTS_PER_WEEK = 4

    def __init__(self, admin_email: str | None = None) -> None:
        self.admin_email = (admin_email or "").strip().casefold()
        self.messages: list[dict[str, Any]] = []
        self.planned_events: dict[str, dict[str, Any]] = {}
        self.planned_by_message: dict[str, dict[str, Any]] = {}
        self.sent_batches: list[dict[str, Any]] = []
        self._load_persisted_state()

    @staticmethod
    def _state_file_path() -> str:
        base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
        data_dir = os.path.join(base_dir, "data")
        os.makedirs(data_dir, exist_ok=True)
        return os.path.join(data_dir, "planning_state.json")

    def _load_persisted_state(self) -> None:
        if self.admin_email == "admin@example.com":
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
        if self.admin_email == "admin@example.com":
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

    def sync_messages(
        self,
        access_token: str,
        *,
        limit: int = 2000,
        folder: str | None = None,
    ) -> dict[str, Any]:
        if access_token == "local-outlook-mapi":
            return self._sync_local_outlook_messages(limit_per_folder=limit, target_folder=folder)

        params = {
            "$select": "id,subject,from,receivedDateTime,parentFolderId,categories",
            "$orderby": "receivedDateTime desc",
            "$top": max(1, min(int(limit), 100)),
        }
        url = "https://graph.microsoft.com/v1.0/me/messages"
        headers = {"Authorization": f"Bearer {access_token}"}

        try:
            response = httpx.get(url, headers=headers, params=params, timeout=30.0)
            response.raise_for_status()
        except httpx.HTTPStatusError as exc:
            retry_after = exc.response.headers.get("Retry-After") if exc.response else None
            if exc.response is not None and exc.response.status_code == 429:
                raise OutlookGraphError(
                    f"graph_rate_limited_retry_after_{retry_after or 0}s",
                    status_code=429,
                ) from exc
            raise OutlookGraphError(
                "graph_request_failed",
                status_code=exc.response.status_code if exc.response else None,
            ) from exc
        except httpx.RequestError as exc:
            raise OutlookGraphError("graph_unavailable") from exc

        payload = response.json()
        values = payload.get("value", [])
        normalized: list[dict[str, Any]] = []
        for item in values:
            sender = item.get("from") or {}
            email_address = (sender.get("emailAddress") or {}).get("address") or ""
            received_at = item.get("receivedDateTime")
            categories = [
                str(cat).strip()
                for cat in (item.get("categories") or [])
                if isinstance(cat, str) and str(cat).strip()
            ]
            category = categories[0] if categories else None
            folder_path = folder or item.get("parentFolderId") or "Inbox"
            normalized.append(
                {
                    "id": item.get("id"),
                    "subject": item.get("subject") or "",
                    "remitente_email": email_address,
                    "carpeta_origen": folder_path,
                    "carpeta_nombre": folder_path.split("/")[-1],
                    "categoria": category,
                    "categorias": categories,
                    "ano_fiscal": (
                        int(received_at[:4])
                        if isinstance(received_at, str) and len(received_at) >= 4 and received_at[:4].isdigit()
                        else None
                    ),
                    "received_at": received_at,
                    "raw": item,
                }
            )

        self._apply_planned_metadata(normalized)
        self.messages = normalized
        return {
            "count": len(normalized),
            "messages": normalized,
            "summary": self.get_filter_summary(),
        }

    def _sync_local_outlook_messages(
        self,
        *,
        limit_per_folder: int = 2000,
        target_folder: str | None = None,
    ) -> dict[str, Any]:
        """Ultra-fast local Outlook MAPI sync using Folder.GetTable().GetArray() batching."""
        try:
            import pythoncom  # type: ignore[import-not-found,import-untyped]
            import win32com.client  # type: ignore[import-not-found,import-untyped]
        except ImportError as exc:
            raise OutlookGraphError("pywin32_not_installed", status_code=503) from exc

        pythoncom.CoInitialize()
        try:
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                namespace = outlook.GetNamespace("MAPI")
            except Exception as exc:
                raise OutlookGraphError("local_outlook_unavailable", status_code=503) from exc

            roots = self._select_mailbox_roots(namespace)
            normalized: list[dict[str, Any]] = []
            seen_ids: set[str] = set()
            target_cf = target_folder.strip().casefold() if target_folder else None
            max_per_folder = max(1, int(limit_per_folder)) if limit_per_folder else 999999

            for store_name, root_folder in roots:
                for folder_path, folder_name, outlook_folder in self._walk_mail_folders(root_folder):
                    if target_cf and (
                        target_cf != folder_path.casefold()
                        and target_cf != folder_name.casefold()
                        and not folder_path.casefold().startswith(f"{target_cf}/")
                    ):
                        continue

                    folder_msgs = self._read_folder_fast(
                        outlook_folder,
                        folder_path=folder_path,
                        folder_name=folder_name,
                        store_name=store_name,
                        max_items=max_per_folder,
                        seen_ids=seen_ids,
                    )
                    normalized.extend(folder_msgs)

            normalized.sort(
                key=lambda msg: str(msg.get("received_at") or ""),
                reverse=True,
            )
            self._apply_planned_metadata(normalized)
            self.messages = normalized
            return {
                "count": len(normalized),
                "messages": normalized,
                "summary": self.get_filter_summary(),
            }
        finally:
            pythoncom.CoUninitialize()

    def _read_folder_fast(
        self,
        outlook_folder: Any,
        *,
        folder_path: str,
        folder_name: str,
        store_name: str,
        max_items: int,
        seen_ids: set[str],
    ) -> list[dict[str, Any]]:
        """Read all mail items in a folder using MAPI GetTable().GetArray() (1 COM call per folder)."""
        results: list[dict[str, Any]] = []
        try:
            table = outlook_folder.GetTable()
            table.Columns.RemoveAll()
            table.Columns.Add("EntryID")
            table.Columns.Add("Subject")
            table.Columns.Add("ReceivedTime")
            table.Columns.Add("Categories")
            table.Columns.Add("SenderName")
            table.Columns.Add("SenderEmailAddress")
            table.Columns.Add("MessageClass")
            table.Columns.Add(_PR_SENDER_SMTP_ADDRESS)
            has_conv_topic = False
            try:
                table.Columns.Add("ConversationTopic")
                has_conv_topic = True
            except Exception:
                pass
            try:
                table.Sort("[ReceivedTime]", True)
            except Exception:
                pass

            if table.EndOfTable:
                return results

            rows = table.GetArray(max_items)
            for row in rows:
                try:
                    entry_id = str(row[0] or "")
                    if not entry_id or entry_id in seen_ids:
                        continue
                    msg_class = str(row[6] or "")
                    if msg_class and not msg_class.upper().startswith("IPM.NOTE"):
                        continue

                    seen_ids.add(entry_id)
                    subject = str(row[1] or "")
                    received_time = row[2]
                    raw_categories = str(row[3] or "").strip()
                    sender_name = str(row[4] or "").strip()
                    sender_addr = str(row[5] or "").strip()
                    smtp_prop = str(row[7] or "").strip() if len(row) > 7 else ""
                    raw_topic = (
                        str(row[8] or "").strip()
                        if has_conv_topic and len(row) > 8
                        else ""
                    )
                    conversation_topic = _extract_conversation_topic(subject, raw_topic)

                    if smtp_prop and "@" in smtp_prop:
                        sender_email = smtp_prop
                    elif sender_addr and not sender_addr.startswith("/O=") and "@" in sender_addr:
                        sender_email = sender_addr
                    else:
                        sender_email = sender_name or sender_addr or "desconocido@outlook"

                    categories = (
                        [cat.strip() for cat in re.split(r"[;,]", raw_categories) if cat.strip()]
                        if raw_categories
                        else []
                    )
                    primary_category = categories[0] if categories else None

                    received_iso: str | None = None
                    fiscal_year: int | None = None
                    if received_time is not None:
                        try:
                            fiscal_year = int(received_time.year)
                            received_iso = datetime(
                                received_time.year,
                                received_time.month,
                                received_time.day,
                                received_time.hour,
                                received_time.minute,
                                received_time.second,
                            ).isoformat()
                        except Exception:
                            received_iso = str(received_time)

                    results.append(
                        {
                            "id": entry_id,
                            "subject": subject,
                            "conversation_topic": conversation_topic,
                            "remitente_email": sender_email,
                            "remitente_nombre": sender_name,
                            "carpeta_origen": folder_path,
                            "carpeta_nombre": folder_name,
                            "bandeja_cuenta": store_name,
                            "categoria": primary_category,
                            "categorias": categories,
                            "ano_fiscal": fiscal_year,
                            "received_at": received_iso,
                        }
                    )
                except Exception:
                    continue
            return results
        except Exception:
            # Fallback to item-by-item reading if GetTable is unsupported on a special folder
            try:
                items = outlook_folder.Items
                total_in_folder = int(items.Count)
                if total_in_folder == 0:
                    return results
                items.Sort("[ReceivedTime]", True)
                to_read = min(total_in_folder, max_items)
                for idx in range(1, to_read + 1):
                    try:
                        item = items.Item(idx)
                        if getattr(item, "Class", None) != 43:
                            continue
                        entry_id = str(getattr(item, "EntryID", "") or "")
                        if not entry_id or entry_id in seen_ids:
                            continue
                        seen_ids.add(entry_id)
                        results.append(
                            self._normalize_local_mail_item(
                                item,
                                folder_path=folder_path,
                                folder_name=folder_name,
                                store_name=store_name,
                            )
                        )
                    except Exception:
                        continue
            except Exception:
                pass
            return results

    def _select_mailbox_roots(self, namespace: Any) -> list[tuple[str, Any]]:
        """Return (store_name, root_folder) for all mail stores (primary + archives)."""
        all_stores: list[tuple[str, Any]] = []
        seen_roots: set[str] = set()

        try:
            stores = namespace.Stores
            for idx in range(1, int(stores.Count) + 1):
                try:
                    store = stores.Item(idx)
                    display_name = str(getattr(store, "DisplayName", f"Buzón {idx}"))
                    root_folder = store.GetRootFolder()
                    root_id = str(getattr(root_folder, "EntryID", display_name))
                    if root_id not in seen_roots:
                        seen_roots.add(root_id)
                        all_stores.append((display_name, root_folder))
                except Exception:
                    continue
        except Exception:
            pass

        if all_stores:
            return all_stores

        try:
            inbox = namespace.GetDefaultFolder(6)
            parent = getattr(inbox, "Parent", inbox)
            store_name = str(getattr(parent, "Name", "") or self.admin_email or "Outlook")
            return [(store_name, parent)]
        except Exception:
            return []

    def _walk_mail_folders(
        self,
        parent_folder: Any,
        prefix: str = "",
        depth: int = 0,
    ) -> list[tuple[str, str, Any]]:
        """Recursively walk mail folders and subfolders up to depth 5."""
        if depth > 5:
            return []

        discovered: list[tuple[str, str, Any]] = []
        try:
            subfolders = parent_folder.Folders
            count = int(subfolders.Count)
        except Exception:
            return discovered

        for idx in range(1, count + 1):
            try:
                folder = subfolders.Item(idx)
                name = str(getattr(folder, "Name", "") or "").strip()
                if not name or name.casefold() in _IGNORED_FOLDER_NAMES:
                    continue

                default_item_type = getattr(folder, "DefaultItemType", 0)
                folder_path = f"{prefix}/{name}" if prefix else name

                if default_item_type == 0:
                    discovered.append((folder_path, name, folder))
                    discovered.extend(
                        self._walk_mail_folders(folder, prefix=folder_path, depth=depth + 1)
                    )
            except Exception:
                continue

        return discovered

    @staticmethod
    def _extract_sender_email(item: Any) -> str:
        """Extract sender email purely from local MAPI cache (0ms, no AD network lookup)."""
        try:
            address = str(getattr(item, "SenderEmailAddress", "") or "").strip()
            if address and not address.startswith("/O=") and "@" in address:
                return address

            prop_accessor = getattr(item, "PropertyAccessor", None)
            if prop_accessor is not None:
                try:
                    smtp = prop_accessor.GetProperty(_PR_SENDER_SMTP_ADDRESS)
                    if smtp and "@" in str(smtp):
                        return str(smtp).strip()
                except Exception:
                    pass

            sender_name = str(getattr(item, "SenderName", "") or "").strip()
            return sender_name or address or "desconocido@outlook"
        except Exception:
            return "desconocido@outlook"

    @classmethod
    def _normalize_local_mail_item(
        cls,
        item: Any,
        *,
        folder_path: str,
        folder_name: str,
        store_name: str,
    ) -> dict[str, Any]:
        raw_categories = str(getattr(item, "Categories", "") or "").strip()
        categories = (
            [cat.strip() for cat in re.split(r"[;,]", raw_categories) if cat.strip()]
            if raw_categories
            else []
        )
        primary_category = categories[0] if categories else None

        received_time = getattr(item, "ReceivedTime", None)
        received_iso: str | None = None
        fiscal_year: int | None = None
        if received_time is not None:
            try:
                fiscal_year = int(received_time.year)
                received_iso = datetime(
                    received_time.year,
                    received_time.month,
                    received_time.day,
                    received_time.hour,
                    received_time.minute,
                    received_time.second,
                ).isoformat()
            except Exception:
                received_iso = str(received_time)

        sender_email = cls._extract_sender_email(item)
        sender_name = str(getattr(item, "SenderName", "") or "").strip()
        subject = str(getattr(item, "Subject", "") or "")
        raw_topic = str(getattr(item, "ConversationTopic", "") or "").strip()
        conversation_topic = _extract_conversation_topic(subject, raw_topic)
        entry_id = str(getattr(item, "EntryID", "") or "")

        return {
            "id": entry_id,
            "subject": subject,
            "conversation_topic": conversation_topic,
            "remitente_email": sender_email,
            "remitente_nombre": sender_name,
            "carpeta_origen": folder_path,
            "carpeta_nombre": folder_name,
            "bandeja_cuenta": store_name,
            "categoria": primary_category,
            "categorias": categories,
            "ano_fiscal": fiscal_year,
            "received_at": received_iso,
        }

    def get_filter_summary(self) -> dict[str, Any]:
        """Return available folders, categories, and years across all synced messages."""
        folder_counts: Counter[str] = Counter()
        category_counts: Counter[str] = Counter()
        year_counts: Counter[int] = Counter()

        for msg in self.messages:
            folder = msg.get("carpeta_origen")
            if isinstance(folder, str) and folder:
                folder_counts[folder] += 1

            cats = msg.get("categorias") or (
                [msg["categoria"]] if msg.get("categoria") else []
            )
            for cat in cats:
                if isinstance(cat, str) and cat:
                    category_counts[cat] += 1

            year = msg.get("ano_fiscal")
            if isinstance(year, int):
                year_counts[year] += 1

        return {
            "total_messages": len(self.messages),
            "carpetas": [
                {"carpeta": name, "count": count}
                for name, count in sorted(folder_counts.items())
            ],
            "categorias": [
                {"categoria": name, "count": count}
                for name, count in sorted(category_counts.items())
            ],
            "anos": [
                {"ano": year, "count": count}
                for year, count in sorted(year_counts.items(), reverse=True)
            ],
        }

    def list_messages(
        self,
        *,
        categoria: str | None = None,
        ano: int | None = None,
        folder: str | None = None,
        remitente: str | None = None,
        page: int = 1,
        page_size: int = 25,
    ) -> dict[str, Any]:
        filtered = list(self.messages)

        if categoria:
            cat_cf = categoria.strip().casefold()
            filtered = [
                item
                for item in filtered
                if (item.get("categoria") or "").casefold() == cat_cf
                or any(
                    str(c).casefold() == cat_cf
                    for c in (item.get("categorias") or [])
                )
            ]
        if ano is not None:
            filtered = [item for item in filtered if item.get("ano_fiscal") == ano]
        if folder:
            folder_cf = folder.strip().casefold()
            filtered = [
                item
                for item in filtered
                if (item.get("carpeta_origen") or "").casefold() == folder_cf
                or (item.get("carpeta_nombre") or "").casefold() == folder_cf
                or (item.get("carpeta_origen") or "").casefold().startswith(f"{folder_cf}/")
            ]
        if remitente:
            rem_cf = remitente.strip().casefold()
            filtered = [
                item
                for item in filtered
                if rem_cf in (item.get("remitente_email") or "").casefold()
                or rem_cf in (item.get("remitente_nombre") or "").casefold()
            ]

        page_number = max(1, int(page))
        page_size_number = max(1, int(page_size))
        start = (page_number - 1) * page_size_number
        end = start + page_size_number
        items = filtered[start:end]

        return {
            "page": page_number,
            "page_size": page_size_number,
            "count": len(filtered),
            "items": items,
        }

    def create_event_for_message(
        self,
        access_token: str,
        *,
        message_id: str,
        start_date: str | date,
        end_date: str | date,
        time_zone: str,
        subject: str,
        body: str | None = None,
        postergado_por_proyecto: str = "No",
        recipient_email: str = "",
        recipient_name: str = "",
    ) -> dict[str, Any]:
        if not message_id:
            raise OutlookGraphError("message_id_required")

        start = self._parse_date(start_date)
        end = self._parse_date(end_date)
        if end < start:
            raise OutlookGraphError("end_date_before_start_date")

        try:
            tzinfo = ZoneInfo(time_zone)
        except Exception as exc:  # pragma: no cover - zone validation path
            raise OutlookGraphError("invalid_time_zone") from exc

        iso_year, iso_week, _ = start.isocalendar()
        semana_iso = f"{iso_year}-W{iso_week:02d}"

        self._deduplicate_all_topics()
        clean_topic_cf = _extract_conversation_topic(subject).casefold()

        # Enforce maximum of 4 planned requests per ISO week (excluding the same message or same thread topic)
        existing_in_week = [
            mid
            for mid, plan in self.planned_by_message.items()
            if plan.get("semana_iso") == semana_iso
            and mid != message_id
            and (
                not clean_topic_cf
                or clean_topic_cf == "(sin asunto)"
                or _extract_conversation_topic(str(plan.get("subject") or "")).casefold() != clean_topic_cf
            )
        ]
        if len(existing_in_week) >= self.MAX_REQUESTS_PER_WEEK:
            raise OutlookGraphError(
                f"La Semana {iso_week} ya alcanzó el límite de {self.MAX_REQUESTS_PER_WEEK} solicitudes planificadas.",
                status_code=409,
            )

        event_key = f"{message_id}:{start.isoformat()}:{end.isoformat()}"
        existing = self.planned_events.get(event_key)
        if existing is not None:
            result = {
                "message_id": message_id,
                "event_id": existing["event_id"],
                "status": "existing",
                "notification_status": "pending",
                "time_zone": time_zone,
                "start_date": start.isoformat(),
                "end_date": end.isoformat(),
                "semana_iso": semana_iso,
                "semana_numero": iso_week,
                "postergado_por_proyecto": postergado_por_proyecto or "No",
            }
            self._record_message_plan(
                message_id,
                result,
                subject=subject,
                postergado_por_proyecto=postergado_por_proyecto,
                recipient_email=recipient_email,
                recipient_name=recipient_name,
            )
            return result

        event_subject = subject.strip() or f"Planificación para {message_id}"
        html_body = body or "<p>Se programó la solicitud para revisión.</p>"

        if access_token == "local-outlook-mapi":
            event_id = self._create_local_calendar_event(
                subject=event_subject,
                body=html_body,
                start=start,
                end=end,
            )
            result = {
                "message_id": message_id,
                "event_id": event_id,
                "status": "created",
                "notification_status": "pending",
                "time_zone": time_zone,
                "start_date": start.isoformat(),
                "end_date": end.isoformat(),
                "semana_iso": semana_iso,
                "semana_numero": iso_week,
                "postergado_por_proyecto": postergado_por_proyecto or "No",
            }
            self.planned_events[event_key] = {"event_id": event_id, "start": start, "end": end}
            self._record_message_plan(
                message_id,
                result,
                subject=subject,
                postergado_por_proyecto=postergado_por_proyecto,
                recipient_email=recipient_email,
                recipient_name=recipient_name,
            )
            return result

        start_dt = datetime.combine(start, time(9, 0), tzinfo=tzinfo)
        end_dt = datetime.combine(end, time(17, 0), tzinfo=tzinfo)

        payload = {
            "subject": event_subject,
            "body": {"contentType": "HTML", "content": html_body},
            "start": {"dateTime": start_dt.isoformat(), "timeZone": time_zone},
            "end": {"dateTime": end_dt.isoformat(), "timeZone": time_zone},
        }

        try:
            response = httpx.post(
                "https://graph.microsoft.com/v1.0/me/events",
                headers={
                    "Authorization": f"Bearer {access_token}",
                    "Content-Type": "application/json",
                },
                json=payload,
                timeout=30.0,
            )
            response.raise_for_status()
        except httpx.HTTPStatusError as exc:
            if exc.response is not None and exc.response.status_code == 409:
                raise OutlookGraphError("calendar_conflict_detected", status_code=409) from exc
            raise OutlookGraphError(
                "graph_event_creation_failed",
                status_code=exc.response.status_code if exc.response else None,
            ) from exc
        except httpx.RequestError as exc:
            raise OutlookGraphError("graph_unavailable") from exc

        event = response.json()
        event_id = event.get("id")
        if not isinstance(event_id, str) or not event_id:
            raise OutlookGraphError("event_id_missing")

        result = {
            "message_id": message_id,
            "event_id": event_id,
            "status": "created",
            "notification_status": "pending",
            "time_zone": time_zone,
            "start_date": start.isoformat(),
            "end_date": end.isoformat(),
            "semana_iso": semana_iso,
            "semana_numero": iso_week,
            "postergado_por_proyecto": postergado_por_proyecto or "No",
        }
        self.planned_events[event_key] = {"event_id": event_id, "start": start, "end": end}
        self._record_message_plan(
            message_id,
            result,
            subject=subject,
            postergado_por_proyecto=postergado_por_proyecto,
            recipient_email=recipient_email,
            recipient_name=recipient_name,
        )
        return result

    def _deduplicate_all_topics(self) -> None:
        by_topic: dict[str, str] = {}
        for mid, pinfo in list(self.planned_by_message.items()):
            topic_cf = _extract_conversation_topic(str(pinfo.get("subject") or "")).casefold()
            if topic_cf and topic_cf != "(sin asunto)":
                prev_mid = by_topic.get(topic_cf)
                if prev_mid and prev_mid != mid and prev_mid in self.planned_by_message:
                    self.planned_by_message.pop(prev_mid, None)
                by_topic[topic_cf] = mid

    def _purge_same_topic_plans(self, message_id: str, subject: str) -> None:
        topic_cf = _extract_conversation_topic(subject).casefold()
        if not topic_cf or topic_cf == "(sin asunto)":
            return
        stale_ids = [
            mid
            for mid, pinfo in self.planned_by_message.items()
            if mid != message_id
            and _extract_conversation_topic(str(pinfo.get("subject") or "")).casefold() == topic_cf
        ]
        for mid in stale_ids:
            self.planned_by_message.pop(mid, None)
        if stale_ids:
            stale_set = set(stale_ids)
            for msg in self.messages:
                if msg.get("id") in stale_set:
                    for key in (
                        "semana_planificada_inicio",
                        "semana_planificada_fin",
                        "semana_iso",
                        "semana_numero",
                        "outlook_event_id",
                        "estado_planificacion",
                        "postergado_por_proyecto",
                    ):
                        msg.pop(key, None)

    def remove_message_plan(self, *, message_id: str, subject: str = "") -> dict[str, Any]:
        topic_cf = _extract_conversation_topic(subject).casefold() if subject else ""
        removed_ids: list[str] = []
        if message_id in self.planned_by_message:
            removed_plan = self.planned_by_message.pop(message_id)
            removed_ids.append(message_id)
            if not topic_cf and removed_plan.get("subject"):
                topic_cf = _extract_conversation_topic(str(removed_plan.get("subject"))).casefold()

        if topic_cf and topic_cf != "(sin asunto)":
            extra_ids = [
                mid
                for mid, pinfo in list(self.planned_by_message.items())
                if _extract_conversation_topic(str(pinfo.get("subject") or "")).casefold() == topic_cf
            ]
            for mid in extra_ids:
                self.planned_by_message.pop(mid, None)
                removed_ids.append(mid)

        removed_set = set(removed_ids) | {message_id}
        for msg in self.messages:
            msg_topic_cf = _extract_conversation_topic(
                str(msg.get("subject") or ""),
                str(msg.get("conversation_topic") or ""),
            ).casefold()
            if msg.get("id") in removed_set or (topic_cf and msg_topic_cf == topic_cf):
                for key in (
                    "semana_planificada_inicio",
                    "semana_planificada_fin",
                    "semana_iso",
                    "semana_numero",
                    "outlook_event_id",
                    "estado_planificacion",
                    "postergado_por_proyecto",
                ):
                    msg.pop(key, None)

        self._save_persisted_state()
        return {"removed": True, "removed_ids": removed_ids}

    def _record_message_plan(
        self,
        message_id: str,
        plan_result: dict[str, Any],
        *,
        subject: str,
        postergado_por_proyecto: str = "No",
        recipient_email: str = "",
        recipient_name: str = "",
    ) -> None:
        clean_subject = _extract_conversation_topic(subject)
        self._purge_same_topic_plans(message_id, clean_subject)
        plan_info: dict[str, Any] = {
            "message_id": message_id,
            "subject": clean_subject,
            "semana_planificada_inicio": plan_result["start_date"],
            "semana_planificada_fin": plan_result["end_date"],
            "semana_iso": plan_result["semana_iso"],
            "semana_numero": plan_result["semana_numero"],
            "outlook_event_id": plan_result["event_id"],
            "estado_planificacion": "Planificado",
            "postergado_por_proyecto": (postergado_por_proyecto or "No").strip() or "No",
        }
        if (recipient_email or "").strip():
            plan_info["remitente_email"] = recipient_email.strip()
        if (recipient_name or "").strip():
            plan_info["remitente_nombre"] = recipient_name.strip()
        self.planned_by_message[message_id] = plan_info
        for msg in self.messages:
            if msg.get("id") == message_id:
                msg.update(plan_info)
        self._save_persisted_state()

    def _apply_planned_metadata(self, messages: list[dict[str, Any]]) -> None:
        for msg in messages:
            msg_id = str(msg.get("id") or "")
            if msg_id and msg_id in self.planned_by_message:
                msg.update(self.planned_by_message[msg_id])

    def list_planned_messages(self) -> list[dict[str, Any]]:
        planned: list[dict[str, Any]] = []
        seen: set[str] = set()
        for msg in self.messages:
            msg_id = str(msg.get("id") or "")
            if msg.get("estado_planificacion") in {"Planificado", "Postergado"} and msg_id not in seen:
                seen.add(msg_id)
                planned.append(msg)
        for msg_id, plan in self.planned_by_message.items():
            if msg_id not in seen:
                planned.append(plan)
        planned.sort(key=lambda item: str(item.get("semana_planificada_inicio") or "ZZZZ"))
        return planned

    def list_sent_batches(self) -> list[dict[str, Any]]:
        return list(reversed(self.sent_batches))

    @staticmethod
    def _resolve_logo_path() -> str | None:
        base_dir = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
        candidates = [
            os.path.join(base_dir, "outlook-zimbra-frontend", "src", "assets", "logo-helpdesk.png"),
            os.path.join(base_dir, "outlook-zimbra-frontend", "src", "assets", "logo-helpdesk.jpg"),
        ]
        for path in candidates:
            if os.path.isfile(path):
                return path
        return None

    @classmethod
    def _get_logo_scaled_dimensions(cls, target_h_px: int = 58) -> tuple[int, int]:
        """
        Return proportional (width_px, height_px) from the PNG header so Outlook Desktop
        (which uses Word's HTML engine and requires explicit width/height attributes on <img>)
        renders the logo at the exact compact size without stretching or blowing up.
        """
        img_w, img_h = 834, 278
        logo_path = cls._resolve_logo_path()
        if logo_path:
            try:
                import struct

                with open(logo_path, "rb") as fh:
                    header = fh.read(24)
                if len(header) >= 24 and header[:8] == b"\x89PNG\r\n\x1a\n":
                    img_w, img_h = struct.unpack(">II", header[16:24])
            except Exception:
                pass
        target_w_px = int(round(target_h_px * (img_w / max(1, img_h))))
        return target_w_px, target_h_px

    @classmethod
    def build_planning_excel_bytes(cls, rows: list[dict[str, Any]]) -> bytes:
        """
        Generate a genuine .xlsx workbook matching the Helpdesk layout:
        - A1:B3 merged -> Helpdesk Logo image embedded (with 'HELPDESK' fallback)
        - Row 4 empty
        - Row 5 headers (A5:E5): SEMANA | POSTERGADO POR PROYECTO | USUARIO | CORREO | ASUNTO
        - Rows 6+: Planned items
        """
        def xml_escape(val: Any) -> str:
            return html.escape(str(val if val is not None else ""), quote=True)

        logo_path = cls._resolve_logo_path()
        has_logo = logo_path is not None

        sheet_rows_xml: list[str] = []

        # Rows 1-3: Merged A1:B3 box for LOGO HELPDESK (style s="1" = bold centered with border)
        fallback_text = "" if has_logo else "LOGO HELPDESK"
        sheet_rows_xml.append(
            '<row r="1" ht="26" customHeight="1">'
            f'<c r="A1" t="inlineStr" s="1"><is><t>{fallback_text}</t></is></c>'
            '<c r="B1" s="1"/>'
            "</row>"
        )
        sheet_rows_xml.append(
            '<row r="2" ht="26" customHeight="1">'
            '<c r="A2" s="1"/><c r="B2" s="1"/>'
            "</row>"
        )
        sheet_rows_xml.append(
            '<row r="3" ht="26" customHeight="1">'
            '<c r="A3" s="1"/><c r="B3" s="1"/>'
            "</row>"
        )
        # Row 4: Spacer row
        sheet_rows_xml.append('<row r="4" ht="16" customHeight="1"/>')

        # Row 5: Table Headers (style s="2" = bold header with border)
        headers = [
            ("A", "SEMANA"),
            ("B", "POSTERGADO POR PROYECTO"),
            ("C", "USUARIO"),
            ("D", "CORREO"),
            ("E", "ASUNTO"),
        ]
        header_cells = "".join(
            f'<c r="{col}5" t="inlineStr" s="2"><is><t>{xml_escape(text)}</t></is></c>'
            for col, text in headers
        )
        sheet_rows_xml.append(f'<row r="5" ht="22" customHeight="1">{header_cells}</row>')

        def safe_cell(val: Any) -> str:
            text = str(val if val is not None else "")
            if text.startswith(("=", "+", "-", "@", "\t", "\r")):
                text = f"'{text}"
            return xml_escape(text)

        # Data rows starting at row 6 (style s="3" = regular cell with border)
        for idx, item in enumerate(rows, start=6):
            semana_val = safe_cell(item.get("semana", ""))
            postergado_val = safe_cell(item.get("postergado_por_proyecto", "No"))
            usuario_val = safe_cell(item.get("usuario", ""))
            correo_val = safe_cell(item.get("correo", ""))
            asunto_val = safe_cell(item.get("asunto", ""))
            row_xml = (
                f'<row r="{idx}" ht="20" customHeight="1">'
                f'<c r="A{idx}" t="inlineStr" s="3"><is><t>{semana_val}</t></is></c>'
                f'<c r="B{idx}" t="inlineStr" s="3"><is><t>{postergado_val}</t></is></c>'
                f'<c r="C{idx}" t="inlineStr" s="3"><is><t>{usuario_val}</t></is></c>'
                f'<c r="D{idx}" t="inlineStr" s="3"><is><t>{correo_val}</t></is></c>'
                f'<c r="E{idx}" t="inlineStr" s="3"><is><t>{asunto_val}</t></is></c>'
                "</row>"
            )
            sheet_rows_xml.append(row_xml)

        drawing_tag = '<drawing r:id="rId1"/>' if has_logo else ""
        sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<cols>"
            '<col min="1" max="1" width="24" customWidth="1"/>'
            '<col min="2" max="2" width="28" customWidth="1"/>'
            '<col min="3" max="3" width="24" customWidth="1"/>'
            '<col min="4" max="4" width="32" customWidth="1"/>'
            '<col min="5" max="5" width="48" customWidth="1"/>'
            "</cols>"
            f"<sheetData>{''.join(sheet_rows_xml)}</sheetData>"
            '<mergeCells count="1"><mergeCell ref="A1:B3"/></mergeCells>'
            f"{drawing_tag}"
            "</worksheet>"
        )

        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="3">'
            '<font><sz val="11"/><name val="Calibri"/></font>'
            '<font><b/><sz val="12"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><name val="Calibri"/></font>'
            "</fonts>"
            '<fills count="3">'
            '<fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F4F0"/><bgColor indexed="64"/></patternFill></fill>'
            "</fills>"
            '<borders count="2">'
            "<border><left/><right/><top/><bottom/><diagonal/></border>"
            '<border>'
            '<left style="thin"><color auto="1"/></left>'
            '<right style="thin"><color auto="1"/></right>'
            '<top style="thin"><color auto="1"/></top>'
            '<bottom style="thin"><color auto="1"/></bottom>'
            "<diagonal/>"
            "</border>"
            "</borders>"
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            '<cellXfs count="4">'
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="center" vertical="center"/>'
            "</xf>"
            '<xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center"/>'
            "</xf>"
            '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
            '<alignment horizontal="left" vertical="center" wrapText="1"/>'
            "</xf>"
            "</cellXfs>"
            "</styleSheet>"
        )

        workbook_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Planificacion Helpdesk" sheetId="1" r:id="rId1"/></sheets>'
            "</workbook>"
        )

        workbook_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            "</Relationships>"
        )

        root_rels_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        )

        png_default = '<Default Extension="png" ContentType="image/png"/>' if has_logo else ""
        drawing_override = (
            '<Override PartName="/xl/drawings/drawing1.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
            if has_logo
            else ""
        )
        content_types_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f"{png_default}"
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            f"{drawing_override}"
            "</Types>"
        )

        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", content_types_xml)
            zf.writestr("_rels/.rels", root_rels_xml)
            zf.writestr("xl/workbook.xml", workbook_xml)
            zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
            zf.writestr("xl/styles.xml", styles_xml)
            zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)

            if has_logo and logo_path is not None:
                import struct

                with open(logo_path, "rb") as img_fh:
                    png_bytes = img_fh.read()
                zf.writestr("xl/media/image1.png", png_bytes)

                # Read exact PNG pixel dimensions to preserve 100% original aspect ratio (never stretch!)
                img_w, img_h = 834, 278
                if len(png_bytes) >= 24 and png_bytes[:8] == b"\x89PNG\r\n\x1a\n":
                    try:
                        img_w, img_h = struct.unpack(">II", png_bytes[16:24])
                    except Exception:
                        pass

                # Target height = 74px (704,850 EMUs), width scaled strictly by original aspect ratio
                target_h_px = 74
                target_w_px = int(round(target_h_px * (img_w / max(1, img_h))))
                cx_emu = target_w_px * 9525
                cy_emu = target_h_px * 9525

                sheet_rels_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>'
                    "</Relationships>"
                )
                drawing_rels_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>'
                    "</Relationships>"
                )
                drawing_xml = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    "<xdr:oneCellAnchor>"
                    "<xdr:from><xdr:col>0</xdr:col><xdr:colOff>457200</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>123825</xdr:rowOff></xdr:from>"
                    f'<xdr:ext cx="{cx_emu}" cy="{cy_emu}"/>'
                    "<xdr:pic>"
                    "<xdr:nvPicPr>"
                    '<xdr:cNvPr id="2" name="Logo Helpdesk"/>'
                    "<xdr:cNvPicPr><a:picLocks noChangeAspect=\"1\"/></xdr:cNvPicPr>"
                    "</xdr:nvPicPr>"
                    "<xdr:blipFill>"
                    '<a:blip r:embed="rId1"/>'
                    "<a:stretch><a:fillRect/></a:stretch>"
                    "</xdr:blipFill>"
                    "<xdr:spPr>"
                    f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx_emu}" cy="{cy_emu}"/></a:xfrm>'
                    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                    "</xdr:spPr>"
                    "</xdr:pic>"
                    "<xdr:clientData/>"
                    "</xdr:oneCellAnchor>"
                    "</xdr:wsDr>"
                )
                zf.writestr("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels_xml)
                zf.writestr("xl/drawings/_rels/drawing1.xml.rels", drawing_rels_xml)
                zf.writestr("xl/drawings/drawing1.xml", drawing_xml)

        return buf.getvalue()

    @classmethod
    def build_planning_email_html(
        cls,
        *,
        intro_text: str,
        rows: list[dict[str, Any]],
        logo_cid: str | None = None,
    ) -> str:
        """Build HTML body containing the intro text and the Helpdesk Excel table."""
        def esc(val: Any) -> str:
            return html.escape(str(val if val is not None else ""))

        body_rows_html = "".join(
            f"<tr>"
            f'<td style="border:1px solid #222;padding:7px 10px;font-family:Calibri,Arial,sans-serif;font-size:13px;">{esc(r.get("semana", ""))}</td>'
            f'<td style="border:1px solid #222;padding:7px 10px;font-family:Calibri,Arial,sans-serif;font-size:13px;">{esc(r.get("postergado_por_proyecto", "No"))}</td>'
            f'<td style="border:1px solid #222;padding:7px 10px;font-family:Calibri,Arial,sans-serif;font-size:13px;">{esc(r.get("usuario", ""))}</td>'
            f'<td style="border:1px solid #222;padding:7px 10px;font-family:Calibri,Arial,sans-serif;font-size:13px;">{esc(r.get("correo", ""))}</td>'
            f'<td style="border:1px solid #222;padding:7px 10px;font-family:Calibri,Arial,sans-serif;font-size:13px;">{esc(r.get("asunto", ""))}</td>'
            f"</tr>"
            for r in rows
        )

        paragraphs = "".join(
            f'<p style="font-family:Calibri,Arial,sans-serif;font-size:14px;color:#222;margin:0 0 10px;">{esc(line)}</p>'
            for line in (intro_text or "").splitlines()
            if line.strip()
        )

        logo_w, logo_h = cls._get_logo_scaled_dimensions(60)
        logo_cell_content = (
            f'<img src="cid:{logo_cid}" alt="HELPDESK · Gestión de Solicitudes" '
            f'width="{logo_w}" height="{logo_h}" '
            f'style="width:{logo_w}px;height:{logo_h}px;max-height:{logo_h}px;max-width:{logo_w}px;display:block;margin:0 auto;border:0;" />'
            if logo_cid
            else "LOGO HELPDESK"
        )

        return (
            f"<div>{paragraphs}"
            '<table style="border-collapse:collapse;margin-top:12px;min-width:680px;font-family:Calibri,Arial,sans-serif;">'
            "<tr>"
            '<td colspan="2" rowspan="3" style="border:1px solid #222;padding:8px 16px;text-align:center;vertical-align:middle;font-weight:700;font-size:15px;background:#ffffff;">'
            f"{logo_cell_content}"
            "</td>"
            '<td colspan="3" style="border:none;"></td>'
            "</tr>"
            '<tr><td colspan="3" style="border:none;"></td></tr>'
            '<tr><td colspan="3" style="border:none;"></td></tr>'
            '<tr><td colspan="5" style="height:14px;border:none;"></td></tr>'
            '<tr style="background:#f2f4f0;font-weight:700;">'
            '<th style="border:1px solid #222;padding:8px 10px;text-align:left;font-size:13px;">SEMANA</th>'
            '<th style="border:1px solid #222;padding:8px 10px;text-align:left;font-size:13px;">POSTERGADO POR PROYECTO</th>'
            '<th style="border:1px solid #222;padding:8px 10px;text-align:left;font-size:13px;">USUARIO</th>'
            '<th style="border:1px solid #222;padding:8px 10px;text-align:left;font-size:13px;">CORREO</th>'
            '<th style="border:1px solid #222;padding:8px 10px;text-align:left;font-size:13px;">ASUNTO</th>'
            "</tr>"
            f"{body_rows_html}"
            "</table>"
            "</div>"
        )

    @staticmethod
    def _parse_scheduled_datetime(raw: str | None) -> datetime | None:
        text = (raw or "").strip()
        if not text:
            return None
        try:
            normalized = text.replace("Z", "")
            dt = datetime.fromisoformat(normalized)
            if dt.tzinfo is not None:
                dt = dt.astimezone().replace(tzinfo=None)
        except ValueError as exc:
            raise OutlookGraphError(
                "Formato de fecha y hora programada inválido.",
                status_code=400,
            ) from exc
        if dt <= datetime.now():
            raise OutlookGraphError(
                "La fecha y hora programada debe ser posterior al momento actual.",
                status_code=400,
            )
        return dt

    @staticmethod
    def _apply_deferred_delivery(mail: Any, scheduled_dt: datetime | None) -> None:
        if scheduled_dt is None:
            return
        try:
            import pywintypes  # type: ignore[import-not-found,import-untyped]

            mail.DeferredDeliveryTime = pywintypes.Time(scheduled_dt)
        except Exception:
            mail.DeferredDeliveryTime = scheduled_dt

    def send_planning_excel_email(
        self,
        *,
        recipients: list[str],
        cc_recipients: list[str] | None = None,
        subject: str,
        intro_text: str,
        rows: list[dict[str, Any]],
        filename: str = "Planificacion_Helpdesk.xlsx",
        mode: str = "send",
        scheduled_at: str | None = None,
    ) -> dict[str, Any]:
        """
        Generate the Helpdesk Excel (.xlsx) file, attach it to an Outlook email
        with the formatted HTML table, and either open the draft in Outlook ('display'),
        schedule its delivery ('scheduled_at' via DeferredDeliveryTime), or send it immediately ('send').
        """
        clean_recipients = [r.strip() for r in recipients if r and "@" in r]
        if not clean_recipients:
            raise OutlookGraphError("Debes indicar al menos un destinatario válido.", status_code=400)
        if not rows:
            raise OutlookGraphError("No hay solicitudes en la tabla para enviar.", status_code=400)

        scheduled_dt = self._parse_scheduled_datetime(scheduled_at)

        logo_path = self._resolve_logo_path()
        logo_cid = "logo_helpdesk_umbral" if logo_path else None

        xlsx_bytes = self.build_planning_excel_bytes(rows)
        html_body = self.build_planning_email_html(intro_text=intro_text, rows=rows, logo_cid=logo_cid)

        safe_filename = re.sub(r"[^A-Za-z0-9_.-]", "_", filename or "Planificacion_Helpdesk.xlsx")
        if not safe_filename.endswith(".xlsx"):
            safe_filename += ".xlsx"

        temp_dir = tempfile.mkdtemp(prefix="umbral_excel_")
        temp_path = os.path.join(temp_dir, safe_filename)
        with open(temp_path, "wb") as fh:
            fh.write(xlsx_bytes)

        try:
            import pythoncom  # type: ignore[import-not-found,import-untyped]
            import win32com.client  # type: ignore[import-not-found,import-untyped]
        except ImportError as exc:
            raise OutlookGraphError("pywin32_not_installed", status_code=503) from exc

        pythoncom.CoInitialize()
        try:
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                mail = outlook.CreateItem(0)  # 0 == olMailItem
                mail.To = "; ".join(clean_recipients)
                if cc_recipients:
                    clean_cc = [c.strip() for c in cc_recipients if c and "@" in c]
                    if clean_cc:
                        mail.CC = "; ".join(clean_cc)
                mail.Subject = subject.strip() or "Planificación Semanal de Solicitudes - Helpdesk"
                if logo_path and logo_cid:
                    logo_att = mail.Attachments.Add(logo_path)
                    try:
                        logo_att.PropertyAccessor.SetProperty(
                            "http://schemas.microsoft.com/mapi/proptag/0x3712001F",
                            logo_cid,
                        )
                    except Exception:
                        pass
                mail.HTMLBody = html_body
                mail.Attachments.Add(temp_path)
                self._apply_deferred_delivery(mail, scheduled_dt)

                if mode == "display":
                    mail.Display(False)
                    status_label = "draft_scheduled" if scheduled_dt else "draft_opened"
                else:
                    mail.Send()
                    status_label = "scheduled" if scheduled_dt else "sent"
                    shutil.rmtree(temp_dir, ignore_errors=True)
            except Exception as exc:
                shutil.rmtree(temp_dir, ignore_errors=True)
                raise OutlookGraphError(
                    "No se pudo procesar o enviar el correo desde Outlook local. Verifica que Outlook esté abierto.",
                    status_code=503,
                ) from exc
        finally:
            pythoncom.CoUninitialize()

        batch_record = {
            "batch_id": f"plan-{uuid.uuid4().hex[:8]}",
            "created_at": datetime.now().isoformat(timespec="seconds"),
            "scheduled_for": scheduled_dt.isoformat(timespec="minutes") if scheduled_dt else None,
            "subject": subject,
            "recipients": clean_recipients,
            "cc_recipients": cc_recipients or [],
            "rows_count": len(rows),
            "filename": safe_filename,
            "status": status_label,
            "rows": rows,
        }
        self.sent_batches.append(batch_record)
        self._save_persisted_state()
        return batch_record

    def postpone_and_notify_message(
        self,
        *,
        message_id: str,
        subject: str,
        recipient_email: str = "",
        recipient_name: str = "",
        motivo_proyecto: str = "Sí — Prioridad de Proyecto",
        notify_user: bool = False,
        notify_mode: str = "display",
        notify_subject: str = "",
        notify_body: str = "",
        scheduled_at: str | None = None,
        new_start_date: date | None = None,
        new_end_date: date | None = None,
    ) -> dict[str, Any]:
        """
        Mark a request as 'Postergado' (either releasing its weekly slot or reprogramming it
        to a new week) and optionally send/display a notification email to the requester in Outlook.
        """
        if not message_id:
            raise OutlookGraphError("message_id_required", status_code=400)

        scheduled_dt = self._parse_scheduled_datetime(scheduled_at) if notify_user else None

        clean_motivo = (motivo_proyecto or "Sí — Prioridad de Proyecto").strip() or "Sí — Prioridad de Proyecto"

        if new_start_date and new_end_date:
            if new_end_date < new_start_date:
                raise OutlookGraphError("end_date_before_start_date", status_code=400)
            iso_year, iso_week, _ = new_start_date.isocalendar()
            semana_iso = f"{iso_year}-W{iso_week:02d}"
            self._deduplicate_all_topics()
            clean_topic_cf = _extract_conversation_topic(subject).casefold()
            existing_in_week = [
                mid
                for mid, plan in self.planned_by_message.items()
                if plan.get("semana_iso") == semana_iso
                and mid != message_id
                and (
                    not clean_topic_cf
                    or clean_topic_cf == "(sin asunto)"
                    or _extract_conversation_topic(str(plan.get("subject") or "")).casefold() != clean_topic_cf
                )
            ]
            if len(existing_in_week) >= self.MAX_REQUESTS_PER_WEEK:
                raise OutlookGraphError(
                    f"La Semana {iso_week} ya alcanzó el límite de {self.MAX_REQUESTS_PER_WEEK} solicitudes planificadas.",
                    status_code=409,
                )
            start_str = new_start_date.isoformat()
            end_str = new_end_date.isoformat()
            semana_num: int | None = iso_week
            ventana_label = f"Reprogramado · Semana {iso_week} ({start_str} a {end_str})"
        else:
            semana_iso = "POSTERGADO"
            start_str = "POSTERGADO"
            end_str = ""
            semana_num = None
            ventana_label = "Postergado (En espera de asignación de semana)"

        clean_subject = _extract_conversation_topic(subject)
        self._purge_same_topic_plans(message_id, clean_subject)
        plan_info: dict[str, Any] = {
            "message_id": message_id,
            "subject": clean_subject,
            "semana_planificada_inicio": start_str,
            "semana_planificada_fin": end_str,
            "semana_iso": semana_iso,
            "semana_numero": semana_num,
            "outlook_event_id": "postponed",
            "estado_planificacion": "Postergado",
            "postergado_por_proyecto": clean_motivo,
        }
        if (recipient_email or "").strip():
            plan_info["remitente_email"] = recipient_email.strip()
        if (recipient_name or "").strip():
            plan_info["remitente_nombre"] = recipient_name.strip()
        self.planned_by_message[message_id] = plan_info
        for msg in self.messages:
            if msg.get("id") == message_id:
                msg.update(plan_info)
        self._save_persisted_state()

        notification_status = "skipped"
        clean_recipient = (recipient_email or "").strip()
        if notify_user and "@" in clean_recipient:
            logo_path = self._resolve_logo_path()
            logo_cid = "logo_helpdesk_umbral" if logo_path else None

            def esc(val: Any) -> str:
                return html.escape(str(val if val is not None else ""))

            paragraphs = "".join(
                f'<p style="font-family:Calibri,Arial,sans-serif;font-size:14px;color:#1e293b;margin:0 0 10px;">{esc(line)}</p>'
                for line in (notify_body or "").splitlines()
                if line.strip()
            )
            logo_w, logo_h = self._get_logo_scaled_dimensions(56)
            logo_html = (
                f'<div style="margin-bottom:14px;">'
                f'<img src="cid:{logo_cid}" alt="HELPDESK" width="{logo_w}" height="{logo_h}" '
                f'style="width:{logo_w}px;height:{logo_h}px;max-height:{logo_h}px;max-width:{logo_w}px;display:block;border:0;" />'
                f"</div>"
                if logo_cid
                else ""
            )
            html_notice = (
                f"<div>{logo_html}{paragraphs}"
                '<table style="border-collapse:collapse;margin-top:14px;min-width:540px;font-family:Calibri,Arial,sans-serif;">'
                '<tr style="background:#f2f4f0;font-weight:700;">'
                '<th colspan="2" style="border:1px solid #222;padding:8px 12px;text-align:left;font-size:13px;">RESUMEN DE SOLICITUD — HELPDESK</th>'
                "</tr>"
                f'<tr><td style="border:1px solid #222;padding:7px 12px;font-weight:700;width:165px;font-size:13px;">REQUERIMIENTO</td><td style="border:1px solid #222;padding:7px 12px;font-size:13px;">{esc(clean_subject)}</td></tr>'
                f'<tr><td style="border:1px solid #222;padding:7px 12px;font-weight:700;font-size:13px;">ESTADO</td><td style="border:1px solid #222;padding:7px 12px;font-size:13px;color:#b45309;font-weight:700;">{esc(ventana_label)}</td></tr>'
                f'<tr><td style="border:1px solid #222;padding:7px 12px;font-weight:700;font-size:13px;">MOTIVO</td><td style="border:1px solid #222;padding:7px 12px;font-size:13px;">{esc(clean_motivo)}</td></tr>'
                "</table></div>"
            )

            try:
                import pythoncom  # type: ignore[import-not-found,import-untyped]
                import win32com.client  # type: ignore[import-not-found,import-untyped]
            except ImportError as exc:
                raise OutlookGraphError("pywin32_not_installed", status_code=503) from exc

            pythoncom.CoInitialize()
            try:
                try:
                    outlook = win32com.client.Dispatch("Outlook.Application")
                    mail = outlook.CreateItem(0)
                    mail.To = clean_recipient
                    mail.Subject = (
                        notify_subject.strip()
                        or f"Actualización de su solicitud: {subject} - Helpdesk"
                    )
                    if logo_path and logo_cid:
                        logo_att = mail.Attachments.Add(logo_path)
                        try:
                            logo_att.PropertyAccessor.SetProperty(
                                "http://schemas.microsoft.com/mapi/proptag/0x3712001F",
                                logo_cid,
                            )
                        except Exception:
                            pass
                    mail.HTMLBody = html_notice
                    self._apply_deferred_delivery(mail, scheduled_dt)
                    if notify_mode == "display":
                        mail.Display(False)
                        notification_status = "draft_scheduled" if scheduled_dt else "draft_opened"
                    else:
                        mail.Send()
                        notification_status = "scheduled" if scheduled_dt else "sent"
                except Exception as exc:
                    raise OutlookGraphError(
                        "No se pudo procesar o enviar el aviso al usuario desde Outlook local.",
                        status_code=503,
                    ) from exc
            finally:
                pythoncom.CoUninitialize()

            self.sent_batches.append(
                {
                    "batch_id": f"aviso-{uuid.uuid4().hex[:8]}",
                    "created_at": datetime.now().isoformat(timespec="seconds"),
                    "scheduled_for": scheduled_dt.isoformat(timespec="minutes") if scheduled_dt else None,
                    "subject": notify_subject.strip() or f"Aviso de postergación: {subject}",
                    "recipients": [clean_recipient],
                    "cc_recipients": [],
                    "rows_count": 1,
                    "filename": "Notificación individual de postergación",
                    "status": notification_status,
                    "rows": [
                        {
                            "message_id": message_id,
                            "semana": ventana_label,
                            "postergado_por_proyecto": clean_motivo,
                            "usuario": recipient_name or clean_recipient.split("@")[0],
                            "correo": clean_recipient,
                            "asunto": subject,
                        }
                    ],
                }
            )
            self._save_persisted_state()

        return {
            **plan_info,
            "notification_status": notification_status,
        }

    @staticmethod
    def _create_local_calendar_event(
        *,
        subject: str,
        body: str,
        start: date,
        end: date,
    ) -> str:
        try:
            import pythoncom  # type: ignore[import-not-found,import-untyped]
            import pywintypes  # type: ignore[import-not-found,import-untyped]
            import win32com.client  # type: ignore[import-not-found,import-untyped]
        except ImportError as exc:
            raise OutlookGraphError("pywin32_not_installed", status_code=503) from exc

        pythoncom.CoInitialize()
        try:
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                try:
                    appointment = outlook.CreateItem(1)  # 1 == olAppointmentItem
                except Exception:
                    namespace = outlook.GetNamespace("MAPI")
                    calendar_folder = namespace.GetDefaultFolder(9)
                    appointment = calendar_folder.Items.Add(1)

                appointment.Subject = f"[Planificación] {subject}"
                start_dt = datetime.combine(start, time(9, 0))
                end_dt = datetime.combine(end, time(17, 0))
                try:
                    appointment.Start = pywintypes.Time(start_dt)
                    appointment.End = pywintypes.Time(end_dt)
                except Exception:
                    appointment.Start = start_dt
                    appointment.End = end_dt
                appointment.Body = re.sub(r"<[^>]+>", "", body)
                appointment.ReminderSet = True
                appointment.ReminderMinutesBeforeStart = 30
                appointment.Save()
                entry_id = str(getattr(appointment, "EntryID", "") or "")
                return entry_id or f"local-evt-{start.isoformat()}"
            except Exception as exc:
                raise OutlookGraphError("local_calendar_event_creation_failed", status_code=503) from exc
        finally:
            pythoncom.CoUninitialize()

    @staticmethod
    def _parse_date(value: str | date) -> date:
        if isinstance(value, date):
            return value
        try:
            return date.fromisoformat(str(value))
        except ValueError as exc:
            raise OutlookGraphError("invalid_date") from exc
