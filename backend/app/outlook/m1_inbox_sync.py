"""
Módulo M1 — Bandeja Inteligente & Sincronización MAPI/Graph.

Responsabilidad:
- Sincronización recursiva de carpetas y subcarpetas de Outlook Desktop vía COM/MAPI (GetTable().GetArray())
  y Microsoft Graph REST API.
- Extracción de dirección SMTP en caché (PR_SENDER_SMTP_ADDRESS), tema de conversación (ConversationTopic),
  categorías y año fiscal.
- Filtrado y paginación de correos sincronizados (/api/v1/outlook/sync, /api/v1/outlook/filtros, /api/v1/correos).
"""

from __future__ import annotations

import re
from collections import Counter
from datetime import datetime
from typing import Any

import httpx

from app.outlook.common import (
     OutlookGraphError,
    _IGNORED_FOLDER_NAMES,
    _PR_SENDER_SMTP_ADDRESS,
    _extract_conversation_topic,
)


class OutlookInboxSyncMixin:
    """Módulo M1: Sincronización de buzones MAPI/Graph, resumen de filtros y consulta de bandeja."""

    admin_email: str
    messages: list[dict[str, Any]]

    def sync_messages(
        self,
        access_token: str,
        *,
        limit: int = 2000,
        folder: str | None = None,
    ) -> dict[str, Any]:
        if access_token == "local-outlook-mapi":
            return self._sync_local_outlook_messages(limit_per_folder=limit, target_folder=folder)

        from app.outlook import service as _service_mod

        params = {
            "$select": "id,subject,from,receivedDateTime,parentFolderId,categories",
            "$orderby": "receivedDateTime desc",
            "$top": max(1, min(int(limit), 100)),
        }
        url = "https://graph.microsoft.com/v1.0/me/messages"
        headers = {"Authorization": f"Bearer {access_token}"}

        try:
            response = _service_mod.httpx.get(url, headers=headers, params=params, timeout=30.0)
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
