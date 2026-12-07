"""
Módulo M2 — Planificación Semanal (Máx. 4 Cupos), Postergación & Ciclo de Vida de Etapas.

Responsabilidad:
- Asignación de solicitudes por semana ISO (YYYY-Www) con tope de 4 solicitudes activas por semana.
- Creación de eventos en el calendario de Outlook local (MAPI) o Microsoft Graph.
- Ciclo de vida de 4 etapas: 'planificacion', 'caida' (Semana Caída), 'desarrollo', 'produccion'.
- Gestión de estado 'Postergado' con aviso opcional al solicitante y retiro de planificación (/eliminar).
"""

from __future__ import annotations

import html
import re
import uuid
from datetime import date, datetime, time
from typing import Any
from zoneinfo import ZoneInfo

import httpx

from app.outlook.common import OutlookGraphError, _extract_conversation_topic


class OutlookPlanningLifecycleMixin:
    """Módulo M2: Planificación por semana ISO, control de 4 cupos, postergación y ciclo de vida."""

    MAX_REQUESTS_PER_WEEK: int = 4
    messages: list[dict[str, Any]]
    planned_events: dict[str, dict[str, Any]]
    planned_by_message: dict[str, dict[str, Any]]
    sent_batches: list[dict[str, Any]]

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

        existing_in_week = [
            mid
            for mid, plan in self.planned_by_message.items()
            if plan.get("semana_iso") == semana_iso
            and plan.get("etapa", "planificacion") not in {"desarrollo", "produccion"}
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

        from app.outlook import service as _service_mod

        start_dt = datetime.combine(start, time(9, 0), tzinfo=tzinfo)
        end_dt = datetime.combine(end, time(17, 0), tzinfo=tzinfo)

        payload = {
            "subject": event_subject,
            "body": {"contentType": "HTML", "content": html_body},
            "start": {"dateTime": start_dt.isoformat(), "timeZone": time_zone},
            "end": {"dateTime": end_dt.isoformat(), "timeZone": time_zone},
        }

        try:
            response = _service_mod.httpx.post(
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
                        "etapa",
                        "es_semana_caida",
                        "historial_etapas",
                        "ultimo_lote_notificacion",
                        "ultima_notificacion_at",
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
                    "etapa",
                    "es_semana_caida",
                    "historial_etapas",
                    "ultimo_lote_notificacion",
                    "ultima_notificacion_at",
                ):
                    msg.pop(key, None)

        self._save_persisted_state()
        return {"removed": True, "removed_ids": removed_ids}

    @staticmethod
    def _compute_is_fallen_week(item: dict[str, Any]) -> bool:
        etapa = str(item.get("etapa") or "planificacion").strip().lower()
        if etapa == "caida":
            return True
        if etapa in {"desarrollo", "produccion"}:
            return False
        semana_iso = str(item.get("semana_iso") or "").strip().upper()
        if not semana_iso or semana_iso == "POSTERGADO" or item.get("estado_planificacion") == "Postergado":
            return False

        today = date.today()
        end_raw = str(item.get("semana_planificada_fin") or "").strip()
        if end_raw:
            try:
                end_dt = date.fromisoformat(end_raw[:10])
                if end_dt < today:
                    return True
            except ValueError:
                pass

        match = re.match(r"^(\d{4})-W(\d{1,2})$", semana_iso, re.IGNORECASE)
        if match:
            wk_year, wk_num = int(match.group(1)), int(match.group(2))
            cur_year, cur_wk, _ = today.isocalendar()
            if (wk_year, wk_num) < (cur_year, cur_wk):
                return True
        return False

    @classmethod
    def _enrich_stage_fields(cls, item: dict[str, Any]) -> None:
        etapa = str(item.get("etapa") or "planificacion").strip().lower()
        if etapa not in {"planificacion", "caida", "desarrollo", "produccion"}:
            etapa = "planificacion"
        item["etapa"] = etapa
        if not isinstance(item.get("historial_etapas"), dict):
            item["historial_etapas"] = {
                "planificacion_at": datetime.now().isoformat(timespec="seconds"),
                "desarrollo_at": None,
                "produccion_at": None,
            }
        item["es_semana_caida"] = cls._compute_is_fallen_week(item)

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
        prev_plan = self.planned_by_message.get(message_id, {})
        prev_history = (
            dict(prev_plan.get("historial_etapas"))
            if isinstance(prev_plan.get("historial_etapas"), dict)
            else {}
        )
        now_iso = datetime.now().isoformat(timespec="seconds")
        prev_history["planificacion_at"] = prev_history.get("planificacion_at") or now_iso
        prev_history.setdefault("desarrollo_at", None)
        prev_history.setdefault("produccion_at", None)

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
            "etapa": "planificacion",
            "historial_etapas": prev_history,
        }
        self._enrich_stage_fields(plan_info)
        if (recipient_email or "").strip():
            plan_info["remitente_email"] = recipient_email.strip()
        if (recipient_name or "").strip():
            plan_info["remitente_nombre"] = recipient_name.strip()
        self.planned_by_message[message_id] = plan_info
        for msg in self.messages:
            if msg.get("id") == message_id:
                msg.update(plan_info)
        self._save_persisted_state()

    _PLAN_MERGE_FIELDS = (
        "semana_planificada_inicio",
        "semana_planificada_fin",
        "semana_iso",
        "semana_numero",
        "outlook_event_id",
        "estado_planificacion",
        "postergado_por_proyecto",
        "etapa",
        "es_semana_caida",
        "historial_etapas",
        "ultimo_lote_notificacion",
        "ultima_notificacion_at",
    )

    def _apply_planned_metadata(self, messages: list[dict[str, Any]]) -> None:
        by_topic: dict[str, tuple[str, dict[str, Any]]] = {}
        for pid, pdata in self.planned_by_message.items():
            if not isinstance(pdata, dict):
                continue
            topic_cf = _extract_conversation_topic(
                str(pdata.get("subject") or ""),
                str(pdata.get("conversation_topic") or ""),
            ).casefold()
            if topic_cf and topic_cf != "(sin asunto)":
                by_topic[topic_cf] = (pid, pdata)

        remapped_ids: dict[str, tuple[str, dict[str, Any]]] = {}
        for msg in messages:
            msg_id = str(msg.get("id") or "")
            plan_data: dict[str, Any] | None = None
            matched_old_id: str | None = None

            if msg_id and msg_id in self.planned_by_message:
                plan_data = self.planned_by_message[msg_id]
            else:
                msg_topic_cf = _extract_conversation_topic(
                    str(msg.get("subject") or ""),
                    str(msg.get("conversation_topic") or ""),
                ).casefold()
                if msg_topic_cf and msg_topic_cf in by_topic:
                    matched_old_id, plan_data = by_topic[msg_topic_cf]

            if plan_data is not None:
                self._enrich_stage_fields(plan_data)
                for key in self._PLAN_MERGE_FIELDS:
                    if key in plan_data:
                        msg[key] = plan_data[key]
                if not msg.get("remitente_nombre") and plan_data.get("remitente_nombre"):
                    msg["remitente_nombre"] = plan_data["remitente_nombre"]
                if (
                    matched_old_id
                    and msg_id
                    and matched_old_id != msg_id
                    and matched_old_id not in remapped_ids
                ):
                    remapped_ids[matched_old_id] = (msg_id, plan_data)

        if remapped_ids:
            for old_id, (new_id, plan_data) in remapped_ids.items():
                self.planned_by_message.pop(old_id, None)
                updated_plan = dict(plan_data)
                updated_plan["message_id"] = new_id
                self.planned_by_message[new_id] = updated_plan
            self._save_persisted_state()

    def list_planned_messages(self) -> list[dict[str, Any]]:
        planned: list[dict[str, Any]] = []
        seen: set[str] = set()
        valid_states = {"Planificado", "Postergado", "Semana Caída", "En Desarrollo", "En Producción"}
        for msg in self.messages:
            msg_id = str(msg.get("id") or "")
            if msg.get("estado_planificacion") in valid_states and msg_id not in seen:
                self._enrich_stage_fields(msg)
                seen.add(msg_id)
                planned.append(msg)
        for msg_id, plan in self.planned_by_message.items():
            if msg_id not in seen:
                self._enrich_stage_fields(plan)
                planned.append(plan)
        planned.sort(key=lambda item: str(item.get("semana_planificada_inicio") or "ZZZZ"))
        return planned

    def _apply_stage_transition_to_records(
        self,
        *,
        message_ids: list[str],
        items: list[dict[str, Any]],
        nueva_etapa: str,
        batch_id: str | None,
        now_iso: str,
        new_start_date: date | None = None,
        new_end_date: date | None = None,
    ) -> list[dict[str, Any]]:
        stage_labels = {
            "planificacion": "Planificado",
            "caida": "Semana Caída",
            "desarrollo": "En Desarrollo",
            "produccion": "En Producción",
        }
        estado_label = stage_labels.get(nueva_etapa, "Planificado")

        items_by_id = {str(it.get("message_id") or ""): it for it in items if it.get("message_id")}
        target_ids = [str(mid).strip() for mid in message_ids if str(mid).strip()]
        target_topics_cf: set[str] = set()

        new_semana_iso: str | None = None
        new_semana_num: int | None = None
        new_start_str: str | None = None
        new_end_str: str | None = None
        if new_start_date and new_end_date:
            if new_end_date < new_start_date:
                raise OutlookGraphError("end_date_before_start_date", status_code=400)
            iso_year, iso_week, _ = new_start_date.isocalendar()
            new_semana_iso = f"{iso_year}-W{iso_week:02d}"
            new_semana_num = iso_week
            new_start_str = new_start_date.isoformat()
            new_end_str = new_end_date.isoformat()

        updated_records: list[dict[str, Any]] = []
        for mid in target_ids:
            fallback_item = items_by_id.get(mid, {})
            plan = self.planned_by_message.get(mid)
            if plan is None:
                subj = _extract_conversation_topic(str(fallback_item.get("subject") or "(Sin asunto)"))
                plan = {
                    "message_id": mid,
                    "subject": subj,
                    "semana_planificada_inicio": str(fallback_item.get("semana_planificada_inicio") or ""),
                    "semana_planificada_fin": str(fallback_item.get("semana_planificada_fin") or ""),
                    "semana_iso": str(fallback_item.get("semana_iso") or ""),
                    "semana_numero": None,
                    "outlook_event_id": f"stage-{nueva_etapa}",
                    "estado_planificacion": estado_label,
                    "postergado_por_proyecto": str(fallback_item.get("postergado_por_proyecto") or "No"),
                    "remitente_email": str(fallback_item.get("correo") or ""),
                    "remitente_nombre": str(fallback_item.get("usuario") or ""),
                    "etapa": nueva_etapa,
                    "historial_etapas": {
                        "planificacion_at": now_iso,
                        "desarrollo_at": None,
                        "produccion_at": None,
                    },
                }
                self.planned_by_message[mid] = plan

            if fallback_item.get("correo") and not plan.get("remitente_email"):
                plan["remitente_email"] = str(fallback_item["correo"]).strip()
            if fallback_item.get("usuario") and not plan.get("remitente_nombre"):
                plan["remitente_nombre"] = str(fallback_item["usuario"]).strip()

            if new_semana_iso and new_start_str and new_end_str:
                plan["semana_iso"] = new_semana_iso
                plan["semana_numero"] = new_semana_num
                plan["semana_planificada_inicio"] = new_start_str
                plan["semana_planificada_fin"] = new_end_str

            plan["etapa"] = nueva_etapa
            plan["estado_planificacion"] = estado_label
            if not isinstance(plan.get("historial_etapas"), dict):
                plan["historial_etapas"] = {
                    "planificacion_at": now_iso,
                    "desarrollo_at": None,
                    "produccion_at": None,
                }
            if nueva_etapa == "desarrollo":
                plan["historial_etapas"]["desarrollo_at"] = now_iso
            elif nueva_etapa == "produccion":
                if not plan["historial_etapas"].get("desarrollo_at"):
                    plan["historial_etapas"]["desarrollo_at"] = now_iso
                plan["historial_etapas"]["produccion_at"] = now_iso
            elif nueva_etapa == "caida":
                plan["historial_etapas"]["caida_at"] = now_iso
            elif nueva_etapa == "planificacion":
                plan["historial_etapas"]["planificacion_at"] = now_iso

            if batch_id:
                plan["ultimo_lote_notificacion"] = batch_id
                plan["ultima_notificacion_at"] = now_iso

            self._enrich_stage_fields(plan)
            updated_records.append(plan)
            topic_cf = _extract_conversation_topic(str(plan.get("subject") or "")).casefold()
            if topic_cf and topic_cf != "(sin asunto)":
                target_topics_cf.add(topic_cf)

        target_set = set(target_ids)
        for msg in self.messages:
            msg_id = str(msg.get("id") or "")
            msg_topic_cf = _extract_conversation_topic(
                str(msg.get("subject") or ""),
                str(msg.get("conversation_topic") or ""),
            ).casefold()
            if msg_id in target_set and msg_id in self.planned_by_message:
                msg.update(self.planned_by_message[msg_id])
            elif msg_topic_cf and msg_topic_cf in target_topics_cf:
                matching_plan = next(
                    (
                        p
                        for p in updated_records
                        if _extract_conversation_topic(str(p.get("subject") or "")).casefold() == msg_topic_cf
                    ),
                    None,
                )
                if matching_plan:
                    msg.update(matching_plan)

        self._save_persisted_state()
        return updated_records

    def transition_stage_and_notify(
        self,
        *,
        message_ids: list[str],
        items: list[dict[str, Any]],
        nueva_etapa: str,
        notify_users: bool = False,
        include_excel: bool = True,
        mode: str = "send",
        scheduled_at: str | None = None,
        recipients: list[str] | None = None,
        cc_recipients: list[str] | None = None,
        subject: str = "",
        intro_text: str = "",
        filename: str = "Seguimiento_Helpdesk.xlsx",
        new_start_date: date | None = None,
        new_end_date: date | None = None,
    ) -> dict[str, Any]:
        if not message_ids:
            raise OutlookGraphError("Debes seleccionar al menos una solicitud.", status_code=400)

        now_iso = datetime.now().isoformat(timespec="seconds")
        batch_record: dict[str, Any] | None = None

        if notify_users:
            clean_recipients = [r.strip() for r in (recipients or []) if r and "@" in r]
            if not clean_recipients:
                for it in items:
                    addr = str(it.get("correo") or "").strip()
                    if "@" in addr and addr not in clean_recipients:
                        clean_recipients.append(addr)
            if not clean_recipients:
                raise OutlookGraphError(
                    "Debes indicar al menos un correo destinatario válido para notificar el cambio de etapa.",
                    status_code=400,
                )

            stage_titles = {
                "planificacion": "EN PLANIFICACIÓN",
                "caida": "SEMANA CAÍDA / REPROGRAMACIÓN",
                "desarrollo": "EN DESARROLLO",
                "produccion": "EN PRODUCCIÓN",
            }
            stage_badge = stage_titles.get(nueva_etapa, nueva_etapa.upper())
            default_subj = f"[Helpdesk] Actualización de etapa: {stage_badge}"
            final_subject = (subject or "").strip() or default_subj
            default_intro = (
                f"Estimados usuarios,\n"
                f"Les informamos que las siguientes solicitudes registradas en Helpdesk han pasado a la etapa: {stage_badge}."
            )
            final_intro = (intro_text or "").strip() or default_intro

            rows_for_email: list[dict[str, Any]] = []
            for it in items:
                rows_for_email.append(
                    {
                        "semana": str(it.get("semana") or it.get("semana_iso") or "Planificado"),
                        "postergado_por_proyecto": f"Etapa: {stage_badge}",
                        "usuario": str(it.get("usuario") or ""),
                        "correo": str(it.get("correo") or ""),
                        "asunto": str(it.get("subject") or ""),
                    }
                )
            if not rows_for_email:
                for mid in message_ids:
                    p = self.planned_by_message.get(mid, {})
                    rows_for_email.append(
                        {
                            "semana": str(p.get("semana_iso") or "Planificado"),
                            "postergado_por_proyecto": f"Etapa: {stage_badge}",
                            "usuario": str(p.get("remitente_nombre") or ""),
                            "correo": str(p.get("remitente_email") or ""),
                            "asunto": str(p.get("subject") or ""),
                        }
                    )

            batch_record = self.send_planning_excel_email(
                recipients=clean_recipients,
                cc_recipients=cc_recipients or [],
                subject=final_subject,
                intro_text=final_intro,
                rows=rows_for_email,
                filename=filename or f"Seguimiento_{nueva_etapa}_Helpdesk.xlsx",
                mode=mode,
                scheduled_at=scheduled_at,
                message_ids=message_ids,
                mark_stage=nueva_etapa,
            )
            updated = self._apply_stage_transition_to_records(
                message_ids=message_ids,
                items=items,
                nueva_etapa=nueva_etapa,
                batch_id=str(batch_record.get("batch_id") or ""),
                now_iso=now_iso,
                new_start_date=new_start_date,
                new_end_date=new_end_date,
            )
        else:
            updated = self._apply_stage_transition_to_records(
                message_ids=message_ids,
                items=items,
                nueva_etapa=nueva_etapa,
                batch_id=None,
                now_iso=now_iso,
                new_start_date=new_start_date,
                new_end_date=new_end_date,
            )

        return {
            "updated_count": len(updated),
            "nueva_etapa": nueva_etapa,
            "notified": bool(batch_record is not None),
            "batch": batch_record,
            "items": updated,
        }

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

            final_notify_subject = (
                notify_subject.strip()
                or f"Actualización de su solicitud: {subject} - Helpdesk"
            )
            if notify_mode == "display":
                self._dispatch_notice_via_outlook_com(
                    recipient_email=clean_recipient,
                    notify_subject=final_notify_subject,
                    html_notice=html_notice,
                    mode="display",
                    scheduled_dt=scheduled_dt,
                )
                notification_status = "draft_scheduled" if scheduled_dt else "draft_opened"
            elif scheduled_dt is not None:
                try:
                    import pythoncom  # type: ignore[import-not-found,import-untyped]
                    import win32com.client  # type: ignore[import-not-found,import-untyped]

                    pythoncom.CoInitialize()
                    try:
                        win32com.client.Dispatch("Outlook.Application")
                    finally:
                        pythoncom.CoUninitialize()
                except ImportError as exc:
                    raise OutlookGraphError("pywin32_not_installed", status_code=503) from exc
                except Exception as exc:
                    raise OutlookGraphError(
                        "No se pudo conectar con Outlook local para programar el aviso.",
                        status_code=503,
                    ) from exc
                notification_status = "scheduled"
            else:
                self._dispatch_notice_via_outlook_com(
                    recipient_email=clean_recipient,
                    notify_subject=final_notify_subject,
                    html_notice=html_notice,
                    mode="send",
                    scheduled_dt=None,
                )
                notification_status = "sent"

            self.sent_batches.append(
                {
                    "batch_id": f"aviso-{uuid.uuid4().hex[:8]}",
                    "batch_type": "notice",
                    "scheduler_managed": bool(scheduled_dt is not None and notify_mode == "send"),
                    "created_at": datetime.now().isoformat(timespec="seconds"),
                    "scheduled_for": scheduled_dt.isoformat(timespec="minutes") if scheduled_dt else None,
                    "subject": final_notify_subject,
                    "html_notice": html_notice,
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
                    appointment = outlook.CreateItem(1)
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
