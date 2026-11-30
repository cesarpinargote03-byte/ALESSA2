"""
Módulo M3 — Motor OpenXML Excel Marca Blanca & Planificador Automático COM (umbral-outlook-scheduler).

Responsabilidad:
- Generación nativa de archivos .xlsx OpenXML con logo Helpdesk/Marca Blanca proporcional en A1:B3
  y protección contra inyección de fórmulas (SEC-02).
- Construcción de correos HTML con tabla ejecutiva y logo CID embebido.
- Planificador automático en segundo plano (_start_scheduler_thread) que despacha lotes programados
  a la hora exacta, resuelve destinatarios MAPI (ResolveAll()), limpia borradores huérfanos en
  Bandeja de salida y fuerza SendAndReceive(False).
- Despacho inmediato ('enviar-ahora') y cancelación de cola ('cancelar').
"""

from __future__ import annotations

import html
import io
import os
import re
import shutil
import tempfile
import threading
import time as time_module
import uuid
import zipfile
from datetime import date, datetime
from typing import Any

from app.outlook.common import OutlookGraphError


class OutlookExcelSchedulerMixin:
    """Módulo M3: Generador OpenXML .xlsx Marca Blanca, correo HTML y Scheduler Outlook COM."""

    sent_batches: list[dict[str, Any]]
    _scheduler_lock: threading.Lock

    def _start_scheduler_thread(self) -> None:
        def _worker() -> None:
            while True:
                time_module.sleep(12)
                try:
                    self._check_and_dispatch_due_batches()
                except Exception:
                    pass

        thread = threading.Thread(
            target=_worker,
            name="umbral-outlook-scheduler",
            daemon=True,
        )
        thread.start()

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
        def xml_escape(val: Any) -> str:
            return html.escape(str(val if val is not None else ""), quote=True)

        logo_path = cls._resolve_logo_path()
        has_logo = logo_path is not None

        sheet_rows_xml: list[str] = []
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
        sheet_rows_xml.append('<row r="4" ht="16" customHeight="1"/>')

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
            "<border>"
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

                img_w, img_h = 834, 278
                if len(png_bytes) >= 24 and png_bytes[:8] == b"\x89PNG\r\n\x1a\n":
                    try:
                        img_w, img_h = struct.unpack(">II", png_bytes[16:24])
                    except Exception:
                        pass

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
                    '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr>'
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

    @staticmethod
    def _populate_and_resolve_recipients(
        mail: Any,
        recipients: list[str],
        cc_recipients: list[str] | None = None,
    ) -> None:
        clean_to = [r.strip() for r in recipients if r and "@" in r]
        clean_cc = [c.strip() for c in (cc_recipients or []) if c and "@" in c]
        mail.To = "; ".join(clean_to)
        if clean_cc:
            mail.CC = "; ".join(clean_cc)
        try:
            recipients_col = getattr(mail, "Recipients", None)
            if recipients_col is not None and hasattr(recipients_col, "ResolveAll"):
                recipients_col.ResolveAll()
        except Exception:
            pass

    @staticmethod
    def _purge_unsubmitted_outbox_items(outlook: Any, subject: str) -> None:
        clean_subj = (subject or "").strip()
        if not clean_subj:
            return
        try:
            namespace = outlook.GetNamespace("MAPI")
            outbox = namespace.GetDefaultFolder(4)
            items = outbox.Items
            count = int(getattr(items, "Count", 0) or 0)
            for idx in range(count, 0, -1):
                try:
                    item = items.Item(idx)
                    item_subj = str(getattr(item, "Subject", "") or "").strip()
                    submitted = bool(getattr(item, "Submitted", True))
                    if item_subj == clean_subj and not submitted:
                        item.Delete()
                except Exception:
                    continue
        except Exception:
            pass

    @staticmethod
    def _flush_outlook_outbox(outlook: Any) -> None:
        try:
            namespace = outlook.GetNamespace("MAPI")
            namespace.SendAndReceive(False)
        except Exception:
            pass

    @staticmethod
    def _sanitize_excel_filename(filename: str | None) -> str:
        raw_base = os.path.basename(str(filename or "").strip())
        cleaned = re.sub(r"[^A-Za-z0-9_.-]", "_", raw_base).lstrip("._")
        if not cleaned or cleaned.lower() == "xlsx":
            cleaned = "Planificacion_Helpdesk.xlsx"
        if not cleaned.lower().endswith(".xlsx"):
            cleaned += ".xlsx"
        return cleaned

    def _dispatch_excel_via_outlook_com(
        self,
        *,
        recipients: list[str],
        cc_recipients: list[str] | None,
        subject: str,
        intro_text: str,
        rows: list[dict[str, Any]],
        safe_filename: str,
        mode: str = "send",
        scheduled_dt: datetime | None = None,
    ) -> None:
        logo_path = self._resolve_logo_path()
        logo_cid = "logo_helpdesk_umbral" if logo_path else None

        xlsx_bytes = self.build_planning_excel_bytes(rows)
        html_body = self.build_planning_email_html(
            intro_text=intro_text,
            rows=rows,
            logo_cid=logo_cid,
        )

        sanitized_name = self._sanitize_excel_filename(safe_filename)
        temp_dir = tempfile.mkdtemp(prefix="umbral_excel_")
        temp_path = os.path.join(temp_dir, sanitized_name)
        with open(temp_path, "wb") as fh:
            fh.write(xlsx_bytes)

        try:
            import pythoncom  # type: ignore[import-not-found,import-untyped]
            import win32com.client  # type: ignore[import-not-found,import-untyped]
        except ImportError as exc:
            shutil.rmtree(temp_dir, ignore_errors=True)
            raise OutlookGraphError("pywin32_not_installed", status_code=503) from exc

        pythoncom.CoInitialize()
        try:
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                final_subject = subject.strip() or "Planificación Semanal de Solicitudes - Helpdesk"
                if mode != "display":
                    self._purge_unsubmitted_outbox_items(outlook, final_subject)

                mail = outlook.CreateItem(0)
                self._populate_and_resolve_recipients(mail, recipients, cc_recipients)
                mail.Subject = final_subject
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

                if mode == "display":
                    self._apply_deferred_delivery(mail, scheduled_dt)
                    mail.Display(False)
                else:
                    mail.Send()
                    self._flush_outlook_outbox(outlook)
                    shutil.rmtree(temp_dir, ignore_errors=True)
            except Exception as exc:
                shutil.rmtree(temp_dir, ignore_errors=True)
                raise OutlookGraphError(
                    "No se pudo procesar o enviar el correo desde Outlook local. Verifica que Outlook esté abierto.",
                    status_code=503,
                ) from exc
        finally:
            pythoncom.CoUninitialize()

    def _dispatch_notice_via_outlook_com(
        self,
        *,
        recipient_email: str,
        notify_subject: str,
        html_notice: str,
        mode: str = "send",
        scheduled_dt: datetime | None = None,
    ) -> None:
        logo_path = self._resolve_logo_path()
        logo_cid = "logo_helpdesk_umbral" if logo_path else None

        try:
            import pythoncom  # type: ignore[import-not-found,import-untyped]
            import win32com.client  # type: ignore[import-not-found,import-untyped]
        except ImportError as exc:
            raise OutlookGraphError("pywin32_not_installed", status_code=503) from exc

        pythoncom.CoInitialize()
        try:
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                if mode != "display":
                    self._purge_unsubmitted_outbox_items(outlook, notify_subject)

                mail = outlook.CreateItem(0)
                self._populate_and_resolve_recipients(mail, [recipient_email], None)
                mail.Subject = notify_subject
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
                if mode == "display":
                    self._apply_deferred_delivery(mail, scheduled_dt)
                    mail.Display(False)
                else:
                    mail.Send()
                    self._flush_outlook_outbox(outlook)
            except Exception as exc:
                raise OutlookGraphError(
                    "No se pudo procesar o enviar el aviso al usuario desde Outlook local.",
                    status_code=503,
                ) from exc
        finally:
            pythoncom.CoUninitialize()

    def _check_and_dispatch_due_batches(self) -> None:
        if not self._scheduler_lock.acquire(blocking=False):
            return
        try:
            now = datetime.now()
            changed = False
            for batch in self.sent_batches:
                if batch.get("status") != "scheduled":
                    continue
                if not batch.get("scheduler_managed"):
                    continue
                sched_raw = str(batch.get("scheduled_for") or "").strip()
                if not sched_raw:
                    continue
                try:
                    sched_dt = datetime.fromisoformat(sched_raw.replace("Z", ""))
                except ValueError:
                    continue
                if now >= sched_dt:
                    try:
                        self._execute_batch_record_send(batch)
                        batch["status"] = "sent"
                        batch["sent_at"] = now.isoformat(timespec="seconds")
                        changed = True
                    except Exception:
                        continue
            if changed:
                self._save_persisted_state()
        finally:
            self._scheduler_lock.release()

    def _execute_batch_record_send(self, batch: dict[str, Any]) -> None:
        batch_type = str(batch.get("batch_type") or "excel")
        if batch_type == "notice" and batch.get("html_notice"):
            recipients = batch.get("recipients") or []
            if recipients:
                self._dispatch_notice_via_outlook_com(
                    recipient_email=str(recipients[0]),
                    notify_subject=str(batch.get("subject") or "Actualización de solicitud - Helpdesk"),
                    html_notice=str(batch.get("html_notice")),
                    mode="send",
                    scheduled_dt=None,
                )
            return

        intro_text = str(
            batch.get("intro_text")
            or (
                "Estimados usuarios,\n"
                "Adjunto encontrarán el cuadro de planificación semanal de solicitudes registradas en Helpdesk."
            )
        )
        safe_filename = self._sanitize_excel_filename(
            str(batch.get("filename") or "Planificacion_Helpdesk.xlsx")
        )

        self._dispatch_excel_via_outlook_com(
            recipients=list(batch.get("recipients") or []),
            cc_recipients=list(batch.get("cc_recipients") or []),
            subject=str(batch.get("subject") or "Planificación Semanal de Solicitudes - Helpdesk"),
            intro_text=intro_text,
            rows=list(batch.get("rows") or []),
            safe_filename=safe_filename,
            mode="send",
            scheduled_dt=None,
        )

    def dispatch_batch_now(self, batch_id: str) -> dict[str, Any]:
        target: dict[str, Any] | None = None
        for batch in self.sent_batches:
            if batch.get("batch_id") == batch_id:
                target = batch
                break
        if target is None:
            raise OutlookGraphError("No se encontró el lote de envío solicitado.", status_code=404)

        self._execute_batch_record_send(target)
        target["status"] = "sent"
        target["sent_at"] = datetime.now().isoformat(timespec="seconds")
        self._save_persisted_state()
        return target

    def cancel_scheduled_batch(self, batch_id: str) -> dict[str, Any]:
        target: dict[str, Any] | None = None
        for batch in self.sent_batches:
            if batch.get("batch_id") == batch_id:
                target = batch
                break
        if target is None:
            raise OutlookGraphError("No se encontró el lote programado.", status_code=404)

        try:
            import pythoncom  # type: ignore[import-not-found,import-untyped]
            import win32com.client  # type: ignore[import-not-found,import-untyped]

            pythoncom.CoInitialize()
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                self._purge_unsubmitted_outbox_items(outlook, str(target.get("subject") or ""))
            finally:
                pythoncom.CoUninitialize()
        except Exception:
            pass

        self.sent_batches = [b for b in self.sent_batches if b.get("batch_id") != batch_id]
        self._save_persisted_state()
        return {"cancelled": True, "batch_id": batch_id}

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
        message_ids: list[str] | None = None,
        mark_stage: str | None = None,
    ) -> dict[str, Any]:
        clean_recipients = [r.strip() for r in recipients if r and "@" in r]
        if not clean_recipients:
            raise OutlookGraphError("Debes indicar al menos un destinatario válido.", status_code=400)
        if not rows:
            raise OutlookGraphError("No hay solicitudes en la tabla para enviar.", status_code=400)

        scheduled_dt = self._parse_scheduled_datetime(scheduled_at)
        safe_filename = self._sanitize_excel_filename(filename)
        clean_cc = [c.strip() for c in (cc_recipients or []) if c and "@" in c]

        if mode == "display":
            self._dispatch_excel_via_outlook_com(
                recipients=clean_recipients,
                cc_recipients=clean_cc,
                subject=subject,
                intro_text=intro_text,
                rows=rows,
                safe_filename=safe_filename,
                mode="display",
                scheduled_dt=scheduled_dt,
            )
            status_label = "draft_scheduled" if scheduled_dt else "draft_opened"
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
                    "No se pudo conectar con Outlook local para programar el envío. Verifica que Outlook esté abierto.",
                    status_code=503,
                ) from exc
            status_label = "scheduled"
        else:
            self._dispatch_excel_via_outlook_com(
                recipients=clean_recipients,
                cc_recipients=clean_cc,
                subject=subject,
                intro_text=intro_text,
                rows=rows,
                safe_filename=safe_filename,
                mode="send",
                scheduled_dt=None,
            )
            status_label = "sent"

        now_iso = datetime.now().isoformat(timespec="seconds")
        batch_id = f"plan-{uuid.uuid4().hex[:8]}"
        batch_record = {
            "batch_id": batch_id,
            "batch_type": f"stage_{mark_stage}" if mark_stage else "excel",
            "stage": mark_stage or "planificacion",
            "scheduler_managed": bool(scheduled_dt is not None and mode == "send"),
            "created_at": now_iso,
            "scheduled_for": scheduled_dt.isoformat(timespec="minutes") if scheduled_dt else None,
            "subject": subject,
            "intro_text": intro_text,
            "recipients": clean_recipients,
            "cc_recipients": clean_cc,
            "rows_count": len(rows),
            "filename": safe_filename,
            "status": status_label,
            "rows": rows,
        }
        self.sent_batches.append(batch_record)

        if mark_stage in {"planificacion", "caida", "desarrollo", "produccion"} and message_ids:
            self._apply_stage_transition_to_records(
                message_ids=message_ids,
                items=[],
                nueva_etapa=mark_stage,
                batch_id=batch_id,
                now_iso=now_iso,
            )
        else:
            self._save_persisted_state()
        return batch_record
