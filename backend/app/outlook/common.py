from __future__ import annotations

import re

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
