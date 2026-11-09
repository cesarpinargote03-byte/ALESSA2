# Feature 5: Ciberseguridad y Endurecimiento de la Plataforma (`SEC-01` a `SEC-07`)

## Objetivo

Proteger la confidencialidad, integridad y disponibilidad de los correos, planificaciones semanales, archivos Excel (`.xlsx`) y sesiones de usuario mediante controles de seguridad activos en el frontend, el backend, la integración con Outlook y el repositorio Git.

## Historia de usuario

Como administrador único, quiero que la plataforma valide estrictamente todas las entradas, redirecciones, cabeceras HTTP, archivos Excel generados y sesiones locales, sin exponer jamás credenciales ni datos sensibles en archivos temporales o en el repositorio.

## Controles y condiciones de seguridad implementadas

| Código | Severidad | Control Implementado | Ubicación |
|---|---|---|---|
| **`SEC-01`** | Alta | **Prevención de Open Redirect:** Validación de `Referer` con `urllib.parse.urlsplit` verificando esquema (`http`/`https`), `hostname` (`localhost`/`127.0.0.1`) y `port` (`8100`/`4200`). | `backend/app/auth/routes.py` |
| **`SEC-02`** | Alta | **Neutralización de Fórmulas en Excel (`.xlsx`):** Prefijo automático `'` en cualquier celda que comience con `=`, `+`, `-`, `@`, `\t` o `\r`, además de escapado XML/HTML. | `backend/app/outlook/service.py` |
| **`SEC-03`** | Media | **Limpieza de `%TEMP%` y sanitización de errores COM:** Eliminación inmediata del directorio temporal (`shutil.rmtree`) tras enviar el correo en Outlook o ante error, y mensajes de error seguros sin trazas del sistema. | `backend/app/outlook/service.py` |
| **`SEC-04`** | Media | **Cabeceras HTTP de Seguridad y CORS estricto:** Middleware ASGI `SecurityHeadersMiddleware` (`X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Referrer-Policy: strict-origin-when-cross-origin`, `Cache-Control: no-store`) y orígenes CORS explícitos sin regex abierta. | `backend/app/main.py` |
| **`SEC-05`** | Media | **Contexto TLS y límites de lotes:** Uso de `ssl.create_default_context()` en `starttls()`, tope `max_length=100` en listas de destinatarios/mensajes y ocultamiento de excepciones de socket. | `backend/app/zimbra/service.py`, `backend/app/zimbra/routes.py` |
| **`SEC-06`** | Baja | **Cotas superiores en consultas (`le=1000000`):** Límite superior en `limit` (`/outlook/sync`) y `page_size` (`/correos`) para evitar agotamiento de memoria. | `backend/app/outlook/routes.py` |
| **`SEC-07`** | Baja | **Higiene de sesión y protección en Git:** Limpieza de `localStorage` al cerrar sesión (`logout()`) y bloqueo de `.env`, `*.bin`, `*.key`, `*.docx` y `*.xlsx` en `.gitignore`. | `home.page.ts`, `.gitignore` |
