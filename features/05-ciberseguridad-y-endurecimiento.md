# Feature 5: Ciberseguridad y Endurecimiento de la Plataforma (`SEC-01` a `SEC-12`)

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
| **`SEC-04`** | Media | **Cabeceras HTTP de Seguridad:** Middleware ASGI `SecurityHeadersMiddleware` (`X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Referrer-Policy: strict-origin-when-cross-origin`, `Cache-Control: no-store`). | `backend/app/main.py` |
| **`SEC-05`** | Media | **Contexto TLS y límites de lotes:** Uso de `ssl.create_default_context()` en `starttls()`, tope `max_length=100` en listas de destinatarios/mensajes y ocultamiento de excepciones de socket. | `backend/app/zimbra/service.py`, `backend/app/zimbra/routes.py` |
| **`SEC-06`** | Baja | **Cotas superiores en consultas (`le=1000000`):** Límite superior en `limit` (`/outlook/sync`) y `page_size` (`/correos`) para evitar agotamiento de memoria. | `backend/app/outlook/routes.py` |
| **`SEC-07`** | Baja | **Protección en Git:** Bloqueo de `.env`, `*.bin`, `*.key`, `*.docx`, `*.xlsx`, `data/` y `.agents/` en `.gitignore`. | `.gitignore` |
| **`SEC-08`** | Alta | **Cumplimiento estricto de `OUTLOOK_MODE` y validación MAPI fail-closed:** `POST /api/v1/auth/login-local` rechaza peticiones con `HTTP 403` (`local_mode_disabled`) si `OUTLOOK_MODE != "local"`, `acquire_graph_access_token` rechaza tokens `local:` en modo Graph y `authenticate_local_outlook` elimina fallbacks abiertos. | `backend/app/auth/routes.py`, `backend/app/auth/service.py` |
| **`SEC-09`** | Media | **Sanitización de `filename` en `Content-Disposition` y lotes persistidos:** `_sanitize_excel_filename` aplica `os.path.basename` y filtro regex (`[^A-Za-z0-9_.-]`) tanto en `/api/v1/planificacion/excel` como al despachar lotes desde `planning_state.json`. | `backend/app/outlook/routes.py`, `backend/app/outlook/service.py` |
| **`SEC-10`** | Media | **Orígenes CORS de desarrollo restringidos por entorno:** Los orígenes `http://localhost:8100`, `http://127.0.0.1:8100`, `http://localhost:4200` y `http://127.0.0.1:4200` solo se habilitan cuando `APP_ENV == "development"`. | `backend/app/main.py` |
| **`SEC-11`** | Baja | **Cota de memoria y reintentos acotados en Zimbra SMTP:** `ZimbraSMTPService.batches` limita el historial en memoria a `_MAX_STORED_BATCHES = 500` con desalojo FIFO y acota timeouts (`10s`) y pausas de reintento. | `backend/app/zimbra/service.py` |
| **`SEC-12`** | Baja | **Aislamiento de `localStorage` por cuenta y purga automática:** Almacenamiento en cliente bajo clave aislada por correo (`umbral_planned_messages_v1:<email>`) y limpieza automática cuando `/api/v1/auth/status` devuelve `authenticated: false` o al cerrar sesión. | `outlook-zimbra-frontend/src/app/home/home.page.ts` |
