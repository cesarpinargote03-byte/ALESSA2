# Plan técnico

## 1. Arquitectura Modular, Patrones y Frameworks

- **Estilo Arquitectónico:** **Monolito Modular Desacoplado (API-First Headless Backend + SPA Frontend)** diseñado para venderse como **suite completa o por módulos independientes (`M0` a `M4`)** y escalar desde una estación de trabajo local hasta un servidor corporativo.
- **Patrones de Diseño Implementados:**
  - *Application Factory Pattern* (`create_app()` en `backend/app/main.py`).
  - *Service Layer & Dependency Injection Pattern* (`Depends(get_auth_service)`, `Depends(get_outlook_service)`, `Depends(get_zimbra_service)`, `Depends(require_graph_access_token)`).
  - *Dual-Adapter / Strategy Pattern* (`OUTLOOK_MODE=local` vía COM/MAPI `pywin32` vs. `OUTLOOK_MODE=graph` vía Microsoft Graph OAuth 2.0 `msal` + `httpx`).
  - *Background Daemon Scheduler Pattern* (`umbral-outlook-scheduler` con `threading.Lock` para despacho automático cada 12 segundos).
  - *Encrypted Repository Pattern* (`EncryptedTokenCache` con `Fernet` + `FileLock`).
- **Frontend (`outlook-zimbra-frontend`):**
  - **Frameworks y Librerías (`package.json`):** Angular `20.3.34` (Standalone Components), Ionic Framework `^8.8.19`, Capacitor `^7.0.0`, RxJS `~7.8.0`, TypeScript `~5.9.3` y Vitest `^3.2.4`.
  - **Rutas y Vistas Modulares (`src/app/app.routes.ts` y `HomePage`):** Ruta principal `/home` (con redirección automática desde `/`) y 5 vistas desacopladas (`inbox`, `planning`, `batches`, `overview`, `settings`) con el sistema de diseño **Umbral Pro — Swiss Sapphire** (3 capas + Modo Noche).
- **Backend (`backend`):**
  - **Frameworks y Librerías (`pyproject.toml`):** Python `>=3.11`, FastAPI `>=0.115,<1`, Uvicorn `>=0.34,<1`, Pydantic Settings `>=2.7,<3`, Cryptography `>=44,<47` (`Fernet`), Filelock `>=3.17,<4`, ItsDangerous `>=2.2,<3`, HTTPX `>=0.28,<1`, MSAL `>=1.31,<2`, Email-Validator `>=2.2,<3`, PyWin32 `>=308` (Windows COM/MAPI) y **Psycopg Binary `>=3.2,<4`** (conector PostgreSQL para escalamiento multiusuario).
- **Motor de Base de Datos y Persistencia (Dual-Tier Storage):**
  1. **Almacenamiento Local-First (Edición Workstation sin servidor DB externo):**
     - **Base de datos documental JSON (`backend/data/planning_state.json`):** Persiste `planned_by_message` (asignaciones semanales, postergaciones, `etapa`, `es_semana_caida`, `historial_etapas`, `ultimo_lote_notificacion`) y `sent_batches` (cola del scheduler e historial de lotes enviados).
     - **Bóveda criptográfica de tokens (`backend/data/msal_cache.bin`):** Cifrada con **Fernet (AES-128-CBC + HMAC-SHA256)** y bloqueada contra condiciones de carrera mediante `filelock.FileLock`.
     - **Almacén nativo de correo y calendario:** Base de datos MAPI local de Outlook (`.ost`/`.pst`) o buzón Exchange Online.
     - **Caché de estado en navegador:** `localStorage` aislado por cuenta autenticada (`umbral_planned_messages_v1:<email>`).
  2. **Almacenamiento Relacional Escalable (Edición Enterprise Multi-Operador):**
     - Preparado con **`psycopg[binary]>=3.2` (PostgreSQL)** en `backend/pyproject.toml` para migrar `_load_persisted_state()` / `_save_persisted_state()` a tablas relacionales sin alterar los contratos de la API ni el frontend.
- **Catálogo de Módulos Comercializables y División Física de Archivos (`Plug & Play` via `ENABLED_MODULES=M0,M1,M2,M3,M4`):**
  - **`M0` — Core Auth, Modelos & Security Kernel:**
    - Backend: `backend/app/config.py`, `backend/app/main.py`, `backend/app/auth/*`, `backend/app/outlook/common.py`, `backend/app/outlook/service.py` (`/`, `/health`, `/api/v1/auth/*`).
    - Frontend: `outlook-zimbra-frontend/src/app/core/models/umbral.models.ts`.
  - **`M1` — Bandeja Inteligente & Triaje Semántico:**
    - Backend: `backend/app/outlook/m1_inbox_sync.py` (`OutlookInboxSyncMixin` — `/api/v1/outlook/sync`, `/api/v1/outlook/filtros`, `/api/v1/correos`).
    - Frontend: `outlook-zimbra-frontend/src/app/modules/m1-inbox/inbox-triage.util.ts`.
  - **`M2` — Planificación Semanal & Ciclo de Vida (`Planificación → Semana Caída → Desarrollo → Producción`):**
    - Backend: `backend/app/outlook/m2_planning_lifecycle.py` (`OutlookPlanningLifecycleMixin` — `/api/v1/planificacion`, `/asignar`, `/postergar`, `/cambiar-etapa`, `/eliminar`).
    - Frontend: `outlook-zimbra-frontend/src/app/modules/m2-planning/planning-lifecycle.util.ts`.
  - **`M3` — Motor Excel OpenXML Marca Blanca & Scheduler Outlook:**
    - Backend: `backend/app/outlook/m3_excel_scheduler.py` (`OutlookExcelSchedulerMixin` — `/api/v1/planificacion/excel`, `/enviar-excel`, `/envios`, `/envios/{batch_id}/enviar-ahora`, `/envios/{batch_id}/cancelar`).
    - Frontend: `outlook-zimbra-frontend/src/app/modules/m3-excel-batches/excel-schedule.util.ts`.
  - **`M4` — Conector Masivo SMTP / Zimbra:**
    - Backend: `backend/app/zimbra/*` (`/api/v1/zimbra/reenvio-masivo` y `/api/v1/zimbra/reenvio-masivo/{batch_id}`).

## Modelo de datos de Solicitud y Planificación

| Campo | Tipo | Descripción |
|---|---|---|
| `id` | VARCHAR | `EntryID` de MAPI o identificador de Microsoft Graph |
| `subject` | VARCHAR | Asunto del mensaje |
| `conversation_topic` | VARCHAR | Tema limpio del hilo de conversación (sin prefijos `RE:`/`RV:`/`FW:`) |
| `thread_count` | INTEGER | Cantidad de correos consolidados dentro del mismo hilo |
| `thread_messages` | LIST | Historial de correos del hilo ordenados del más reciente al más antiguo |
| `remitente_email` | VARCHAR | Dirección SMTP del remitente o solicitante asignado (`PR_SENDER_SMTP_ADDRESS`) |
| `remitente_nombre` | VARCHAR | Nombre del usuario solicitante |
| `categoria` / `categorias` | VARCHAR / LIST | Categorías de Outlook consolidadas en el hilo |
| `ano_fiscal` | INTEGER, nullable | Año de recepción del correo |
| `carpeta_origen` | VARCHAR | Ruta completa de la carpeta/subcarpeta en Outlook |
| `semana_iso` | VARCHAR, nullable | Semana ISO asignada (ej. `2026-W46`) o `POSTERGADO` |
| `semana_numero` | INTEGER, nullable | Número de semana del año (`1..53`) |
| `semana_planificada_inicio` | VARCHAR, nullable | Lunes de la semana planificada o `POSTERGADO` |
| `semana_planificada_fin` | DATE, nullable | Viernes de la semana planificada |
| `postergado_por_proyecto` | VARCHAR | Motivo o proyecto asociado para la columna B del Excel Helpdesk (`No` o detalle del motivo) |
| `outlook_event_id` | VARCHAR, nullable | Identificador de la cita creada en el calendario de Outlook o `postponed` |
| `estado_planificacion` | VARCHAR | `Planificado`, `Postergado`, `Semana Caída`, `En Desarrollo` o `En Producción` |
| `etapa` | VARCHAR | Etapa del ciclo de vida: `planificacion`, `caida`, `desarrollo` o `produccion` |
| `es_semana_caida` | BOOLEAN | Indica si la solicitud pertenece a una semana anterior vencida sin pase a Desarrollo o fue marcada como caída |
| `historial_etapas` | OBJECT | Timestamps ISO de transición por etapa (`planificacion_at`, `caida_at`, `desarrollo_at`, `produccion_at`) |
| `ultimo_lote_notificacion` | VARCHAR, nullable | Identificador del último lote de correo enviado o programado para la solicitud (`plan-*`) |
| `ultima_notificacion_at` | VARCHAR, nullable | Fecha y hora ISO del último envío o programación de notificación por correo |

## Contratos de API vigentes

- `POST /api/v1/auth/login-local`: autentica contra la instancia local de Outlook Desktop en Windows cuando `OUTLOOK_MODE=local` y verifica la cuenta activa.
- `GET /api/v1/auth/status` y `GET /api/v1/auth/me`: estado de autenticación y correo de la sesión.
- `POST /api/v1/auth/logout`: cierra la sesión del servidor e invalida la cookie.
- `POST /api/v1/outlook/sync`: sincroniza todos los correos de todas las carpetas y subcarpetas sin tope fijo.
- `GET /api/v1/outlook/filtros`: devuelve el resumen de carpetas, categorías y años fiscales.
- `GET /api/v1/correos`: devuelve los correos sincronizados con filtros combinables y estado de planificación/etapa persistido.
- `GET /api/v1/planificacion`: devuelve las solicitudes planificadas, postergadas y en seguimiento por etapa (`planificacion`, `caida`, `desarrollo`, `produccion`).
- `POST /api/v1/planificacion/asignar`: valida el límite máximo de **4 solicitudes activas por semana** (con deduplicación por hilo y excluyendo solicitudes que ya pasaron a Desarrollo o Producción), crea la cita en el calendario de Outlook y guarda la planificación en `backend/data/planning_state.json`.
- `POST /api/v1/planificacion/postergar`: marca la solicitud como **Postergado**, libera su cupo semanal, actualiza el solicitante y opcionalmente envía, abre borrador o programa la entrega de un correo individual de notificación con resumen ejecutivo y logo Helpdesk.
- `POST /api/v1/planificacion/cambiar-etapa`: cambia una o varias solicitudes entre las etapas `planificacion`, `caida`, `desarrollo` y `produccion` (con soporte de reprogramación a la semana actual y sin obligar a enviar correo), o envía/programa opcionalmente el correo de notificación de etapa registrando `historial_etapas` y `ultimo_lote_notificacion`.
- `POST /api/v1/planificacion/eliminar`: retira una solicitud de la semana planificada o de la postergación y limpia su estado en el servidor.
- `POST /api/v1/planificacion/excel`: sanitiza el nombre de archivo (`_sanitize_excel_filename`) y genera el archivo `.xlsx` con el logo proporcional de Helpdesk en `A1:B3` (`<xdr:oneCellAnchor>`) y la tabla `SEMANA | POSTERGADO POR PROYECTO | USUARIO | CORREO | ASUNTO`.
- `POST /api/v1/planificacion/enviar-excel`: genera el `.xlsx`, lo adjunta junto con la tabla HTML y el logo en línea (`cid:logo_helpdesk_umbral`), permite abrir el borrador (`mode="display"`), enviar al instante (`mode="send"`) o programar el día y hora de entrega (`scheduled_at` gestionado por el planificador en segundo plano `umbral-outlook-scheduler`), y opcionalmente actualiza la etapa (`mark_stage`) de las solicitudes incluidas (`message_ids`).
- `GET /api/v1/planificacion/envios`: devuelve el historial persistido de lotes y notificaciones enviadas o programadas desde Outlook.
- `POST /api/v1/planificacion/envios/{batch_id}/enviar-ahora`: despacha inmediatamente por Outlook COM un lote programado o previo, resolviendo destinatarios (`ResolveAll()`), limpiando borradores no enviados en Bandeja de salida y ejecutando `SendAndReceive(False)`.
- `POST /api/v1/planificacion/envios/{batch_id}/cancelar`: cancela un lote programado, elimina cualquier borrador pendiente en la Bandeja de salida de Outlook y lo retira de la cola activa.
- `POST /api/v1/zimbra/reenvio-masivo` y `GET /api/v1/zimbra/reenvio-masivo/{batch_id}`: módulo independiente (`M4`) para envío por lotes vía SMTP/TLS hacia Zimbra o relays corporativos con validación de destinatarios, reintentos acotados y consulta de estado por lote.
