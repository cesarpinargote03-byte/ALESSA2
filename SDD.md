# Especificación de Diseño del Sistema (SDD)

**Proyecto:** Plataforma centralizada de gestión, planificación y automatización de correos en Outlook (Umbral Pro)  
**Rol:** Administrador único

Este documento es el índice maestro de la especificación técnica y de seguridad. Los documentos enlazados separan la visión y las reglas del proyecto, las funcionalidades, el diseño técnico, las condiciones obligatorias de ciberseguridad y el trabajo realizado.

## Documentos de la especificación

- [README: visión, tecnología y principios](README.md)
- [Features: alcance, criterios de aceptación y seguridad por módulo](features/)
  - [Feature 1: Bandeja de Outlook y Triaje Visual Semántico](features/01-bandeja-outlook.md)
  - [Feature 2: Planificación Semanal y Formato Excel Helpdesk](features/02-planificacion-semanal.md)
  - [Feature 3: Generación y Envío de Planificación Excel mediante Outlook](features/03-reenvio-zimbra.md)
  - [Feature 4: Dashboard Operativo y Métricas](features/04-dashboard-metricas.md)
  - [Feature 5: Ciberseguridad y Endurecimiento de la Plataforma (`SEC-01` a `SEC-12`)](features/05-ciberseguridad-y-endurecimiento.md)
  - [Feature 6: Arquitectura Modular Comercializable, Base de Datos y Escalabilidad (`M0` a `M4`)](features/06-arquitectura-modular-y-escalabilidad.md)
- [Plan: arquitectura, base de datos, patrones y contratos de API](PLAN.md)
- [Tasks: hitos, tareas y dependencias](TASKS.md)
- [Backend: guía de desarrollo local](backend/README.md)
- [Frontend: guía de desarrollo local](outlook-zimbra-frontend/README.md)

## Módulos y Capacidades Implementadas

1. **Sincronización MAPI y Consolidación Multianual de Hilos de Conversación ([Feature 1](features/01-bandeja-outlook.md)):**
   - Lectura recursiva de cuentas, carpetas y subcarpetas de Outlook Desktop (`Folder.GetTable().GetArray()`).
   - Agrupación automática de cadenas de respuestas y reenvíos (`RE:`, `RV:`, `FW:`) por tema de conversación normalizado (`conversation_topic`) sin fragmentar hilos que cruzan de año fiscal, priorizando siempre el último correo entrante de **Bandeja de entrada**, consolidando las categorías heredadas en una sola fila con contador `💬 N en hilo` y normalizando prefijos `RE:`/`RV:` en el buscador.
   - Triaje visual semántico inmediato para incidentes críticos (`.email-row-failure`) y recuperaciones de servicio (`.email-row-success`).
2. **Planificación Semanal (Máx. 4 por Semana), Ciclo de Vida por Etapas (`Planificación`, `Semana Caída`, `En Desarrollo`, `En Producción`) y Estado Postergado ([Feature 2](features/02-planificacion-semanal.md)):**
   - Asignación por semana ISO (`YYYY-Www`) con control de cupo máximo de **4 solicitudes activas por semana**, deduplicación automática por hilo y retiro de planificación o postergación (`POST /api/v1/planificacion/eliminar`).
   - **Ciclo de vida de 4 etapas con divulgación progresiva (`POST /api/v1/planificacion/cambiar-etapa`):**
     - **📅 1. En Planificación:** Solicitudes asignadas a la semana en curso o semanas futuras y solicitudes postergadas.
     - **⚠️ Semana Caída:** Detección automática de solicitudes de semanas anteriores que vencieron sin pasar a Desarrollo (o solicitudes devueltas desde Desarrollo), con banner de alerta y acciones de reprogramación a la semana actual o pase directo a Desarrollo.
     - **🛠️ 2. En Desarrollo:** Solicitudes que ya ingresaron a Desarrollo (excluidas del cupo y del Excel de planificación nueva).
     - **🚀 3. En Producción:** Historial de solicitudes desplegadas en Producción con trazabilidad de fechas y lotes de notificación.
   - **Cambio de estado sin envío obligatorio y selección elegible por semana/solicitud:** Las transiciones de etapa (`Pasar a Desarrollo`, `Pasar a Producción`, `Semana Caída`) actualizan el estado de inmediato sin obligar a enviar correo; en cada etapa el administrador puede filtrar por semana y marcar con casillas de verificación (*checkboxes*) qué solicitudes son elegibles para enviar el correo/Excel correspondiente.
   - **Panel de acciones alineado en `DETALLE DE SOLICITUD — OUTLOOK`:** Las filas de la tabla conservan únicamente dos iconos compactos (`📅` y `···`), concentrando todas las acciones de etapa, correo y retiro (`🗑 Quitar de semana o postergación`) alineadas al final del panel de detalle.
   - Persistencia dual en servidor (`backend/data/planning_state.json`) y en cliente aislada por cuenta (`localStorage` bajo `umbral_planned_messages_v1:<email>`).
3. **Generación de Excel Helpdesk y Despacho Automático en Segundo Plano en Outlook ([Feature 3](features/03-reenvio-zimbra.md)):**
   - Generación de archivo `.xlsx` OpenXML nativo con logo Helpdesk proporcional en `A1:B3` y envío de correos HTML con logo embebido (`cid:logo_helpdesk_umbral`) con dimensiones explícitas compatibles con Outlook Desktop y Outlook Web.
   - **Planificador automático en segundo plano (`umbral-outlook-scheduler`) y entrega MAPI:** Hilo interno del backend que monitorea cada 12 segundos los lotes programados, los despacha automáticamente al cumplirse `scheduled_for`, resuelve destinatarios MAPI (`Recipients.ResolveAll()`), limpia borradores no enviados en la Bandeja de salida (`Submitted == False`) y fuerza la sincronización MAPI (`namespace.SendAndReceive(False)`).
   - **Control manual de cola en `Envíos Outlook`:** Botones **"🚀 Enviar ahora"** (`POST /api/v1/planificacion/envios/{batch_id}/enviar-ahora`), **"↻ Reenviar"** y **"×"** (`POST /api/v1/planificacion/envios/{batch_id}/cancelar`).
4. **Identidad Visual Vectorial y Arquitectura CSS Desacoplada ([Feature 4](features/04-dashboard-metricas.md)):**
   - Ícono oficial en formato vectorial (`favicon.svg`) y sistema de diseño **Swiss Sapphire** en 3 capas con Modo Noche Operativo (`body.dark`).
   - Clases HTML y variables CSS independientes por cada componente para garantizar escalabilidad visual.
5. **Arquitectura Modular Comercializable (*Plug & Play*), Estructura Física por Módulos (`M0` a `M4`), Base de Datos Dual y Escalabilidad ([Feature 6](features/06-arquitectura-modular-y-escalabilidad.md)):**
   - División física del código en **5 módulos desacoplados** controlables con `ENABLED_MODULES=M0,M1,M2,M3,M4`:
     - **`M0` (Core Auth, Modelos & Security Kernel):** `backend/app/config.py`, `backend/app/main.py`, `backend/app/auth/*`, `backend/app/outlook/common.py`, `backend/app/outlook/service.py` y `outlook-zimbra-frontend/src/app/core/models/umbral.models.ts`.
     - **`M1` (Bandeja Inteligente & Triaje Semántico):** `backend/app/outlook/m1_inbox_sync.py` (`OutlookInboxSyncMixin`) y `outlook-zimbra-frontend/src/app/modules/m1-inbox/inbox-triage.util.ts`.
     - **`M2` (Planificación Semanal & Ciclo de Vida de 4 Etapas):** `backend/app/outlook/m2_planning_lifecycle.py` (`OutlookPlanningLifecycleMixin`) y `outlook-zimbra-frontend/src/app/modules/m2-planning/planning-lifecycle.util.ts`.
     - **`M3` (Motor Excel OpenXML Marca Blanca & Scheduler Outlook):** `backend/app/outlook/m3_excel_scheduler.py` (`OutlookExcelSchedulerMixin`) y `outlook-zimbra-frontend/src/app/modules/m3-excel-batches/excel-schedule.util.ts`.
     - **`M4` (Conector Masivo SMTP/Zimbra):** `backend/app/zimbra/*`.
   - **Persistencia Dual-Tier:** Opera sin costo de infraestructura adicional sobre **JSON Document Store transaccional** (`backend/data/planning_state.json`), **bóveda cifrada Fernet + FileLock** (`backend/data/msal_cache.bin`), **MAPI local `.ost`/`.pst`** y **`localStorage` aislado por cuenta**, e incluye el driver **`psycopg[binary]>=3.2` (PostgreSQL)** en `backend/pyproject.toml` para escalamiento multiusuario empresarial.

## Condiciones Obligatorias de Ciberseguridad (`SEC-01` a `SEC-12`)

Toda modificación o evolución del sistema debe cumplir estrictamente las siguientes condiciones de seguridad implementadas:

1. **`SEC-01` — Prevención de Open Redirect en Autenticación (`backend/app/auth/routes.py`):**
   - El redireccionamiento posterior al inicio de sesión analiza `Referer` con `urllib.parse.urlsplit` y permite únicamente esquemas `http`/`https`, `hostname` exacto en `{"localhost", "127.0.0.1"}` y `port` en `{8100, 4200}`.
2. **`SEC-02` — Neutralización de Inyección de Fórmulas en Excel `.xlsx` (`backend/app/outlook/service.py`):**
   - Si un valor de celda comienza con `=`, `+`, `-`, `@`, `\t` o `\r`, se le antepone automáticamente un apóstrofe (`'`) además del escapado XML/HTML.
3. **`SEC-03` — Ciclo de Vida Seguro de Archivos Temporales y Errores COM (`backend/app/outlook/service.py`):**
   - Los directorios temporales en `%TEMP%` (`umbral_excel_*`) se eliminan mediante `shutil.rmtree(temp_dir, ignore_errors=True)` tras completar el envío o ante excepción, sin exponer trazas COM crudas.
4. **`SEC-04` — Cabeceras HTTP Defensivas (`backend/app/main.py`):**
   - Todas las respuestas incluyen `X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY` y `Referrer-Policy: strict-origin-when-cross-origin`, y `/api/*` incluye `Cache-Control: no-store`.
5. **`SEC-05` — Endurecimiento de Lotes y Contexto TLS (`backend/app/zimbra/`):**
   - Límites `max_length=100` en `message_ids`/`recipients`, `max_length=50000` en `body` y validación TLS con `ssl.create_default_context()`.
6. **`SEC-06` — Cotas Superiores de Paginación y Sincronización (`backend/app/outlook/routes.py`):**
   - Parámetros `limit` y `page_size` acotados con `ge=1, le=1000000`.
7. **`SEC-07` — Protección de Repositorio (`.gitignore`):**
   - Exclusión de `.env`, `*.bin`, `*.key`, `*.pem`, `*.docx`, `*.xlsx`, `data/`, `.venv/`, `node_modules/` y `.agents/`.
8. **`SEC-08` — Cumplimiento Estricto de `OUTLOOK_MODE` y Validación Fail-Closed de Cuenta MAPI (`backend/app/auth/routes.py`, `backend/app/auth/service.py`):**
   - `POST /api/v1/auth/login-local` rechaza peticiones con `HTTP 403` (`local_mode_disabled`) cuando `OUTLOOK_MODE != "local"`, `acquire_graph_access_token` solo acepta sesiones `local:` en modo local y `authenticate_local_outlook` falla de forma cerrada sin mutar la configuración global.
9. **`SEC-09` — Sanitización Centralizada de Nombres de Archivo en Cabeceras y Rutas Temporales (`backend/app/outlook/routes.py`, `backend/app/outlook/service.py`):**
   - `_sanitize_excel_filename` aplica `os.path.basename` y `re.sub(r"[^A-Za-z0-9_.-]", "_", ...)` tanto al construir la cabecera `Content-Disposition` en `/api/v1/planificacion/excel` como al escribir adjuntos temporales en lotes directos o persistidos.
10. **`SEC-10` — Restricción de Orígenes CORS de Desarrollo (`backend/app/main.py`):**
    - Los orígenes locales `http://localhost:8100`, `http://127.0.0.1:8100`, `http://localhost:4200` y `http://127.0.0.1:4200` solo se habilitan cuando `APP_ENV == "development"`; en `production` solo se autoriza `FRONTEND_ORIGIN`.
11. **`SEC-11` — Cota de Memoria y Timeouts Acotados en Zimbra SMTP (`backend/app/zimbra/service.py`):**
    - El diccionario en memoria `self.batches` impone un límite de `_MAX_STORED_BATCHES = 500` con desalojo FIFO y acota el timeout por conexión (`10s`) y los reintentos por destinatario.
12. **`SEC-12` — Aislamiento de `localStorage` por Cuenta y Purga ante Sesión Inválida (`home.page.ts`):**
    - Los metadatos de planificación en navegador se almacenan bajo clave aislada por usuario (`umbral_planned_messages_v1:<email>`) y se purgan automáticamente al cerrar sesión o cuando `/api/v1/auth/status` devuelve `authenticated: false`.

## Orden sugerido de lectura

1. Leer el [README](README.md) para entender el propósito, la pila y los principios de seguridad.
2. Revisar las [features](features/) para conocer el comportamiento esperado y las condiciones de seguridad de cada módulo.
3. Consultar el [plan técnico](PLAN.md) antes de definir contratos o persistencia.
4. Revisar los hitos completados en [TASKS.md](TASKS.md).
