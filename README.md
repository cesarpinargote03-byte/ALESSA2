# Plataforma de Gestión y Planificación Outlook (Umbral Pro)

Plataforma centralizada para sincronizar todas las bandejas y subcarpetas de **Microsoft Outlook**, clasificar alertas con triaje visual semántico, planificar solicitudes por semana (con cupo máximo de 4 solicitudes semanales), generar y previsualizar el formato oficial en **Excel (`.xlsx`) de Helpdesk** y enviarlo directamente desde **Outlook** con aprobación previa del administrador.

## Funcionalidades principales implementadas

- **Sincronización completa de Outlook (`OUTLOOK_MODE=local` y `graph`) y Consolidación de Hilos:**
  - **Modo Local MAPI (`pywin32` / `win32com.client`):** Conecta directamente con la aplicación de escritorio de Outlook en Windows sin necesidad de registrar una app en Microsoft Entra ID. Recorre todas las cuentas, carpetas y subcarpetas mediante `Folder.GetTable().GetArray()` a alta velocidad, extrayendo remitente SMTP (`PR_SENDER_SMTP_ADDRESS`), múltiples categorías, carpeta de origen y año fiscal sin límite fijo en el contador.
  - **Consolidación Multianual de Hilos (`💬 N en hilo`):** Unifica automáticamente las cadenas de correos (`RE:`, `RV:`, `FW:`) bajo un mismo requerimiento sin fragmentarlas aunque crucen de año fiscal, priorizando siempre el último mensaje entrante de **Bandeja de entrada**, fusionando sus categorías, limpiando prefijos `RE:`/`RV:` al buscar y manteniendo accesible todo el historial de mensajes.
  - **Modo Microsoft Graph (`MSAL`):** Soporte OAuth 2.0 con caché de tokens cifrada mediante `Fernet`.
- **Sistema de Diseño "Umbral Pro — Swiss Sapphire" e Identidad Vectorial:**
  - Arquitectura de superficies en 3 capas (`#EAF0F7` Sidebar, `#F4F7FB` Lienzo y `#FFFFFF` Tarjetas/Tabla), **Modo Noche Operativo (`body.dark`)** e ícono vectorial (`favicon.svg`).
  - **Triaje Visual Semántico en 0.5s:** Identificación automática de correos de caída/error (`.email-row-failure` con borde rojo coral e icono `!`) y servicios restablecidos (`.email-row-success` con borde esmeralda e icono `✓`).
  - **Filas limpias y Acciones en Detalle:** Las filas de tabla mantienen únicamente dos iconos compactos (`📅` y `···`), mientras que el panel **DETALLE DE SOLICITUD — OUTLOOK** concentra al final todas las acciones de cambio de etapa, envío de correo y retiro (`🗑 Quitar de semana o postergación`).
- **Planificación Semanal (Máx. 4 por semana), Ciclo de Vida por Etapas y Despacho Automático en Outlook:**
  - Asignación por semana ISO (`YYYY-Www`, bloque laboral de lunes a viernes) con validación de cupo máximo de **4 solicitudes activas por semana**, deduplicación por hilo y creación de evento en el Calendario de Outlook local (`pywintypes.Time`).
  - **Ciclo de Vida de 4 Etapas (`📅 1. En Planificación` → `⚠️ Semana Caída` → `🛠️ 2. En Desarrollo` → `🚀 3. En Producción`):**
    - Permite cambiar solicitudes de estado de inmediato **sin obligar a enviar correo**, aislar automáticamente en **`⚠️ Semana Caída`** las solicitudes de semanas anteriores que vencieron sin pasar a Desarrollo, y filtrar por semana o elegir mediante casillas (*checkboxes*) qué solicitudes incluir al enviar el correo de notificación de cada etapa.
  - **Estado ⏸ Postergado, Notificación al Solicitante y Retiro de Planificación:** Permite postergar solicitudes liberando el cupo semanal o retirar cualquier correo de una semana o postergación con un clic (`🗑 Quitar de semana o postergación`).
  - **Vista Previa Interactiva, Formato Excel Helpdesk y Planificador Automático (`umbral-outlook-scheduler`):** Simulación en pantalla idéntica a la hoja de Excel con el logo proporcional de **Helpdesk (`A1:B3`)**, permitiendo descargar el `.xlsx`, abrir borrador, enviar al instante o **programar el día y hora exacta de salida** (con despacho automático en segundo plano, resolución MAPI `ResolveAll()`, `SendAndReceive(False)` y botones **"🚀 Enviar ahora"** / **"×"** en **Envíos Outlook**).

## Documentación del proyecto

- [SDD: índice de especificación](SDD.md)
- [Features y criterios de aceptación](features/)
- [Plan técnico y contratos de API](PLAN.md)
- [Tareas e hitos](TASKS.md)
- [Backend: configuración y ejecución local](backend/README.md)
- [Frontend: configuración y ejecución local](outlook-zimbra-frontend/README.md)

## Pila tecnológica, Base de Datos y Arquitectura Modular Comercializable

- **Tipo de Arquitectura:** Monolito Modular Desacoplado (API-First Backend + SPA Frontend) con patrones *Application Factory*, *Service Layer + Dependency Injection*, *Dual-Adapter Strategy (`local` MAPI vs `graph`)* y *Background Daemon Scheduler*.
- **Backend:** Python 3.11+, FastAPI (`>=0.115`), Uvicorn (`>=0.34`), `pywin32` (`>=308`, MAPI/COM local), MSAL (`>=1.31`), HTTPX (`>=0.28`), Pydantic Settings (`>=2.7`), Cryptography (`Fernet`), Filelock, ItsDangerous y `psycopg[binary]` (`>=3.2`).
- **Frontend:** Ionic Framework `^8.8.19` con Angular `20.3.34` (Standalone Components), Capacitor `^7.0.0`, RxJS `~7.8.0` y TypeScript `~5.9.3`.
- **Base de Datos y Persistencia (Dual-Tier Storage):**
  - **Edición Workstation (Zero-DB Local-First):** Base de datos documental JSON (`backend/data/planning_state.json`) para estado de planificación, etapas y cola de envíos; bóveda binaria cifrada con `Fernet` + `FileLock` (`backend/data/msal_cache.bin`) para tokens; almacén MAPI `.ost`/`.pst` de Outlook Desktop; y caché `localStorage` aislada por cuenta (`umbral_planned_messages_v1:<email>`).
  - **Edición Enterprise (Escalamiento Relacional):** Conector nativo **PostgreSQL (`psycopg[binary]>=3.2`)** incluido en `backend/pyproject.toml` para despliegues multiusuario concurrentes.
- **Empaquetado Comercial por Módulos (Vendible Completa o por Separado):**
  - **`M0` — Core Auth & Security Kernel:** Autenticación híbrida MAPI/Graph y seguridad `SEC-01`..`SEC-12`.
  - **`M1` — Bandeja Inteligente & Triaje Semántico:** Consola de monitoreo de alertas en 0.5s y consolidación multianual de hilos.
  - **`M2` — Planificación Semanal & Ciclo de Vida de Desarrollo:** Gestión de cupos semanales (máx. 4/semana), detección de `Semana Caída` y flujo `Planificación → Desarrollo → Producción`.
  - **`M3` — Motor OpenXML Excel Marca Blanca & Scheduler Outlook:** Generador `.xlsx` nativo con logo personalizable y despacho programado automático en segundo plano.
  - **`M4` — Conector Masivo SMTP / Zimbra:** Módulo independiente (`/api/v1/zimbra/*`) para reenvío masivo por lotes vía SMTP/TLS.

## Principios de seguridad

- **Cero credenciales en Git:** Ningún secreto, contraseña, llave de sesión, caché de tokens, documento `.docx`/`.xlsx` ni correo corporativo se almacena en el código fuente ni en el repositorio.
- **Protección mediante `.gitignore`:** Los archivos `.env`, `*.bin`, `*.key`, `*.pem`, `*.docx`, `*.xlsx`, `data/`, `.venv/` y `node_modules/` están bloqueados en `.gitignore` (raíz, `backend/` y `outlook-zimbra-frontend/`).
- **Sesiones firmadas, cabeceras HTTP y validación estricta:** Todos los endpoints exigen sesión autenticada (`HttpOnly` cookie firmada con `SESSION_SECRET_KEY`), validación estricta de redirección local (`urlsplit`), neutralización de fórmulas en celdas Excel (`=`, `+`, `-`, `@`), limpieza automática de archivos temporales y cabeceras de seguridad (`X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Referrer-Policy: strict-origin-when-cross-origin`, `Cache-Control: no-store`).
- **Plantilla segura:** Usa siempre `backend/.env.example` como base local para crear `backend/.env` sin subirlo jamás al control de versiones.

## Ejecución rápida en desarrollo

1. **Backend (`http://localhost:8000`):** Consulta la [guía del backend](backend/README.md).
2. **Frontend (`http://localhost:8100`):** Consulta la [guía del frontend](outlook-zimbra-frontend/README.md).
