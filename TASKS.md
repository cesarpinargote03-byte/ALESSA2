# Tareas e hitos

Estado actualizado de los hitos del proyecto **Umbral Pro — Gestión y Planificación Outlook**.

## Hito 1: Autenticación, seguridad e infraestructura backend

- [x] **1.1 — Preparar FastAPI y dependencias:** configuración validada con Pydantic Settings, cifrado `Fernet` y soporte dual `OUTLOOK_MODE=local` / `graph`.
- [x] **1.2 — Implementar autenticación local MAPI y Entra ID:** login directo con Outlook Desktop (`POST /api/v1/auth/login-local`) sin requerir permisos de administrador en Entra ID, además del flujo OAuth 2.0 con MSAL.
- [x] **1.3 — Seguridad y endurecimiento (SEC-01 a SEC-07):** validación estricta de redirección con `urlsplit`, sanitización contra inyección de fórmulas en `.xlsx`, limpieza automática de temporales en `%TEMP%`, cabeceras HTTP de seguridad, CORS acotado a orígenes explícitos y `.gitignore` endurecido.

## Hito 2: Integración Outlook, Planificación Semanal y Formato Excel Helpdesk

- [x] **2.1 — Sincronizar mensajes Outlook y consolidar hilos (`ConversationTopic`):** lectura MAPI de alta velocidad (`Folder.GetTable().GetArray()`) recorriendo todas las carpetas y subcarpetas, extrayendo dirección SMTP (`PR_SENDER_SMTP_ADDRESS`), consolidando hilos de respuestas/reenvíos (`RE:`, `RV:`, `FW:`) con prioridad al último correo recibido y unificando categorías del hilo.
- [x] **2.2 — Planificar por semana (máx. 4 por semana) y gestionar estado Postergado:** selección por semana ISO (`YYYY-Www`), control de cupo máximo de 4 solicitudes por semana con deduplicación por hilo y liberación de cupo (`POST /api/v1/planificacion/eliminar`), estado **⏸ Postergado** (`POST /api/v1/planificacion/postergar`) con aviso individual al usuario, edición de usuario/correo solicitante y persistencia en `backend/data/planning_state.json`.
- [x] **2.3 — Generación, envío y programación horaria de Excel Helpdesk (`.xlsx`) por Outlook:** generador `.xlsx` OpenXML nativo con logo oficial de Helpdesk proporcional en `A1:B3`, correo HTML con logo escalado (`width`/`height` explícitos para Outlook Desktop y Web), vista previa editable, descarga `.xlsx`, apertura de borrador, envío inmediato y **programación por día y hora (`DeferredDeliveryTime`)** con registro de lotes.

## Hito 3: Interfaz Ionic/Angular (Umbral Pro — Swiss Sapphire)

- [x] **3.1 — Sistema de diseño Swiss Sapphire en 3 capas + Identidad Vectorial + Modo Noche:** ícono vectorial SVG (`favicon.svg`), Sidebar (`#EAF0F7`), Lienzo (`#F4F7FB`), Superficies (`#FFFFFF`), variables CSS y clases HTML independientes por cada componente, números tabulares (`tabular-nums`) y conmutador de Modo Noche (`body.dark`).
- [x] **3.2 — Bandeja responsiva con Triaje Visual Semántico y Agrupación de Hilos:** scroll propio en tabla, insignia `💬 N en hilo`, historial completo del hilo en el panel de detalle y detección automática en 0.5s de correos de caída/error (`.email-row-failure` + icono `!`) y servicios restablecidos (`.email-row-success` + icono `✓`).
- [x] **3.3 — Modal de Vista Previa Excel, Aprobación y Programación de Envío:** previsualización idéntica al archivo Excel Helpdesk con edición en línea de celdas sincronizada con Planificación y selector de día/hora con atajos rápidos para programar la salida automática en Outlook.
- [x] **3.4 — Historial de Envíos Outlook:** consulta de lotes y avisos enviados, abiertos en borrador o programados con su fecha y hora de entrega desde la pestaña **Envíos Outlook**.
