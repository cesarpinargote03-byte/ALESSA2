# Plan técnico

## Arquitectura implementada

- **Frontend (`outlook-zimbra-frontend`):** Aplicación Ionic/Angular 20 con el sistema de diseño **Umbral Pro — Swiss Sapphire** (superficies en 3 capas + Modo Noche), triaje visual semántico de alertas, bandeja paginada con scroll independiente, planificación por semana ISO (máximo 4 solicitudes por semana) y modal de vista previa y aprobación del archivo **Excel Helpdesk (`.xlsx`)**.
- **Backend (`backend`):** Servicio FastAPI con soporte dual de integración Outlook:
  - **Modo Local MAPI (`OUTLOOK_MODE=local`):** Lectura de alta velocidad de todas las cuentas, carpetas y subcarpetas de Outlook Desktop mediante `Folder.GetTable().GetArray()`, creación de eventos en calendario con `pywintypes.Time` y generación/envío de reportes en Excel `.xlsx` con logo incrustado.
  - **Modo Microsoft Graph (`OUTLOOK_MODE=graph`):** OAuth 2.0 mediante MSAL con caché persistente cifrada con `Fernet`.
- **Seguridad de sesiones, cabeceras y secretos:** Cookie de sesión firmada (`HttpOnly`), cabeceras de seguridad HTTP (`X-Frame-Options: DENY`, `X-Content-Type-Options: nosniff`, `Cache-Control: no-store`), neutralización de fórmulas en Excel, limpieza inmediata de temporales y exclusión estricta de `.env`, `*.docx`, `*.xlsx` y cachés en `.gitignore`.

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
| `estado_planificacion` | VARCHAR | `Planificado` o `Postergado` |

## Contratos de API vigentes

- `POST /api/v1/auth/login-local`: autentica contra la instancia local de Outlook Desktop en Windows y detecta el correo activo.
- `GET /api/v1/auth/status` y `GET /api/v1/auth/me`: estado de autenticación y correo de la sesión.
- `POST /api/v1/auth/logout`: cierra la sesión del servidor e invalida la cookie.
- `POST /api/v1/outlook/sync`: sincroniza todos los correos de todas las carpetas y subcarpetas sin tope fijo.
- `GET /api/v1/outlook/filtros`: devuelve el resumen de carpetas, categorías y años fiscales.
- `GET /api/v1/correos`: devuelve los correos sincronizados con filtros combinables y estado de planificación persistido.
- `GET /api/v1/planificacion`: devuelve las solicitudes planificadas y postergadas activas.
- `POST /api/v1/planificacion/asignar`: valida el límite máximo de **4 solicitudes por semana** (con deduplicación por hilo), crea la cita en el calendario de Outlook y guarda la planificación junto con el usuario/correo solicitante en `backend/data/planning_state.json`.
- `POST /api/v1/planificacion/postergar`: marca la solicitud como **Postergado**, libera su cupo semanal, actualiza el solicitante y opcionalmente envía, abre borrador o programa la entrega (`scheduled_at` vía `DeferredDeliveryTime`) de un correo individual de notificación con resumen ejecutivo y logo Helpdesk.
- `POST /api/v1/planificacion/eliminar`: retira una solicitud de la planificación y libera inmediatamente su cupo semanal en el servidor.
- `POST /api/v1/planificacion/excel`: genera y devuelve el archivo `.xlsx` con el logo proporcional de Helpdesk en `A1:B3` (`<xdr:oneCellAnchor>`) y la tabla `SEMANA | POSTERGADO POR PROYECTO | USUARIO | CORREO | ASUNTO`.
- `POST /api/v1/planificacion/enviar-excel`: genera el `.xlsx`, lo adjunta junto con la tabla HTML y el logo en línea (`cid:logo_helpdesk_umbral` con dimensiones explícitas) y abre el borrador (`mode="display"`), envía al instante (`mode="send"`) o programa el día y hora de entrega (`scheduled_at` vía `DeferredDeliveryTime` en la Bandeja de salida de Outlook).
- `GET /api/v1/planificacion/envios`: devuelve el historial persistido de lotes y notificaciones enviadas o programadas desde Outlook.
