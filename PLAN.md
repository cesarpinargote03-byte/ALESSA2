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
