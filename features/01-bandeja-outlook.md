# Feature 1: Bandeja de Outlook y Triaje Visual Semántico

## Objetivo

Centralizar en el dashboard todos los correos entrantes de todas las carpetas y subcarpetas de Outlook, permitiendo clasificarlos visualmente en medio segundo y filtrarlos sin límite artificial en el contador.

## Historia de usuario

Como administrador único, quiero visualizar todos los correos de mis bandejas y subcarpetas de Outlook, distinguir de inmediato las caídas de servicio frente a las recuperaciones y filtrar por categoría, año fiscal, carpeta y texto de búsqueda.

## Criterios de aceptación implementados

- **Lectura completa de carpetas y subcarpetas:** En modo local MAPI (`OUTLOOK_MODE=local`), el backend recorre recursivamente todas las carpetas de correo usando `Folder.GetTable().GetArray()` y extrae la dirección SMTP del remitente desde `PR_SENDER_SMTP_ADDRESS` sin llamadas lentas a Active Directory.
- **Consolidación inteligente y multianual de hilos de conversación (`groupByThread`):**
  - Los correos pertenecientes a un mismo hilo (`RE:`, `RV:`, `FW:`, `ENC:`) se agrupan bajo su tema limpio normalizado (`conversation_topic`) sin fragmentarse aunque el hilo cruce de año fiscal (`2025` → `2026`), mostrando siempre el **último correo entrante de `Bandeja de entrada`** (remitente y fecha de recepción más reciente, excluyendo *Elementos enviados*).
  - El buscador limpia automáticamente prefijos `RE:`, `RV:` y `FW:` del texto buscado e inspecciona todos los mensajes consolidados en `thread_messages`, garantizando que al pegar un asunto con `RE:` se encuentre siempre el hilo encabezado por el correo más reciente.
  - Las categorías de Outlook asignadas a cualquier mensaje del hilo se unifican en la solicitud consolidada junto con la insignia **`💬 N en hilo`**.
  - El panel lateral **DETALLE DE SOLICITUD — OUTLOOK** muestra el historial completo de mensajes del hilo ordenados del más reciente al más antiguo, permite seleccionar cualquier correo del hilo como remitente activo y concentra en su parte inferior las acciones bien alineadas de planificación, transición de etapa y retiro (`🗑 Quitar de semana o postergación`).
- **Contador real sin tope fijo:** El contador refleja el total real de hilos y correos sincronizados y se incrementa conforme ingresan nuevos mensajes.
- **Triaje Visual Semántico en 0.5 segundos:**
  - Los correos de caída o fallo (`Failure`, `Error`, `Caída`, `Cierre inesperado`, `Down`) muestran borde izquierdo rojo coral (`#F43F5E`) e icono de alerta `!`.
  - Los correos de servicio restablecido (`Success`, `Restablecido`, `Recovered`, `Resuelto`) muestran borde izquierdo verde esmeralda (`#10B981`) e icono `✓`.
- **HTML/CSS desacoplado por componente y columna:** Cada columna (`Remitente`, `Asunto`, `Categoría`, `Carpeta`, `Recibido`, `Acciones`) y cada elemento visual (`.status-avatar-neutral`, `.thread-count-badge`, `.inbox-week-badge`, `.inbox-category-tag`) posee sus propias clases y variables CSS independientes en `home.page.html` y `home.page.scss`.

## Condiciones de seguridad implementadas

- **Autenticación obligatoria (`require_graph_access_token`):** Ninguna petición a `/api/v1/outlook/sync`, `/api/v1/outlook/filtros` ni `/api/v1/correos` se procesa sin una cookie de sesión firmada (`HttpOnly`) válida.
- **Protección contra Open Redirect (`SEC-01`):** El inicio de sesión en `/api/v1/auth/login` valida el encabezado `Referer` con `urllib.parse.urlsplit`, permitiendo redirección únicamente a `localhost` o `127.0.0.1` en los puertos autorizados (`8100`, `4200`).
- **Cotas de paginación y sincronización (`SEC-06`):** Los parámetros `limit` y `page_size` cuentan con validación `ge=1, le=1000000` para impedir ataques de denegación de servicio (DoS) por consumo excesivo de memoria.
- **No almacenamiento en caché de navegador (`SEC-04`):** Todas las respuestas de `/api/v1/correos` y `/api/v1/outlook/*` incluyen `Cache-Control: no-store` y `X-Content-Type-Options: nosniff`.
- **Limpieza de datos al cerrar sesión (`SEC-07`):** Al ejecutar `logout()`, el frontend limpia tanto la sesión del servidor como los metadatos en `localStorage`.
