# Feature 2: Planificación Semanal (Máx. 4 por Semana) y Formato Excel Helpdesk

## Objetivo

Asignar solicitudes a semanas de trabajo (con un cupo máximo de 4 solicitudes por semana), agendarlas en el calendario de Outlook y generar el reporte oficial en **Excel (`.xlsx`) de Helpdesk** con vista previa interactiva y aprobación del administrador antes de enviarlo por correo.

## Historia de usuario

Como administrador único, quiero planificar hasta 4 solicitudes por semana, registrar si alguna fue postergada por proyecto, visualizar en pantalla cómo quedará el cuadro de Excel con el logo de Helpdesk y aprobar su envío o descarga.

## Criterios de aceptación implementados

- **Selección por semana ISO (`YYYY-Www`):** El modal de planificación permite elegir entre las próximas 20 semanas o cualquier semana del calendario, calculando automáticamente el bloque laboral de lunes (09:00) a viernes (18:00).
- **Límite de 4 solicitudes por semana y deduplicación por hilo:** Cada semana muestra su ocupación actual (`[X/4 cupos]`). Al alcanzar `4/4`, el sistema sugiere automáticamente la siguiente semana libre e impide sobrecargar una semana llena tanto en frontend como en backend (`HTTP 409`), deduplicando por asunto/hilo (`_deduplicate_all_topics`) y liberando el cupo inmediatamente al retirar o postergar una solicitud (`POST /api/v1/planificacion/eliminar`).
- **Estado "⏸ Postergado" y notificación al usuario (`POST /api/v1/planificacion/postergar`):**
  - Permite marcar cualquier solicitud como **⏸ Postergado** indicando el motivo o proyecto prioritario, liberando su cupo semanal sin que desaparezca de la tabla de **Planificación** ni del consolidado Excel.
  - Incluye opción para notificar al usuario solicitante por Outlook (envío inmediato, borrador o **programado por día y hora**) con una tabla ejecutiva concisa (`REQUERIMIENTO | ESTADO | MOTIVO`) y el logo Helpdesk escalado con atributos explícitos `width`/`height` compatibles con Outlook Desktop y Web.
- **Edición y actualización del usuario solicitante:** Permite modificar en la ventana de planificación o en la vista previa de Excel el correo y nombre del solicitante real (con autocompletado de nombre desde el correo cuando el mensaje original fue reenviado `RV:`), reflejando el cambio en **Planificación**, **Bandeja** y **Excel**.
- **Persistencia en servidor y cliente:** Las solicitudes planificadas y postergadas se persisten en `backend/data/planning_state.json` y en `localStorage` para mantener el estado entre reinicios y recargas.
- **Creación de cita en Outlook local:** Se registra en el calendario de Outlook mediante `pywintypes.Time` para garantizar compatibilidad con configuraciones regionales de Windows en español.
- **Formato Excel Helpdesk (`.xlsx`) con Logo Proporcional:**
  - Celdas `A1:B3` combinadas con el logo oficial (`src/assets/logo-helpdesk.png`) anclado mediante `<xdr:oneCellAnchor>` respetando su relación de aspecto exacta sin deformarse.
  - Fila 4 de separación en blanco.
  - Fila 5 con encabezados: `SEMANA | POSTERGADO POR PROYECTO | USUARIO | CORREO | ASUNTO`.
- **Vista Previa Interactiva, Aprobación y Programación de Envío:**
  - Antes de enviar, el administrador visualiza la hoja de Excel en pantalla, puede editar cualquier celda o destinatario, elegir envío inmediato o **programar día y hora de salida (`DeferredDeliveryTime`)**, y optar entre:
    1. **Solo Descargar Excel (`.xlsx`)**
    2. **Abrir Borrador / Borrador Programado en Outlook (`mode="display"`)**
    3. **Aprobar y Enviar Ahora / Programar Envío en Outlook (`mode="send"`)**

## Condiciones de seguridad implementadas

- **Neutralización de Inyección de Fórmulas en Excel (`SEC-02`):** En `build_planning_excel_bytes()`, cualquier celda (`semana`, `postergado_por_proyecto`, `usuario`, `correo`, `asunto`) cuyo contenido inicie con `=`, `+`, `-`, `@`, `\t` o `\r` es prefijada con `'` antes de ser escapada en XML, bloqueando ataques de CSV/XLSX Formula Injection o DDE.
- **Sanitización de nombres de archivo y limpieza de `%TEMP%` (`SEC-03`):** El nombre del archivo `.xlsx` se filtra con `re.sub(r"[^A-Za-z0-9_.-]", "_", filename)` para evitar *Path Traversal*, y el directorio temporal se elimina con `shutil.rmtree` tras el envío.
- **Ocultamiento de errores internos COM (`SEC-03`):** En caso de fallo de comunicación con Outlook Desktop, el backend devuelve un mensaje controlado sin exponer rutas locales ni trazas de `pywin32`.
