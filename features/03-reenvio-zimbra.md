# Feature 3: Generación y Envío de Planificación Excel mediante Outlook

## Objetivo

Generar el cuadro de planificación semanal en formato oficial **Excel Helpdesk (`.xlsx`)** y enviarlo directamente a través de **Microsoft Outlook** (con el archivo `.xlsx` adjunto y la tabla HTML con logo incrustado en el cuerpo del correo), previa visualización y aprobación del administrador.

## Historia de usuario

Como administrador único, quiero visualizar cómo quedará la hoja de Excel con las solicitudes planificadas de la semana, editar cualquier campo de ser necesario y aprobar su envío directo o apertura de borrador mediante **Outlook**, para notificar a los usuarios y mantener trazabilidad en la pestaña **Envíos Outlook**.

## Criterios de aceptación

- El sistema genera un archivo `.xlsx` nativo con el logo proporcional de **Helpdesk (`A1:B3`)** y las columnas `SEMANA | POSTERGADO POR PROYECTO | USUARIO | CORREO | ASUNTO`.
- En el cuerpo HTML del correo, el logo de **Helpdesk** (`cid:logo_helpdesk_umbral`) se inserta con dimensiones escaladas explícitas (`width` y `height` en píxeles además de CSS) para garantizar una visualización nítida y proporcional tanto en **Outlook Desktop** (motor Word) como en **Outlook Web**.
- Se neutraliza cualquier prefijo de fórmula (`=`, `+`, `-`, `@`) en las celdas del Excel para prevenir inyección de fórmulas (CSV/XLSX Injection).
- El modal de vista previa permite revisar y editar las celdas (sincronizando cualquier cambio de usuario, correo o motivo con la tabla de Planificación), destinatarios (`Para` y `CC`), asunto y texto introductorio antes de descargar el `.xlsx`, abrir el borrador en Outlook (`mode="display"`) o aprobar el envío (`mode="send"`).
- **Programación de día y hora de envío y Planificador Automático en Segundo Plano (`umbral-outlook-scheduler`):**
  - Permite programar la fecha y hora exacta de salida del correo (con atajos rápidos como *Próximo Lunes 08:00 AM*, *Mañana 08:00 AM*, *05:00 PM* o *En 2 horas*).
  - Cuando se programa en modo `send`, el hilo en segundo plano del backend (`_start_scheduler_thread`) verifica cada 12 segundos los lotes pendientes y, al cumplirse `scheduled_for`, despacha el correo automáticamente por Outlook COM resolviendo destinatarios (`Recipients.ResolveAll()`), limpiando borradores huérfanos en la Bandeja de salida (`Submitted == False`) y ejecutando `namespace.SendAndReceive(False)` para evitar que el mensaje quede retenido en cola.
- **Control manual desde `Envíos Outlook`:**
  - En la tabla de **Envíos Outlook**, cada lote programado cuenta con el botón **"🚀 Enviar ahora"** (`POST /api/v1/planificacion/envios/{batch_id}/enviar-ahora`) para forzar su salida inmediata y el botón **"×"** (`POST /api/v1/planificacion/envios/{batch_id}/cancelar`) para cancelar la programación y limpiar la Bandeja de salida, mientras que los lotes ya enviados disponen del botón **"↻ Reenviar"**.
- Una vez procesado el correo en modo `send`, el archivo temporal se elimina automáticamente del directorio `%TEMP%`.
- Cada envío o programación queda registrado de forma persistente en el historial de **Envíos Outlook** con fecha de creación, horario programado (`scheduled_for`), asunto, archivo adjunto, cantidad de solicitudes, destinatarios y estado (`Enviado`, `Programado`, `Borrador`).
- Credenciales, datos de autenticación y detalles internos del sistema operativo nunca se exponen en mensajes de error ni logs.

## Condiciones de seguridad implementadas

- **Prevención de XLSX Formula Injection (`SEC-02`):** Todos los valores insertados en el archivo `.xlsx` y en la tabla HTML del correo pasan por sanitización de prefijos peligrosos (`=`, `+`, `-`, `@`, `\t`, `\r`) y escapado HTML (`html.escape`).
- **Eliminación inmediata de temporales (`SEC-03`):** Cuando el envío se ejecuta en modo `send` (o si ocurre cualquier excepción al invocar Outlook COM), la carpeta temporal `umbral_excel_*` en `%TEMP%` se borra inmediatamente mediante `shutil.rmtree(temp_dir, ignore_errors=True)`.
- **Endurecimiento de servicio SMTP auxiliar (`SEC-05`):** En los endpoints de lotes se imponen límites estrictos (`max_length=100` en `message_ids` y `recipients`, `max_length=50000` en `body`), verificación de certificados TLS con `ssl.create_default_context()` y sanitización de mensajes de error.

