# Plataforma de Gestión y Planificación Outlook (Umbral Pro)

Plataforma centralizada para sincronizar todas las bandejas y subcarpetas de **Microsoft Outlook**, clasificar alertas con triaje visual semántico, planificar solicitudes por semana (con cupo máximo de 4 solicitudes semanales), generar y previsualizar el formato oficial en **Excel (`.xlsx`) de Helpdesk** y enviarlo directamente desde **Outlook** con aprobación previa del administrador.

## Funcionalidades principales implementadas

- **Sincronización completa de Outlook (`OUTLOOK_MODE=local` y `graph`) y Consolidación de Hilos:**
  - **Modo Local MAPI (`pywin32` / `win32com.client`):** Conecta directamente con la aplicación de escritorio de Outlook en Windows sin necesidad de registrar una app en Microsoft Entra ID. Recorre todas las cuentas, carpetas y subcarpetas mediante `Folder.GetTable().GetArray()` a alta velocidad, extrayendo remitente SMTP (`PR_SENDER_SMTP_ADDRESS`), múltiples categorías, carpeta de origen y año fiscal sin límite fijo en el contador.
  - **Consolidación de Hilos (`💬 N en hilo`):** Unifica automáticamente las cadenas de correos (`RE:`, `RV:`, `FW:`) bajo un mismo requerimiento mostrando el último mensaje entrante del hilo, fusionando sus categorías y manteniendo accesible todo el historial de mensajes.
  - **Modo Microsoft Graph (`MSAL`):** Soporte OAuth 2.0 con caché de tokens cifrada mediante `Fernet`.
- **Sistema de Diseño "Umbral Pro — Swiss Sapphire" e Identidad Vectorial:**
  - Arquitectura de superficies en 3 capas (`#EAF0F7` Sidebar, `#F4F7FB` Lienzo y `#FFFFFF` Tarjetas/Tabla), **Modo Noche Operativo (`body.dark`)** e ícono vectorial (`favicon.svg`).
  - **Triaje Visual Semántico en 0.5s:** Identificación automática de correos de caída/error (`.email-row-failure` con borde rojo coral e icono `!`) y servicios restablecidos (`.email-row-success` con borde esmeralda e icono `✓`).
  - **HTML/CSS desacoplado por componente:** Variables CSS y clases exclusivas para cada elemento visual (avatares, contadores de navegación, iconos KPI individuales, insignias de hilo, semana y estado postergado) y alineación numérica con `tabular-nums`.
- **Planificación Semanal (Máx. 4 por semana), Estado Postergado y Envío Programado en Outlook:**
  - Asignación por semana ISO (`YYYY-Www`, bloque laboral de lunes a viernes) con validación de cupo máximo de **4 solicitudes por semana**, deduplicación por hilo y creación de evento en el Calendario de Outlook local (`pywintypes.Time`).
  - **Estado ⏸ Postergado y Notificación al Solicitante:** Permite postergar solicitudes por prioridad de proyecto liberando el cupo semanal, actualizar los datos del usuario solicitante real y enviar o programar un correo individual de aviso con tabla ejecutiva resumida y logo Helpdesk.
  - **Vista Previa Interactiva, Formato Excel Helpdesk y Envío Programado (`DeferredDeliveryTime`):** Simulación en pantalla idéntica a la hoja de Excel con el logo proporcional de **Helpdesk (`A1:B3`)** y columnas `SEMANA | POSTERGADO POR PROYECTO | USUARIO | CORREO | ASUNTO`, permitiendo editar celdas, descargar el `.xlsx`, abrir borrador, enviar al instante o **programar el día y hora exacta de salida** en Outlook.

## Documentación del proyecto

- [SDD: índice de especificación](SDD.md)
- [Features y criterios de aceptación](features/)
- [Plan técnico y contratos de API](PLAN.md)
- [Tareas e hitos](TASKS.md)
- [Backend: configuración y ejecución local](backend/README.md)
- [Frontend: configuración y ejecución local](outlook-zimbra-frontend/README.md)

## Pila tecnológica

- **IDE:** Visual Studio Code.
- **Backend:** Python 3.11+, FastAPI, `pywin32` (MAPI local), MSAL, Pydantic Settings y Cryptography (`Fernet`).
- **Frontend:** Ionic Framework con Angular 20 (Standalone Components).
- **Generación de Reportes:** Motor OpenXML `.xlsx` nativo en Python (con incrustación proporcional de logo PNG en `xl/drawings/drawing1.xml` y protección contra inyección de fórmulas).
- **Integraciones de Correo:** Outlook Desktop MAPI (`win32com.client`) y Microsoft Graph para lectura de bandejas, agendamiento en calendario y envío directo de reportes con adjunto `.xlsx`.

## Principios de seguridad

- **Cero credenciales en Git:** Ningún secreto, contraseña, llave de sesión, caché de tokens, documento `.docx`/`.xlsx` ni correo corporativo se almacena en el código fuente ni en el repositorio.
- **Protección mediante `.gitignore`:** Los archivos `.env`, `*.bin`, `*.key`, `*.pem`, `*.docx`, `*.xlsx`, `data/`, `.venv/` y `node_modules/` están bloqueados en `.gitignore` (raíz, `backend/` y `outlook-zimbra-frontend/`).
- **Sesiones firmadas, cabeceras HTTP y validación estricta:** Todos los endpoints exigen sesión autenticada (`HttpOnly` cookie firmada con `SESSION_SECRET_KEY`), validación estricta de redirección local (`urlsplit`), neutralización de fórmulas en celdas Excel (`=`, `+`, `-`, `@`), limpieza automática de archivos temporales y cabeceras de seguridad (`X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Referrer-Policy: strict-origin-when-cross-origin`, `Cache-Control: no-store`).
- **Plantilla segura:** Usa siempre `backend/.env.example` como base local para crear `backend/.env` sin subirlo jamás al control de versiones.

## Ejecución rápida en desarrollo

1. **Backend (`http://localhost:8000`):** Consulta la [guía del backend](backend/README.md).
2. **Frontend (`http://localhost:8100`):** Consulta la [guía del frontend](outlook-zimbra-frontend/README.md).
