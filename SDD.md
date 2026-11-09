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
  - [Feature 5: Ciberseguridad y Endurecimiento de la Plataforma (`SEC-01` a `SEC-07`)](features/05-ciberseguridad-y-endurecimiento.md)
- [Plan: arquitectura, datos y contratos de API](PLAN.md)
- [Tasks: hitos, tareas y dependencias](TASKS.md)
- [Backend: guía de desarrollo local](backend/README.md)
- [Frontend: guía de desarrollo local](outlook-zimbra-frontend/README.md)

## Módulos y Capacidades Implementadas

1. **Sincronización MAPI y Consolidación de Hilos de Conversación ([Feature 1](features/01-bandeja-outlook.md)):**
   - Lectura recursiva de cuentas, carpetas y subcarpetas de Outlook Desktop (`Folder.GetTable().GetArray()`).
   - Agrupación automática de cadenas de respuestas y reenvíos (`RE:`, `RV:`, `FW:`) por tema de conversación (`conversation_topic`), priorizando los datos del último correo entrante del hilo, consolidando las categorías heredadas en una sola fila con contador `💬 N en hilo` y ofreciendo historial completo seleccionable en el panel de detalle.
   - Triaje visual semántico inmediato para incidentes críticos (`.email-row-failure`) y recuperaciones de servicio (`.email-row-success`).
2. **Planificación Semanal (Máx. 4 por Semana), Estado Postergado y Reasignación de Solicitante ([Feature 2](features/02-planificacion-semanal.md)):**
   - Asignación por semana ISO (`YYYY-Www`) con control de cupo máximo de **4 solicitudes por semana**, deduplicación automática por hilo y liberación de cupo (`POST /api/v1/planificacion/eliminar`).
   - Estado **⏸ Postergado** (`POST /api/v1/planificacion/postergar`) que conserva la solicitud visible en la tabla de Planificación y en el reporte Excel sin ocupar cupo semanal, permitiendo su reprogramación en cualquier momento.
   - Edición directa del nombre y correo del usuario solicitante (para casos de solicitudes reenviadas por terceros) con actualización sincronizada en Planificación, Bandeja y Excel.
   - Persistencia dual en servidor (`backend/data/planning_state.json`) y cliente (`localStorage`).
3. **Generación de Excel Helpdesk y Programación de Envíos en Outlook ([Feature 3](features/03-reenvio-zimbra.md)):**
   - Generación de archivo `.xlsx` OpenXML nativo con logo Helpdesk proporcional en `A1:B3` y envío de correos HTML con logo embebido (`cid:logo_helpdesk_umbral`) con dimensiones explícitas compatibles con Outlook Desktop y Outlook Web.
   - **Programación de día y hora de envío (`DeferredDeliveryTime`):** Soporte para envío inmediato, apertura de borrador o entrega diferida programada por fecha y hora en la Bandeja de salida de Outlook, tanto para el consolidado semanal Excel como para los avisos individuales al solicitante.
   - Registro histórico en la vista **Envíos Outlook** con estado (`Enviado`, `Programado`, `Borrador`).
4. **Identidad Visual Vectorial y Arquitectura CSS Desacoplada ([Feature 4](features/04-dashboard-metricas.md)):**
   - Ícono oficial en formato vectorial (`favicon.svg`) y sistema de diseño **Swiss Sapphire** en 3 capas con Modo Noche Operativo (`body.dark`).
   - Clases HTML y variables CSS independientes por cada componente (avatares, contadores laterales, iconos de tarjetas KPI, etiquetas de hilo, semana y postergación) para garantizar escalabilidad visual.

## Condiciones Obligatorias de Ciberseguridad (`SEC-01` a `SEC-07`)

Toda modificación o evolución del sistema debe cumplir estrictamente las siguientes condiciones de seguridad implementadas:

1. **`SEC-01` — Prevención de Open Redirect en Autenticación (`backend/app/auth/routes.py`):**
   - El redireccionamiento posterior al inicio de sesión nunca debe confiar en coincidencias de prefijo de texto (`startswith`) sobre el encabezado HTTP `Referer`.
   - Debe analizarse con `urllib.parse.urlsplit` y permitir únicamente esquemas `http`/`https`, `hostname` exacto en `{"localhost", "127.0.0.1"}` y `port` en `{8100, 4200}`. Cualquier valor distinto o malformado redirige a `settings.frontend_redirect_url`.
2. **`SEC-02` — Neutralización de Inyección de Fórmulas en Excel `.xlsx` (`backend/app/outlook/service.py`):**
   - Todo dato proveniente de correos externos (`usuario`, `correo`, `asunto`, `semana`, `postergado_por_proyecto`) debe sanitizarse antes de escribirse en `xl/worksheets/sheet1.xml`.
   - Si un valor comienza con caracteres de ejecución de fórmulas o comandos DDE (`=`, `+`, `-`, `@`, `\t`, `\r`), se le antepone automáticamente un apóstrofe (`'`) además del escapado XML/HTML.
3. **`SEC-03` — Ciclo de Vida Seguro de Archivos Temporales y Errores COM (`backend/app/outlook/service.py`):**
   - Los directorios temporales creados en `%TEMP%` (`umbral_excel_*`) para adjuntar archivos `.xlsx` en Outlook deben eliminarse inmediatamente mediante `shutil.rmtree(temp_dir, ignore_errors=True)` tras completar el envío (`mode="send"`) o si ocurre una excepción.
   - Las excepciones internas de COM/MAPI (`pywin32`) nunca deben exponer trazas crudas del sistema operativo en las respuestas HTTP.
4. **`SEC-04` — Cabeceras HTTP Defensivas y CORS Estricto (`backend/app/main.py`):**
   - Todas las respuestas incluyen las cabeceras `X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY` y `Referrer-Policy: strict-origin-when-cross-origin`. Las rutas `/api/*` incluyen además `Cache-Control: no-store`.
   - La política CORS prohíbe comodines abiertos (`allow_origin_regex` o `allow_headers=["*"]`) cuando `allow_credentials=True`, restringiendo orígenes a `localhost`/`127.0.0.1` en los puertos `8100` y `4200` y cabeceras a `["Content-Type", "Accept", "X-Requested-With", "Authorization"]`.
5. **`SEC-05` — Endurecimiento de Lotes y Contexto TLS (`backend/app/zimbra/`):**
   - Los esquemas de envío por lotes limitan `message_ids` y `recipients` a `max_length=100` y `body` a `max_length=50000`.
   - Las conexiones TLS salientes exigen validación de certificados mediante `ssl.create_default_context()` y los estados de error devuelven códigos genéricos sin filtrar topología interna.
6. **`SEC-06` — Cotas Superiores de Paginación y Sincronización (`backend/app/outlook/routes.py`):**
   - Los parámetros `limit` y `page_size` imponen una cota máxima (`le=1000000`) para evitar agotamiento de memoria (DoS) por valores arbitrarios.
7. **`SEC-07` — Higiene de Sesión en Cliente y Protección de Repositorio (`home.page.ts`, `.gitignore`):**
   - El cierre de sesión (`logout()`) invalida la sesión en el backend (`POST /api/v1/auth/logout`) y elimina inmediatamente los metadatos locales (`localStorage.removeItem('umbral_planned_messages_v1')`).
   - Los archivos `.gitignore` bloquean `.env`, `*.bin`, `*.key`, `*.pem`, `*.docx`, `*.xlsx`, `data/`, `.venv/` y `node_modules/`.

## Orden sugerido de lectura

1. Leer el [README](README.md) para entender el propósito, la pila y los principios de seguridad.
2. Revisar las [features](features/) para conocer el comportamiento esperado y las condiciones de seguridad de cada módulo.
3. Consultar el [plan técnico](PLAN.md) antes de definir contratos o persistencia.
4. Revisar los hitos completados en [TASKS.md](TASKS.md).
