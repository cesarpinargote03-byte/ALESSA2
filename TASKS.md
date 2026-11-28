# Tareas e hitos

Estado actualizado de los hitos del proyecto **Umbral Pro — Gestión y Planificación Outlook**.

## Hito 1: Autenticación, seguridad e infraestructura backend

- [x] **1.1 — Preparar FastAPI y dependencias:** configuración validada con Pydantic Settings, cifrado `Fernet` y soporte dual `OUTLOOK_MODE=local` / `graph`.
- [x] **1.2 — Implementar autenticación local MAPI y Entra ID:** login directo con Outlook Desktop (`POST /api/v1/auth/login-local`) sin requerir permisos de administrador en Entra ID, además del flujo OAuth 2.0 con MSAL.
- [x] **1.3 — Seguridad y endurecimiento (SEC-01 a SEC-12):** validación estricta de redirección con `urlsplit`, sanitización contra inyección de fórmulas en `.xlsx`, sanitización de `filename` en cabeceras `Content-Disposition` y rutas temporales (`_sanitize_excel_filename`), bloqueo de `/auth/login-local` fuera de modo local, CORS de desarrollo restringido a `APP_ENV=development`, cota de memoria en lotes SMTP, aislamiento de `localStorage` por cuenta y `.gitignore` endurecido.

## Hito 2: Integración Outlook, Ciclo de Vida por Etapas y Formato Excel Helpdesk

- [x] **2.1 — Sincronizar mensajes Outlook y consolidar hilos multianuales (`ConversationTopic`):** lectura MAPI de alta velocidad (`Folder.GetTable().GetArray()`) recorriendo todas las carpetas y subcarpetas, extrayendo dirección SMTP (`PR_SENDER_SMTP_ADDRESS`), consolidando hilos de respuestas/reenvíos (`RE:`, `RV:`, `FW:`) sin fragmentarlos por cambio de año, priorizando el último correo recibido en **Bandeja de entrada** y normalizando prefijos `RE:`/`RV:` en el buscador.
- [x] **2.2 — Planificar por semana (máx. 4 por semana), gestionar ciclo de vida (`Planificación`, `Semana Caída`, `En Desarrollo`, `En Producción`) y estado Postergado:** selección por semana ISO (`YYYY-Www`), control de cupo máximo de 4 solicitudes activas por semana, retiro de semana o postergación (`POST /api/v1/planificacion/eliminar`), transición de etapa sin correo obligatorio (`POST /api/v1/planificacion/cambiar-etapa`), detección automática de **⚠️ Semana Caída**, selección elegible por semana y por solicitud (*checkboxes*) para envío de correo en cada etapa y persistencia en `backend/data/planning_state.json`.
- [x] **2.3 — Generación, envío y planificador automático en segundo plano de Excel Helpdesk (`.xlsx`) por Outlook:** generador `.xlsx` OpenXML nativo con logo oficial de Helpdesk proporcional en `A1:B3`, correo HTML con logo escalado, planificador automático en segundo plano (`umbral-outlook-scheduler`) que despacha lotes programados a la hora exacta con resolución MAPI (`ResolveAll()`) y `SendAndReceive(False)`, además de despacho manual inmediato (`enviar-ahora`) y cancelación de cola (`cancelar`).

## Hito 3: Interfaz Ionic/Angular (Umbral Pro — Swiss Sapphire)

- [x] **3.1 — Sistema de diseño Swiss Sapphire en 3 capas + Identidad Vectorial + Modo Noche:** ícono vectorial SVG (`favicon.svg`), Sidebar (`#EAF0F7`), Lienzo (`#F4F7FB`), Superficies (`#FFFFFF`), variables CSS y clases HTML independientes por cada componente, números tabulares (`tabular-nums`) y conmutador de Modo Noche (`body.dark`).
- [x] **3.2 — Bandeja responsiva con Triaje Visual Semántico, Agrupación de Hilos y Acciones en Detalle:** scroll propio en tabla, filas limpias con dos iconos compactos (`📅` y `···`), insignia `💬 N en hilo`, historial completo del hilo y panel de acciones de etapa y retiro (`🗑 Quitar de semana o postergación`) alineado al final de **DETALLE DE SOLICITUD — OUTLOOK**.
- [x] **3.3 — Vista de Planificación por Píldoras de Etapa y Modal de Vista Previa Excel:** navegación por etapas (`📅 1. En Planificación`, `⚠️ Semana Caída`, `🛠️ 2. En Desarrollo`, `🚀 3. En Producción`), filtro por semana y selección por *checkbox* en todas las etapas, y modal de previsualización Excel con selector de etapa a registrar al enviar el correo.
- [x] **3.4 — Historial y Control de Cola en Envíos Outlook:** consulta de lotes enviados, abiertos en borrador o programados con botones de acción directa **"🚀 Enviar ahora"**, **"↻ Reenviar"** y **"×"** (Cancelar).

## Hito 4: Modularización Comercial, Persistencia Dual y Escalabilidad

- [x] **4.1 — Estructuración en 5 Módulos Comercializables (`M0` a `M4`):** separación de responsabilidades en paquetes de backend (`app/auth`, `app/outlook`, `app/zimbra`) y vistas modulares en frontend (`inbox`, `planning`, `batches`, `overview`, `settings`) para venta completa o por módulos independientes.
- [x] **4.2 — Arquitectura de Persistencia Dual-Tier y Marca Blanca (*White-Label*):** almacenamiento local transaccional (`planning_state.json` + `msal_cache.bin` cifrado con `Fernet` + `localStorage` aislado por cuenta), conector PostgreSQL (`psycopg[binary]>=3.2`) listo en `pyproject.toml` para escalamiento multiusuario y personalización directa de logo corporativo en Excel/HTML/UI.
