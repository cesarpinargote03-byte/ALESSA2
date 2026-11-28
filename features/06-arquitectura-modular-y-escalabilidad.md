# Feature 6: Arquitectura Modular Comercializable, Base de Datos y Escalabilidad

## Objetivo

Definir la arquitectura modular, los patrones de diseño, el modelo de persistencia (base de datos local y escalamiento a motor relacional) y el esquema de empaquetado comercial de **Umbral Pro**, de modo que la plataforma pueda **venderse como suite completa o por módulos independientes (*add-ons*)** y escalar desde una estación de trabajo individual hasta un despliegue corporativo multiusuario.

---

## 1. Tipo de Arquitectura y Patrones de Diseño

### Estilo Arquitectónico
- **Monolito Modular Desacoplado con API-First Backend (`FastAPI ASGI`) + Single-Page Application (`Angular 20 / Ionic 8`):**
  - El backend está particionado en paquetes de dominio independientes (`app/auth`, `app/outlook`, `app/zimbra`) registrados mediante `APIRouter` sobre una factoría central (`create_app` en `backend/app/main.py`).
  - El frontend utiliza **Standalone Components** de Angular 20 con Ionic 8 y Capacitor 7, permitiendo compilar la misma base de código como **Aplicación Web Corporativa**, **PWA** o **Aplicación Móvil / Escritorio Híbrida**.

### Patrones de Diseño Implementados
1. **Application Factory Pattern (`create_app`):** Inicializa middlewares de seguridad (`SecurityHeadersMiddleware`, `SessionMiddleware`, `CORSMiddleware`), configuración validada y servicios desacoplados, facilitando pruebas aisladas y despliegues por entorno (`development` / `production`).
2. **Dependency Injection & Service Layer Pattern (`FastAPI Depends` / Angular `inject()`):** Los controladores HTTP (`routes.py`) delegan toda la lógica de negocio a servicios especializados (`MicrosoftAuthService`, `OutlookGraphService`, `ZimbraSMTPService`).
3. **Dual-Adapter / Strategy Pattern (`OUTLOOK_MODE=local` vs `graph`):** Abstrae el origen de datos de correo y calendario permitiendo operar contra **Outlook Desktop vía COM/MAPI (`pywin32`)** (sin requerir licencias ni permisos de administrador en Entra ID) o contra **Microsoft Graph REST API (`msal` + `httpx`)** sin cambiar la interfaz del frontend.
4. **Background Daemon Scheduler Pattern (`umbral-outlook-scheduler`):** Hilo demonio sincronizado con `threading.Lock` que evalúa cada 12 segundos la cola de envíos diferidos, resuelve destinatarios MAPI (`ResolveAll()`) y fuerza la salida de la Bandeja de salida (`SendAndReceive(False)`).
5. **Progressive Disclosure UI Pattern:** Separa la carga cognitiva del operador mediante vistas modulares (`inbox`, `planning`, `batches`, `overview`, `settings`) y píldoras de etapa (`Planificación`, `Semana Caída`, `En Desarrollo`, `En Producción`).

---

## 2. Arquitectura de Base de Datos y Persistencia (Dual-Tier Storage)

La plataforma implementa una estrategia de persistencia en **dos niveles** para maximizar la facilidad de venta (instalación inmediata sin servidor de base de datos) y permitir escalamiento empresarial:

| Capa de Datos | Motor Actual (Edición Workstation / Single-Tenant) | Motor Escalable (Edición Enterprise / Multi-Tenant) | Propósito y Seguridad |
|---|---|---|---|
| **1. Estado de Planificación, Etapas y Cola de Envíos** | **JSON Document Store Transaccional** (`backend/data/planning_state.json`) | **PostgreSQL 15+** mediante driver `psycopg[binary]>=3.2` (ya incluido en `backend/pyproject.toml`) | Almacena `planned_by_message` (semanas ISO, postergaciones, `etapa`, `es_semana_caida`, `historial_etapas`) y `sent_batches` (cola del scheduler e historial de envíos). |
| **2. Bóveda de Tokens OAuth / MSAL** | **Archivo Binario Cifrado (`Fernet` AES-128-CBC + HMAC-SHA256)** (`backend/data/msal_cache.bin`) con `FileLock` | **PostgreSQL (`bytea` cifrado con `Fernet`) / Redis** | Protege tokens de acceso y refresco en reposo (`EncryptedTokenCache` en `backend/app/auth/cache.py`). |
| **3. Fuente Primaria de Correos y Calendario** | **Base de datos MAPI local de Outlook (`.ost` / `.pst`)** vía `Folder.GetTable().GetArray()` | **Microsoft Exchange Online / Graph API** | Los correos originales nunca se duplican fuera de Outlook; Umbral Pro indexa únicamente sus metadatos operativos en memoria y estado. |
| **4. Caché Operativa en Cliente** | **Browser `localStorage` aislado por cuenta** (`umbral_planned_messages_v1:<email>`) | **Browser `localStorage` + Sincronización REST** | Garantiza respuesta instantánea en la UI y purga automática ante cierre o expiración de sesión (`SEC-12`). |

---

## 3. Catálogo de Módulos Comercializables (Venta Completa o por Separado)

El código está desacoplado para comercializarse bajo **3 modalidades de licenciamiento**: **Módulos Individuales**, **Edición Profesional (Workstation)** o **Suite Empresarial Completa**:

| ID | Módulo Comercial | Paquetes / Rutas Asociadas | Valor Comercial (Vendible por Separado) |
|---|---|---|---|
| **`M0`** | **Core Auth & Security Kernel** *(Base incluida en toda edición)* | `backend/app/config.py`, `backend/app/main.py`, `backend/app/auth/*` (`/api/v1/auth/*`, `/health`) | Conector híbrido Windows MAPI / Microsoft Graph + controles de ciberseguridad `SEC-01` a `SEC-12`. |
| **`M1`** | **Bandeja Inteligente & Triaje Semántico NOC/Helpdesk** | `POST /api/v1/outlook/sync`, `GET /api/v1/outlook/filtros`, `GET /api/v1/correos` + Vista `inbox` | Se puede vender de forma independiente como **Consola de Triaje y Monitoreo de Alertas** (detección en 0.5s de caídas/recuperaciones y consolidación multianual de hilos `💬 N en hilo`). |
| **`M2`** | **Planificación Semanal & Ciclo de Vida de Desarrollo** | `GET /api/v1/planificacion`, `POST /api/v1/planificacion/asignar`, `/postergar`, `/cambiar-etapa`, `/eliminar` + Vista `planning` | Se puede vender como **Gestor de Capacidad y Seguimiento de Requerimientos** (tope configurable de N solicitudes/semana, detección de **Semana Caída**, flujo `Planificación → Desarrollo → Producción` y agendamiento en Calendario Outlook). |
| **`M3`** | **Motor OpenXML Excel Marca Blanca & Scheduler Outlook** | `POST /api/v1/planificacion/excel`, `/enviar-excel`, `GET /api/v1/planificacion/envios`, `POST .../enviar-ahora`, `.../cancelar` + Vista `batches` | Se puede vender como **Automatizador de Reportes Ejecutivos y Despacho Programado** (generador `.xlsx` nativo sin requerir Microsoft Excel instalado, logo personalizable por cliente en `src/assets/logo-helpdesk.png` y envío programado desatendido). |
| **`M4`** | **Conector de Distribución Masiva SMTP / Zimbra** | `backend/app/zimbra/*` (`POST /api/v1/zimbra/reenvio-masivo`, `GET /api/v1/zimbra/reenvio-masivo/{batch_id}`) | Add-on independiente para organizaciones que utilizan **Zimbra Collaboration Suite** o relays SMTP estándar para notificaciones masivas con control de lotes y TLS estricto. |

---

## 4. Capacidades de Escalabilidad y Marca Blanca (*White-Label*)

1. **Personalización Marca Blanca (*White-Label*) sin recompilar el Backend:**
   - Reemplazando `outlook-zimbra-frontend/src/assets/logo-helpdesk.png` y `src/assets/icon/favicon.svg`, tanto la interfaz web como los archivos Excel `.xlsx` generados (`xl/drawings/drawing1.xml`) y los correos HTML salientes (`cid:logo_helpdesk_umbral`) adoptan automáticamente la imagen corporativa del cliente conservando su proporción exacta.
2. **Capacidad Semanal Parametrizable:**
   - La constante `MAX_REQUESTS_PER_WEEK = 4` (`OutlookGraphService` y `HomePage.maxPerWeek`) puede ajustarse por cliente o equipo de desarrollo.
3. **Escalabilidad Horizontal (De JSON Local a PostgreSQL):**
   - El driver `psycopg[binary]>=3.2` ya forma parte de las dependencias base (`backend/pyproject.toml`), permitiendo sustituir los métodos `_load_persisted_state()` y `_save_persisted_state()` de `OutlookGraphService` por una tabla relacional en PostgreSQL cuando el cliente requiera múltiples supervisores concurrentes.
