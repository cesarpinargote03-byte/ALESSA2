# Feature 4: Dashboard Operativo y Métricas (Umbral Pro — Swiss Sapphire)

## Objetivo

Dar al administrador una vista consolidada en tiempo real del estado de las solicitudes sincronizadas desde Outlook, destacando caídas de servicio, recuperaciones y cupos de planificación semanal bajo el sistema de diseño **Swiss Sapphire** (con soporte de **Modo Noche Operativo**).

## Criterios de aceptación implementados

- **Tarjetas KPI con números tabulares (`tabular-nums`) y clases independientes:**
  - **Hilos / Solicitudes (`.stat-card-threads`, `.kpi-icon-threads`):** Total de hilos consolidados y conteo de correos totales y respuestas agrupadas sin tope fijo.
  - **Caídas / Alertas (`.stat-card-alerts`, `.kpi-icon-alerts`):** Conteo automático de incidentes críticos detectados por triaje semántico (`Failure`, `Fallo`, `Error`, `Caída`, `Down`).
  - **Planificados (`.stat-card-planned`, `.kpi-icon-planned`) y Servicios OK (`successCount`):** Solicitudes con semana asignada o postergadas en seguimiento y servicios restablecidos en bandeja.
- **Identidad Visual Vectorial (`favicon.svg`):**
  - Emblema vectorial SVG de **Helpdesk & Planificación Semanal** con fondo exterior transparente, trazos de alto contraste para pestaña de navegador (`16×16 px`) y barra lateral (`44×44 px`).
- **Arquitectura visual en 3 capas + Variables CSS desacopladas + Modo Noche (`body.dark`):**
  - Conmutador instantáneo entre modo claro (`#EAF0F7` / `#F4F7FB` / `#FFFFFF`) y modo noche (`#0B1120` / `#0F172A` / `#131C31`).
  - Cada componente de la interfaz (`.workspace-avatar`, `.profile-avatar`, `.top-avatar`, `.nav-count-inbox`, `.nav-count-planning`, `.kpi-icon-*`, `.thread-toggle-btn`, `.status-avatar-neutral`, `.thread-count-badge`, `.planned-week-badge`, `.postponed-badge`) dispone de sus propias variables CSS exclusivas para permitir ajustes puntuales de estilo sin afectar al resto de la pantalla.

## Condiciones de seguridad implementadas

- **Cabeceras HTTP de seguridad (`SEC-04`):** El backend inyecta `X-Frame-Options: DENY` (protección contra *Clickjacking*), `X-Content-Type-Options: nosniff`, `Referrer-Policy: strict-origin-when-cross-origin` y `Cache-Control: no-store`.
- **Cierre de sesión seguro (`SEC-07`):** Desde la vista de **Configuración**, el administrador dispone del botón **Cerrar sesión** que revoca la sesión en el backend y purga los datos locales almacenados en `localStorage`.

