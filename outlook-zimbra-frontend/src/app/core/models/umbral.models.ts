/**
 * MÓDULO M0 — Core Models & Contratos de Dominio (Umbral Frontend)
 * Define las estructuras de datos compartidas entre los módulos M1 (Bandeja),
 * M2 (Planificación & Ciclo de Vida) y M3 (Excel Marca Blanca & Lotes Programados).
 */

export type PlanningStageTab = 'planificacion' | 'caida' | 'desarrollo' | 'produccion';

export type WorkspaceView = 'overview' | 'inbox' | 'planning' | 'batches' | 'settings';

export interface StageHistory {
  planificacion_at?: string | null;
  caida_at?: string | null;
  desarrollo_at?: string | null;
  produccion_at?: string | null;
}

export interface MailItem {
  id: string;
  subject: string;
  conversation_topic?: string;
  remitente_email: string;
  remitente_nombre?: string;
  categoria: string | null;
  categorias?: string[];
  ano_fiscal: number | null;
  carpeta_origen: string;
  received_at: string;
  semana_planificada_inicio?: string;
  semana_planificada_fin?: string;
  semana_iso?: string;
  semana_numero?: number;
  estado_planificacion?: string;
  outlook_event_id?: string;
  postergado_por_proyecto?: string;
  etapa?: PlanningStageTab;
  es_semana_caida?: boolean;
  historial_etapas?: StageHistory;
  ultimo_lote_notificacion?: string;
  ultima_notificacion_at?: string;
  thread_count?: number;
  thread_messages?: MailItem[];
}

export interface ExcelPreviewRow {
  message_id: string;
  semana: string;
  postergado_por_proyecto: string;
  usuario: string;
  correo: string;
  asunto: string;
}

export interface SentBatchRecord {
  batch_id: string;
  created_at: string;
  scheduled_for?: string | null;
  subject: string;
  recipients: string[];
  cc_recipients: string[];
  rows_count: number;
  filename: string;
  status: string;
  rows: ExcelPreviewRow[];
}

export interface WeekOption {
  isoWeek: string;       // e.g. "2026-W44"
  weekNumber: number;    // e.g. 44
  year: number;          // e.g. 2026
  startDate: string;     // YYYY-MM-DD (Monday)
  endDate: string;       // YYYY-MM-DD (Friday)
  label: string;         // e.g. "Semana 44 · 26 oct – 30 oct 2026 (Esta semana)"
  shortRange: string;    // e.g. "26 oct – 30 oct"
}
