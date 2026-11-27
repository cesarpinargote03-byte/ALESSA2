import { CommonModule, DatePipe, registerLocaleData } from '@angular/common';
import { HttpClient } from '@angular/common/http';
import { Component, ElementRef, HostListener, inject, OnInit, ViewChild } from '@angular/core';
import { FormsModule } from '@angular/forms';
import { firstValueFrom } from 'rxjs';
import localeEs from '@angular/common/locales/es';
import { environment } from '../../environments/environment';

registerLocaleData(localeEs);

type PlanningStageTab = 'planificacion' | 'caida' | 'desarrollo' | 'produccion';

interface StageHistory {
  planificacion_at?: string | null;
  caida_at?: string | null;
  desarrollo_at?: string | null;
  produccion_at?: string | null;
}

interface MailItem {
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

interface ExcelPreviewRow {
  message_id: string;
  semana: string;
  postergado_por_proyecto: string;
  usuario: string;
  correo: string;
  asunto: string;
}

interface SentBatchRecord {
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

interface WeekOption {
  isoWeek: string;       // e.g. "2026-W44"
  weekNumber: number;    // e.g. 44
  year: number;          // e.g. 2026
  startDate: string;     // YYYY-MM-DD (Monday)
  endDate: string;       // YYYY-MM-DD (Friday)
  label: string;         // e.g. "Semana 44 · 26 oct – 30 oct 2026 (Esta semana)"
  shortRange: string;    // e.g. "26 oct – 30 oct"
}

type WorkspaceView = 'overview' | 'inbox' | 'planning' | 'batches' | 'settings';

const SAMPLE_MESSAGES: MailItem[] = [
  {
    id: 'demo-1',
    subject: 'Solicitud de revisión presupuestaria — sede norte',
    remitente_email: 'mariana.rojas@institucion.cl',
    categoria: 'Presupuesto',
    ano_fiscal: 2026,
    carpeta_origen: 'Bandeja de entrada',
    received_at: '2026-10-24T08:42:00-05:00',
  },
  {
    id: 'demo-2',
    subject: 'Actualización de antecedentes para convenio',
    remitente_email: 'pablo.munoz@institucion.cl',
    categoria: 'Convenios',
    ano_fiscal: 2026,
    carpeta_origen: 'Bandeja de entrada',
    received_at: '2026-10-24T08:16:00-05:00',
  },
  {
    id: 'demo-3',
    subject: 'Consulta sobre disponibilidad de fondos',
    remitente_email: 'camila.soto@institucion.cl',
    categoria: 'Finanzas',
    ano_fiscal: 2026,
    carpeta_origen: 'Solicitudes',
    received_at: '2026-10-23T16:35:00-05:00',
  },
  {
    id: 'demo-4',
    subject: 'Documentación complementaria proyecto regional',
    remitente_email: 'diego.fuentes@institucion.cl',
    categoria: 'Proyectos',
    ano_fiscal: 2026,
    carpeta_origen: 'Solicitudes',
    received_at: '2026-10-23T14:08:00-05:00',
  },
  {
    id: 'demo-5',
    subject: 'Re: Plan anual de adquisiciones',
    remitente_email: 'valentina.perez@institucion.cl',
    categoria: 'Adquisiciones',
    ano_fiscal: 2026,
    carpeta_origen: 'Bandeja de entrada',
    received_at: '2026-10-22T11:22:00-05:00',
  },
  {
    id: 'demo-6',
    subject: 'Solicitud de ajuste de cronograma',
    remitente_email: 'francisco.vera@institucion.cl',
    categoria: 'Planificación',
    ano_fiscal: 2025,
    carpeta_origen: 'Archivo',
    received_at: '2026-10-21T09:12:00-05:00',
  },
  {
    id: 'demo-7',
    subject: 'Informe de avance del segundo trimestre',
    remitente_email: 'sofia.contreras@institucion.cl',
    categoria: 'Informes',
    ano_fiscal: 2025,
    carpeta_origen: 'Bandeja de entrada',
    received_at: '2026-10-20T15:49:00-05:00',
  },
  {
    id: 'demo-8',
    subject: 'Solicitud de certificación presupuestaria',
    remitente_email: 'andres.silva@institucion.cl',
    categoria: 'Presupuesto',
    ano_fiscal: 2025,
    carpeta_origen: 'Solicitudes',
    received_at: '2026-10-20T10:03:00-05:00',
  },
  {
    id: 'demo-9',
    subject: 'Antecedentes para cierre de convenio',
    remitente_email: 'paula.torres@institucion.cl',
    categoria: 'Convenios',
    ano_fiscal: 2025,
    carpeta_origen: 'Archivo',
    received_at: '2026-10-19T13:28:00-05:00',
  },
];

const SHORT_MONTHS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

@Component({
  selector: 'app-home',
  templateUrl: 'home.page.html',
  styleUrls: ['home.page.scss'],
  imports: [CommonModule, DatePipe, FormsModule],
})
export class HomePage implements OnInit {
  activeView: WorkspaceView = 'inbox';
  messages: MailItem[] = environment.demoMode ? [...SAMPLE_MESSAGES] : [];
  authenticated = false;
  connectedEmail = '';
  usingDemoData = environment.demoMode;
  loading = false;
  syncing = false;
  errorMessage = '';
  successMessage = '';
  searchText = '';
  selectedCategory = '';
  selectedYear = '';
  selectedFolder = '';
  currentPage = 1;
  pageSize = 15;
  selectedMessage: MailItem | null = null;
  plannerMessage: MailItem | null = null;
  plannerWeek = '';
  plannerStart = '';
  plannerEnd = '';
  plannerTimezone = 'America/Guayaquil';
  plannerPostergado = 'No';
  plannerIsPostponed = false;
  plannerNotifyUser = true;
  plannerRecipientName = '';
  plannerNotifyRecipient = '';
  plannerNotifySubject = '';
  plannerNotifyBody = '';
  plannerScheduleEnabled = false;
  plannerScheduledAt = '';
  planningBusy = false;
  availableWeeks: WeekOption[] = [];
  readonly maxPerWeek = 4;

  selectedPlanningWeek = '';
  selectedStageTab: PlanningStageTab = 'planificacion';
  selectedPlanningIds = new Set<string>();
  excelTargetStage: PlanningStageTab | '' = '';
  stageTransitionBusy = false;
  excelPreviewOpen = false;
  excelPreviewRows: ExcelPreviewRow[] = [];
  excelRecipientsText = '';
  excelCcText = '';
  excelSubject = '';
  excelIntroText =
    'Estimados usuarios,\nAdjunto encontrarán el cuadro de planificación semanal de solicitudes registradas en Helpdesk.';
  excelFilename = 'Planificacion_Helpdesk.xlsx';
  excelScheduleEnabled = false;
  excelScheduledAt = '';
  excelSendingBusy = false;
  batchActionBusyId: string | null = null;
  sentBatches: SentBatchRecord[] = [];
  darkMode = false;
  groupByThread = true;
  groupedMessages: MailItem[] = [];

  private readonly apiUrl = environment.apiUrl;
  private readonly localPlansKeyPrefix = 'umbral_planned_messages_v1';
  private static readonly REPLY_PREFIX_RE =
    /^(?:\s*(?:re|rv|fw|fwd|res|enc|tr|aw|wg)\s*(?:\[\d+\])?\s*:\s*)+/i;

  @ViewChild('searchInput') private searchInput?: ElementRef<HTMLInputElement>;

  private readonly http = inject(HttpClient);

  constructor() {
    this.availableWeeks = this.buildUpcomingWeeks(20);
    this.rebuildGroupedMessages();
  }

  private getScopedPlansKey(): string | null {
    const email = (this.connectedEmail || '').trim().toLocaleLowerCase('es');
    if (email) {
      return `${this.localPlansKeyPrefix}:${email}`;
    }
    if (environment.demoMode) {
      return `${this.localPlansKeyPrefix}:demo`;
    }
    return null;
  }

  private clearLocalPlansStorage(): void {
    try {
      const keysToRemove: string[] = [];
      for (let i = 0; i < localStorage.length; i++) {
        const key = localStorage.key(i);
        if (key && (key === this.localPlansKeyPrefix || key.startsWith(`${this.localPlansKeyPrefix}:`))) {
          keysToRemove.push(key);
        }
      }
      for (const key of keysToRemove) {
        localStorage.removeItem(key);
      }
    } catch {
      // ignore storage errors
    }
  }

  async ngOnInit(): Promise<void> {
    if (environment.demoMode) {
      this.restoreLocalPlans();
      this.rebuildGroupedMessages();
    }
    try {
      const status = await firstValueFrom(
        this.http.get<{ authenticated: boolean }>(`${this.apiUrl}/auth/status`, {
          withCredentials: true,
        }),
      );
      this.authenticated = status.authenticated;
      if (this.authenticated) {
        await this.loadConnectedUser();
        await this.loadMessages();
        if (!this.messages.length) {
          await this.syncInbox();
        }
      } else if (!environment.demoMode) {
        this.clearLocalPlansStorage();
        this.messages = [];
        this.rebuildGroupedMessages();
        this.usingDemoData = false;
      }
    } catch {
      if (!environment.demoMode) {
        this.messages = [];
        this.rebuildGroupedMessages();
        this.errorMessage = 'No se pudo conectar con el servidor. Comprueba que el backend esté activo.';
      }
    }
  }

  @HostListener('window:keydown', ['$event'])
  handleKeyboardShortcut(event: KeyboardEvent): void {
    if ((event.ctrlKey || event.metaKey) && event.key.toLocaleLowerCase() === 'k') {
      event.preventDefault();
      this.searchInput?.nativeElement.focus();
    }
  }

  get displayMessages(): MailItem[] {
    return this.groupByThread ? this.groupedMessages : this.messages;
  }

  get collapsedRepliesCount(): number {
    return Math.max(0, this.messages.length - this.groupedMessages.length);
  }

  toggleGroupByThread(): void {
    this.groupByThread = !this.groupByThread;
    this.currentPage = 1;
  }

  get filteredMessages(): MailItem[] {
    const rawSearch = this.searchText.trim().toLocaleLowerCase('es');
    const cleanSearch = rawSearch
      ? this.cleanConversationTopic(this.searchText).toLocaleLowerCase('es')
      : '';
    return this.displayMessages.filter((message) => {
      const subjLower = message.subject.toLocaleLowerCase('es');
      const topicLower = (message.conversation_topic ?? '').toLocaleLowerCase('es');
      const matchesSearch =
        !rawSearch ||
        subjLower.includes(rawSearch) ||
        (!!cleanSearch && subjLower.includes(cleanSearch)) ||
        topicLower.includes(rawSearch) ||
        (!!cleanSearch && topicLower.includes(cleanSearch)) ||
        message.remitente_email.toLocaleLowerCase('es').includes(rawSearch) ||
        (message.remitente_nombre ?? '').toLocaleLowerCase('es').includes(rawSearch) ||
        (message.thread_messages ?? []).some((m) => {
          const mSubj = (m.subject ?? '').toLocaleLowerCase('es');
          return (
            mSubj.includes(rawSearch) ||
            (!!cleanSearch && mSubj.includes(cleanSearch)) ||
            m.remitente_email.toLocaleLowerCase('es').includes(rawSearch) ||
            (m.remitente_nombre ?? '').toLocaleLowerCase('es').includes(rawSearch)
          );
        });
      const matchesCategory =
        !this.selectedCategory ||
        message.categoria === this.selectedCategory ||
        (message.categorias ?? []).includes(this.selectedCategory);
      const matchesYear =
        !this.selectedYear ||
        String(message.ano_fiscal) === this.selectedYear ||
        (message.thread_messages ?? []).some((m) => String(m.ano_fiscal) === this.selectedYear);
      const matchesFolder =
        !this.selectedFolder ||
        message.carpeta_origen === this.selectedFolder ||
        (message.thread_messages ?? []).some((m) => m.carpeta_origen === this.selectedFolder);
      return matchesSearch && matchesCategory && matchesYear && matchesFolder;
    });
  }

  get plannedMessages(): MailItem[] {
    return this.groupedMessages
      .filter((m) => !!m.semana_planificada_inicio)
      .sort((a, b) => (a.semana_planificada_inicio ?? '').localeCompare(b.semana_planificada_inicio ?? ''));
  }

  isFallenWeekItem(item: MailItem): boolean {
    const stage = item.etapa || 'planificacion';
    if (stage === 'desarrollo' || stage === 'produccion') {
      return false;
    }
    if (stage === 'caida' || item.es_semana_caida === true) {
      return true;
    }
    if (item.semana_iso === 'POSTERGADO' || item.estado_planificacion === 'Postergado') {
      return false;
    }
    const todayIso = this.toIsoDateString(new Date());
    if (item.semana_planificada_fin && item.semana_planificada_fin.length >= 10) {
      if (item.semana_planificada_fin.slice(0, 10) < todayIso) {
        return true;
      }
    }
    const currentIsoWeek = this.availableWeeks[0]?.isoWeek;
    if (currentIsoWeek && item.semana_iso && /^\d{4}-W\d{2}$/i.test(item.semana_iso)) {
      if (item.semana_iso.toUpperCase() < currentIsoWeek.toUpperCase()) {
        return true;
      }
    }
    return false;
  }

  get stagePlanificacionMessages(): MailItem[] {
    return this.plannedMessages.filter((m) => {
      const stage = m.etapa || 'planificacion';
      return stage === 'planificacion' && !this.isFallenWeekItem(m);
    });
  }

  get stageCaidaMessages(): MailItem[] {
    return this.plannedMessages.filter((m) => this.isFallenWeekItem(m));
  }

  get stageDesarrolloMessages(): MailItem[] {
    return this.plannedMessages.filter((m) => m.etapa === 'desarrollo');
  }

  get stageProduccionMessages(): MailItem[] {
    return this.plannedMessages.filter((m) => m.etapa === 'produccion');
  }

  get currentStageMessages(): MailItem[] {
    switch (this.selectedStageTab) {
      case 'caida':
        return this.stageCaidaMessages;
      case 'desarrollo':
        return this.stageDesarrolloMessages;
      case 'produccion':
        return this.stageProduccionMessages;
      case 'planificacion':
      default:
        return this.stagePlanificacionMessages;
    }
  }

  get filteredPlannedMessages(): MailItem[] {
    const base = this.currentStageMessages;
    if (!this.selectedPlanningWeek) {
      return base;
    }
    return base.filter((m) => m.semana_iso === this.selectedPlanningWeek);
  }

  get eligibleStageMessages(): MailItem[] {
    const visible = this.filteredPlannedMessages;
    const checked = visible.filter((m) => this.selectedPlanningIds.has(m.id));
    return checked.length > 0 ? checked : visible;
  }

  get selectedVisibleCount(): number {
    return this.filteredPlannedMessages.filter((m) => this.selectedPlanningIds.has(m.id)).length;
  }

  get allVisiblePlanningSelected(): boolean {
    const visible = this.filteredPlannedMessages;
    return visible.length > 0 && visible.every((m) => this.selectedPlanningIds.has(m.id));
  }

  isPlanningItemSelected(messageId: string): boolean {
    return this.selectedPlanningIds.has(messageId);
  }

  togglePlanningItemSelection(messageId: string, event?: Event): void {
    if (event) {
      event.stopPropagation();
    }
    if (this.selectedPlanningIds.has(messageId)) {
      this.selectedPlanningIds.delete(messageId);
    } else {
      this.selectedPlanningIds.add(messageId);
    }
  }

  toggleSelectAllVisiblePlanning(event?: Event): void {
    if (event) {
      event.stopPropagation();
    }
    const visible = this.filteredPlannedMessages;
    if (this.allVisiblePlanningSelected) {
      for (const item of visible) {
        this.selectedPlanningIds.delete(item.id);
      }
    } else {
      for (const item of visible) {
        this.selectedPlanningIds.add(item.id);
      }
    }
  }

  get plannedWeeksSummary(): { isoWeek: string; label: string; count: number; isPostponed?: boolean }[] {
    const counts = new Map<string, { label: string; count: number; isPostponed?: boolean }>();
    for (const msg of this.currentStageMessages) {
      const iso = msg.semana_iso || 'Sin semana';
      const isPostponed = iso === 'POSTERGADO' || msg.estado_planificacion === 'Postergado';
      const existing = counts.get(iso);
      if (existing) {
        existing.count += 1;
      } else {
        counts.set(iso, {
          label: isPostponed ? '⏸ Postergados (Sin semana fija)' : this.formatPlanBadge(msg),
          count: 1,
          isPostponed,
        });
      }
    }
    return Array.from(counts.entries()).map(([isoWeek, info]) => ({
      isoWeek,
      label: info.label,
      count: info.count,
      isPostponed: info.isPostponed,
    }));
  }

  getWeekCount(isoWeek: string, excludeMessageId?: string): number {
    if (!isoWeek || isoWeek === 'POSTERGADO') {
      return 0;
    }
    return this.plannedMessages.filter(
      (m) =>
        m.semana_iso === isoWeek &&
        m.id !== excludeMessageId &&
        m.etapa !== 'desarrollo' &&
        m.etapa !== 'produccion',
    ).length;
  }

  formatWeekOptionLabel(wk: WeekOption): string {
    const count = this.getWeekCount(wk.isoWeek, this.plannerMessage?.id);
    const status = count >= this.maxPerWeek ? `LLENA (${count}/${this.maxPerWeek})` : `${count}/${this.maxPerWeek} cupos`;
    return `${wk.label} · [${status}]`;
  }

  get pageMessages(): MailItem[] {
    const start = (this.currentPage - 1) * this.pageSize;
    return this.filteredMessages.slice(start, start + this.pageSize);
  }

  get totalPages(): number {
    return Math.max(1, Math.ceil(this.filteredMessages.length / this.pageSize));
  }

  get categories(): string[] {
    const allCats: string[] = [];
    for (const message of this.messages) {
      if (message.categorias?.length) {
        allCats.push(...message.categorias);
      } else if (message.categoria) {
        allCats.push(message.categoria);
      }
    }
    return [...new Set(allCats.filter((value): value is string => !!value))].sort((a, b) =>
      a.localeCompare(b, 'es'),
    );
  }

  get years(): number[] {
    return [...new Set(this.messages.map((message) => message.ano_fiscal).filter((value): value is number => value !== null))]
      .sort((a, b) => b - a);
  }

  get folders(): string[] {
    return [...new Set(this.messages.map((message) => message.carpeta_origen))].sort((a, b) =>
      a.localeCompare(b, 'es'),
    );
  }

  get startItem(): number {
    return this.filteredMessages.length ? (this.currentPage - 1) * this.pageSize + 1 : 0;
  }

  get endItem(): number {
    return Math.min(this.currentPage * this.pageSize, this.filteredMessages.length);
  }

  get unreadCount(): number {
    return this.messages.length ? Math.min(4, Math.ceil(this.messages.length / 3)) : 0;
  }

  get failureCount(): number {
    return this.displayMessages.filter((m) => this.getMessageSemanticStatus(m) === 'failure').length;
  }

  get successCount(): number {
    return this.displayMessages.filter((m) => this.getMessageSemanticStatus(m) === 'success').length;
  }

  getMessageSemanticStatus(message: MailItem): 'failure' | 'success' | 'neutral' {
    const subj = (message.subject || '').toLocaleLowerCase('es');
    if (
      subj.includes('failure') ||
      subj.includes('fallo') ||
      subj.includes('error') ||
      subj.includes('caída') ||
      subj.includes('caida') ||
      subj.includes('cierre inesperado') ||
      subj.includes('critical') ||
      subj.includes('down')
    ) {
      return 'failure';
    }
    if (
      subj.includes('success') ||
      subj.includes('restablecido') ||
      subj.includes('recovered') ||
      subj.includes('resuelto')
    ) {
      return 'success';
    }
    return 'neutral';
  }

  toggleDarkMode(): void {
    this.darkMode = !this.darkMode;
    document.body.classList.toggle('dark', this.darkMode);
  }

  setView(view: WorkspaceView): void {
    this.activeView = view;
    this.errorMessage = '';
    this.successMessage = '';
    if (view === 'batches' && this.authenticated) {
      void this.loadSentBatches();
    }
  }

  resetFilters(): void {
    this.searchText = '';
    this.selectedCategory = '';
    this.selectedYear = '';
    this.selectedFolder = '';
    this.currentPage = 1;
  }

  changePage(page: number): void {
    if (page >= 1 && page <= this.totalPages) {
      this.currentPage = page;
    }
  }

  async syncInbox(): Promise<void> {
    this.errorMessage = '';
    this.successMessage = '';
    if (!this.authenticated) {
      this.errorMessage = 'Conecta tu cuenta Microsoft para sincronizar la bandeja real.';
      return;
    }

    this.syncing = true;
    try {
      const syncResult = await firstValueFrom(
        this.http.post<{ count: number; messages: MailItem[] }>(
          `${this.apiUrl}/outlook/sync?limit=100000`,
          {},
          { withCredentials: true },
        ),
      );
      this.messages = syncResult.messages ?? [];
      this.restoreLocalPlans();
      this.rebuildGroupedMessages();
      this.usingDemoData = false;
      this.currentPage = 1;
      this.successMessage = `Bandejas sincronizadas (${this.groupedMessages.length} hilos / ${this.messages.length} correos en ${this.folders.length} carpetas).`;
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(error, 'No se pudo sincronizar Outlook.');
    } finally {
      this.syncing = false;
    }
  }

  async startLogin(): Promise<void> {
    this.errorMessage = '';
    this.successMessage = '';
    try {
      const loginResp = await firstValueFrom(
        this.http.post<{ authenticated: boolean; email?: string }>(
          `${this.apiUrl}/auth/login-local`,
          {},
          { withCredentials: true },
        ),
      );
      this.authenticated = true;
      this.connectedEmail = loginResp.email ?? '';
      if (!this.connectedEmail) {
        await this.loadConnectedUser();
      }
      await this.syncInbox();
      if (this.connectedEmail) {
        this.successMessage = `Conectado a Outlook como ${this.connectedEmail} (${this.messages.length} correos sincronizados).`;
      }
    } catch {
      window.location.assign(`${this.apiUrl}/auth/login`);
    }
  }

  async logout(): Promise<void> {
    this.errorMessage = '';
    this.successMessage = '';
    try {
      await firstValueFrom(
        this.http.post(`${this.apiUrl}/auth/logout`, {}, { withCredentials: true }),
      );
    } catch {
      // proceed with client cleanup even if backend session already expired
    }
    this.clearLocalPlansStorage();
    this.authenticated = false;
    this.connectedEmail = '';
    this.messages = [];
    this.rebuildGroupedMessages();
    this.sentBatches = [];
    this.excelPreviewRows = [];
    this.successMessage = 'Sesión cerrada y caché local limpiada correctamente.';
  }

  private async loadConnectedUser(): Promise<void> {
    try {
      const me = await firstValueFrom(
        this.http.get<{ email: string }>(`${this.apiUrl}/auth/me`, {
          withCredentials: true,
        }),
      );
      this.connectedEmail = me.email ?? '';
      if (this.messages.length) {
        this.rebuildGroupedMessages();
      }
    } catch {
      // ignore if /auth/me fails
    }
  }

  selectThreadMessage(tmsg: MailItem): void {
    if (!this.selectedMessage) {
      return;
    }
    const updated: MailItem = {
      ...this.selectedMessage,
      id: tmsg.id,
      remitente_email: tmsg.remitente_email,
      remitente_nombre: tmsg.remitente_nombre,
      received_at: tmsg.received_at,
      carpeta_origen: tmsg.carpeta_origen,
    };
    this.selectedMessage = updated;
    this.groupedMessages = this.groupedMessages.map((m) =>
      m.conversation_topic === updated.conversation_topic && m.ano_fiscal === updated.ano_fiscal
        ? updated
        : m,
    );
  }

  openPlanner(message: MailItem, event: Event, forcePostponed = false): void {
    event.stopPropagation();
    this.selectedMessage = null;
    this.plannerMessage = message;
    this.plannerPostergado = message.postergado_por_proyecto || 'No';
    this.errorMessage = '';

    const alreadyPostponed =
      forcePostponed ||
      message.semana_iso === 'POSTERGADO' ||
      message.estado_planificacion === 'Postergado';

    this.plannerNotifyRecipient = message.remitente_email || '';
    this.plannerRecipientName =
      message.remitente_nombre?.trim() ||
      this.deriveNameFromEmail(this.plannerNotifyRecipient);
    this.plannerNotifySubject = `Actualización de su solicitud: ${message.subject} - Helpdesk`;
    this.plannerScheduleEnabled = false;
    this.plannerScheduledAt = this.buildPresetDateTime('nextMonday8am');

    if (alreadyPostponed) {
      this.setPlannerMode('postponed');
      return;
    }

    this.plannerIsPostponed = false;
    this.plannerNotifyUser = false;
    let defaultWeek = message.semana_iso && message.semana_iso !== 'POSTERGADO' ? message.semana_iso : '';
    if (!defaultWeek) {
      const firstAvailable = this.availableWeeks.find(
        (wk) => this.getWeekCount(wk.isoWeek, message.id) < this.maxPerWeek,
      );
      defaultWeek = firstAvailable?.isoWeek || this.availableWeeks[0]?.isoWeek || '';
    }
    this.onWeekChange(defaultWeek);
    this.refreshDefaultNotifyBody();
  }

  setPlannerMode(mode: 'week' | 'postponed'): void {
    if (!this.plannerMessage) {
      return;
    }
    if (mode === 'postponed') {
      this.plannerIsPostponed = true;
      this.plannerWeek = 'POSTERGADO';
      this.plannerStart = '';
      this.plannerEnd = '';
      if (!this.plannerPostergado || this.plannerPostergado === 'No') {
        this.plannerPostergado = 'Prioridad de proyecto en curso';
      }
      this.plannerNotifyUser = true;
      this.refreshDefaultNotifyBody();
    } else {
      this.plannerIsPostponed = false;
      const firstAvailable = this.availableWeeks.find(
        (wk) => this.getWeekCount(wk.isoWeek, this.plannerMessage?.id) < this.maxPerWeek,
      );
      const nextWeek =
        (this.plannerMessage.semana_iso && this.plannerMessage.semana_iso !== 'POSTERGADO'
          ? this.plannerMessage.semana_iso
          : '') ||
        firstAvailable?.isoWeek ||
        this.availableWeeks[0]?.isoWeek ||
        '';
      this.onWeekChange(nextWeek);
      this.refreshDefaultNotifyBody();
    }
  }

  deriveNameFromEmail(email: string): string {
    const localPart = (email || '').split('@')[0].trim();
    if (!localPart) {
      return '';
    }
    return localPart
      .split(/[._-]+/)
      .filter(Boolean)
      .map((word) => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
      .join(' ');
  }

  onRecipientEmailChange(newEmail: string): void {
    this.plannerNotifyRecipient = newEmail;
    if (newEmail && newEmail.includes('@')) {
      const derived = this.deriveNameFromEmail(newEmail);
      if (derived) {
        this.plannerRecipientName = derived;
      }
    }
    this.refreshDefaultNotifyBody();
  }

  onRecipientNameChange(newName: string): void {
    this.plannerRecipientName = newName;
    this.refreshDefaultNotifyBody();
  }

  refreshDefaultNotifyBody(): void {
    if (!this.plannerMessage) {
      return;
    }
    const userName =
      this.plannerRecipientName?.trim() ||
      this.deriveNameFromEmail(this.plannerNotifyRecipient) ||
      this.plannerMessage.remitente_nombre?.trim() ||
      this.plannerMessage.remitente_email.split('@')[0].replace(/[._]/g, ' ');
    if (this.plannerIsPostponed || this.plannerWeek === 'POSTERGADO') {
      this.plannerNotifyBody =
        `Estimado(a) ${userName},\n` +
        `Le compartimos el estado actualizado de su requerimiento en Helpdesk. Apenas se habilite la siguiente ventana disponible, le notificaremos la semana asignada para su atención.`;
    } else {
      const weekNum = this.extractWeekNumber(this.plannerWeek) || this.plannerWeek;
      const range =
        this.plannerStart && this.plannerEnd
          ? `${this.formatShortDate(this.plannerStart)} al ${this.formatShortDate(this.plannerEnd)}`
          : '';
      this.plannerNotifyBody =
        `Estimado(a) ${userName},\n` +
        `Le informamos que su requerimiento ha sido programado para atención en la Semana ${weekNum} (${range}).`;
    }
  }

  onWeekChange(isoWeekValue: string): void {
    if (isoWeekValue === 'POSTERGADO') {
      this.setPlannerMode('postponed');
      return;
    }
    this.plannerIsPostponed = false;
    this.plannerWeek = isoWeekValue;
    const preset = this.availableWeeks.find((w) => w.isoWeek === isoWeekValue);
    if (preset) {
      this.plannerStart = preset.startDate;
      this.plannerEnd = preset.endDate;
      this.refreshDefaultNotifyBody();
      return;
    }
    const computed = this.computeWeekRangeFromIso(isoWeekValue);
    if (computed) {
      this.plannerStart = computed.startDate;
      this.plannerEnd = computed.endDate;
      this.refreshDefaultNotifyBody();
    }
  }

  formatPlanBadge(message: MailItem): string {
    if (!message.semana_planificada_inicio) {
      return '';
    }
    if (
      message.semana_iso === 'POSTERGADO' ||
      message.semana_planificada_inicio === 'POSTERGADO' ||
      message.estado_planificacion === 'Postergado'
    ) {
      return 'POSTERGADO';
    }
    const start = this.formatShortDate(message.semana_planificada_inicio);
    const end = message.semana_planificada_fin ? this.formatShortDate(message.semana_planificada_fin) : '';
    const weekLabel = message.semana_numero ? `Sem. ${message.semana_numero}` : 'Planificado';
    return end ? `${weekLabel} · ${start} – ${end}` : `${weekLabel} · ${start}`;
  }

  formatShortDate(isoDate: string): string {
    const parts = isoDate.slice(0, 10).split('-').map(Number);
    if (parts.length !== 3 || parts.some(isNaN)) {
      return isoDate;
    }
    const [, month, day] = parts;
    return `${day} ${SHORT_MONTHS[(month - 1) % 12]}`;
  }

  async savePlan(notifyMode: 'none' | 'display' | 'send' = 'none'): Promise<void> {
    if (!this.plannerMessage) {
      return;
    }
    if (!this.authenticated) {
      this.errorMessage = 'Conecta tu cuenta de Outlook antes de planificar.';
      return;
    }

    const updatedEmail =
      (this.plannerNotifyRecipient || this.plannerMessage.remitente_email).trim() ||
      this.plannerMessage.remitente_email;
    const updatedName =
      (this.plannerRecipientName || '').trim() ||
      this.deriveNameFromEmail(updatedEmail) ||
      this.plannerMessage.remitente_nombre ||
      '';

    // Path 1: Marked as POSTERGADO
    if (this.plannerIsPostponed || this.plannerWeek === 'POSTERGADO') {
      const shouldNotify = notifyMode !== 'none' && this.plannerNotifyUser;
      const effectiveMode: 'display' | 'send' = notifyMode === 'send' ? 'send' : 'display';
      const motivo = (this.plannerPostergado || 'Prioridad de proyecto en curso').trim() || 'Prioridad de proyecto en curso';
      const scheduledIso =
        shouldNotify && this.plannerScheduleEnabled && this.plannerScheduledAt
          ? this.plannerScheduledAt
          : null;

      this.planningBusy = true;
      this.errorMessage = '';
      try {
        const resp = await firstValueFrom(
          this.http.post<{
            message_id: string;
            notification_status: string;
            postergado_por_proyecto: string;
          }>(
            `${this.apiUrl}/planificacion/postergar`,
            {
              message_id: this.plannerMessage.id,
              subject: this.plannerMessage.subject,
              recipient_email: updatedEmail,
              recipient_name: updatedName,
              motivo_proyecto: motivo,
              notify_user: shouldNotify,
              notify_mode: effectiveMode,
              notify_subject: this.plannerNotifySubject,
              notify_body: this.plannerNotifyBody,
              scheduled_at: scheduledIso,
            },
            { withCredentials: true },
          ),
        );

        this.applyPlanToMessage(this.plannerMessage.id, {
          remitente_email: updatedEmail,
          remitente_nombre: updatedName,
          semana_planificada_inicio: 'POSTERGADO',
          semana_planificada_fin: '',
          semana_iso: 'POSTERGADO',
          semana_numero: undefined,
          estado_planificacion: 'Postergado',
          outlook_event_id: 'postponed',
          postergado_por_proyecto: motivo,
        });

        if (shouldNotify && resp.notification_status === 'scheduled') {
          this.successMessage = `Solicitud POSTERGADA (${updatedName}). Aviso programado en Outlook para ${this.formatScheduledLabel(scheduledIso || '')} a ${updatedEmail}.`;
        } else if (shouldNotify && resp.notification_status === 'draft_scheduled') {
          this.successMessage = `Solicitud POSTERGADA (${updatedName}). Borrador abierto con entrega programada (${this.formatScheduledLabel(scheduledIso || '')}).`;
        } else if (shouldNotify && resp.notification_status === 'sent') {
          this.successMessage = `Solicitud marcada como POSTERGADA (${updatedName}) y notificación enviada por Outlook a ${updatedEmail}.`;
        } else if (shouldNotify && resp.notification_status === 'draft_opened') {
          this.successMessage = `Solicitud marcada como POSTERGADA (${updatedName}). Se abrió el correo de aviso en Outlook para ${updatedEmail}.`;
        } else {
          this.successMessage = `Solicitud marcada como POSTERGADA para ${updatedName} (${updatedEmail}).`;
        }
        this.plannerMessage = null;
      } catch (error: unknown) {
        this.errorMessage = this.getApiError(error, 'No se pudo actualizar el estado a Postergado.');
      } finally {
        this.planningBusy = false;
      }
      return;
    }

    // Path 2: Assigned to a specific ISO week
    if (!this.plannerStart || !this.plannerEnd) {
      this.errorMessage = 'Selecciona una semana para planificar la solicitud.';
      return;
    }
    if (this.plannerEnd < this.plannerStart) {
      this.errorMessage = 'La fecha de término debe ser posterior al inicio.';
      return;
    }

    const currentInWeek = this.getWeekCount(this.plannerWeek, this.plannerMessage.id);
    if (currentInWeek >= this.maxPerWeek) {
      const weekNum = this.extractWeekNumber(this.plannerWeek) || this.plannerWeek;
      this.errorMessage = `La Semana ${weekNum} ya tiene el máximo de ${this.maxPerWeek} solicitudes planificadas. Elige otra semana o márcala como Postergado.`;
      return;
    }

    this.planningBusy = true;
    this.errorMessage = '';
    try {
      const response = await firstValueFrom(
        this.http.post<{
          message_id: string;
          event_id: string;
          status: string;
          start_date?: string;
          end_date?: string;
          semana_iso?: string;
          semana_numero?: number;
          postergado_por_proyecto?: string;
        }>(
          `${this.apiUrl}/planificacion/asignar`,
          {
            message_id: this.plannerMessage.id,
            start_date: this.plannerStart,
            end_date: this.plannerEnd,
            time_zone: this.plannerTimezone,
            subject: this.plannerMessage.subject,
            postergado_por_proyecto: this.plannerPostergado || 'No',
          },
          { withCredentials: true },
        ),
      );

      const weekNum = response.semana_numero ?? this.extractWeekNumber(this.plannerWeek);
      const weekIso = response.semana_iso ?? this.plannerWeek;

      this.applyPlanToMessage(this.plannerMessage.id, {
        remitente_email: updatedEmail,
        remitente_nombre: updatedName,
        semana_planificada_inicio: this.plannerStart,
        semana_planificada_fin: this.plannerEnd,
        semana_iso: weekIso,
        semana_numero: weekNum,
        estado_planificacion: 'Planificado',
        outlook_event_id: response.event_id,
        postergado_por_proyecto: (this.plannerPostergado || 'No').trim() || 'No',
      });

      const newCount = this.getWeekCount(weekIso);
      const rangeText = `${this.formatShortDate(this.plannerStart)} – ${this.formatShortDate(this.plannerEnd)}`;
      this.successMessage = `Solicitud planificada en Semana ${weekNum || ''} (${rangeText}) · Cupo semanal: ${newCount}/${this.maxPerWeek}.`;
      this.plannerMessage = null;
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(error, 'No se pudo crear el evento en Outlook.');
    } finally {
      this.planningBusy = false;
    }
  }

  unplanMessage(message: MailItem, event?: Event): void {
    if (event) {
      event.stopPropagation();
    }
    const wasPostponed =
      message.semana_iso === 'POSTERGADO' || message.estado_planificacion === 'Postergado';
    const targetTopic = this.cleanConversationTopic(
      message.subject,
      message.conversation_topic,
    ).toLocaleLowerCase('es');
    const targetTopicNorm = this.normalizeTopicKey(targetTopic);
    const idsToUnplan = new Set<string>([
      message.id,
      ...(message.thread_messages ?? []).map((m) => m.id),
    ]);

    this.messages = this.messages.map((item) => {
      const itemTopicNorm = this.normalizeTopicKey(
        this.cleanConversationTopic(item.subject, item.conversation_topic),
      );
      const matchesTopic =
        !!targetTopicNorm &&
        targetTopicNorm !== '(sin asunto)' &&
        itemTopicNorm === targetTopicNorm;
      if (!idsToUnplan.has(item.id) && !matchesTopic) {
        return item;
      }
      idsToUnplan.add(item.id);
      return {
        ...item,
        semana_planificada_inicio: undefined,
        semana_planificada_fin: undefined,
        semana_iso: undefined,
        semana_numero: undefined,
        estado_planificacion: undefined,
        outlook_event_id: undefined,
        postergado_por_proyecto: undefined,
        etapa: undefined,
        es_semana_caida: undefined,
        historial_etapas: undefined,
        ultimo_lote_notificacion: undefined,
        ultima_notificacion_at: undefined,
      };
    });

    try {
      const storageKey = this.getScopedPlansKey();
      const keysToClean = [
        ...(storageKey ? [storageKey] : []),
        this.localPlansKeyPrefix,
      ];
      for (const key of keysToClean) {
        const storedRaw = localStorage.getItem(key);
        if (storedRaw) {
          const stored: Record<string, Partial<MailItem>> = JSON.parse(storedRaw);
          for (const id of idsToUnplan) {
            delete stored[id];
          }
          for (const [k, val] of Object.entries(stored)) {
            const valTopicNorm = val?.subject
              ? this.normalizeTopicKey(
                  this.cleanConversationTopic(val.subject, val.conversation_topic),
                )
              : '';
            if (valTopicNorm && valTopicNorm === targetTopicNorm) {
              delete stored[k];
            }
          }
          localStorage.setItem(key, JSON.stringify(stored));
        }
      }
    } catch {
      // ignore storage errors
    }

    if (this.plannerMessage && idsToUnplan.has(this.plannerMessage.id)) {
      this.plannerMessage = null;
    }
    if (this.selectedMessage && idsToUnplan.has(this.selectedMessage.id)) {
      this.selectedMessage = {
        ...this.selectedMessage,
        semana_planificada_inicio: undefined,
        semana_planificada_fin: undefined,
        semana_iso: undefined,
        semana_numero: undefined,
        estado_planificacion: undefined,
        outlook_event_id: undefined,
        postergado_por_proyecto: undefined,
        etapa: undefined,
        es_semana_caida: undefined,
        historial_etapas: undefined,
        ultimo_lote_notificacion: undefined,
        ultima_notificacion_at: undefined,
      };
    }

    this.rebuildGroupedMessages();
    firstValueFrom(
      this.http.post(
        `${this.apiUrl}/planificacion/eliminar`,
        { message_id: message.id, subject: message.subject },
        { withCredentials: true },
      ),
    ).catch(() => {
      // ignore if backend is unreachable
    });
    this.successMessage = wasPostponed
      ? '✓ Correo retirado de la postergación correctamente.'
      : '✓ Correo retirado de la semana planificada correctamente.';
  }

  setStageTab(tab: PlanningStageTab): void {
    this.selectedStageTab = tab;
    this.selectedPlanningWeek = '';
    this.selectedPlanningIds.clear();
    this.errorMessage = '';
    this.successMessage = '';
  }

  onPlanningWeekFilterChange(weekIso: string): void {
    this.selectedPlanningWeek = weekIso;
    this.selectedPlanningIds.clear();
  }

  formatStageTimestamp(item: MailItem, stage?: PlanningStageTab): string {
    const target = stage || item.etapa || 'planificacion';
    const raw =
      (target === 'produccion' && item.historial_etapas?.produccion_at) ||
      (target === 'desarrollo' && item.historial_etapas?.desarrollo_at) ||
      item.ultima_notificacion_at ||
      item.historial_etapas?.planificacion_at ||
      '';
    if (!raw) {
      return 'Pendiente de notificación';
    }
    return this.formatScheduledLabel(raw);
  }

  openStageNotificationModal(items: MailItem[], targetStage: PlanningStageTab, event?: Event): void {
    if (event) {
      event.stopPropagation();
    }
    this.errorMessage = '';
    if (!items.length) {
      this.errorMessage = 'No hay solicitudes seleccionadas para notificar el cambio de etapa.';
      return;
    }
    this.excelTargetStage = targetStage;
    const stageBadges: Record<PlanningStageTab, string> = {
      planificacion: 'En Planificación',
      caida: 'Semana Caída / Reprogramación',
      desarrollo: '🛠️ En Desarrollo',
      produccion: '🚀 En Producción',
    };
    const stageBadge = stageBadges[targetStage];

    this.excelPreviewRows = items.map((item) => {
      const userDisplay =
        item.remitente_nombre?.trim() ||
        item.remitente_email.split('@')[0].replace(/[._]/g, ' ');
      return {
        message_id: item.id,
        semana: this.formatPlanBadge(item),
        postergado_por_proyecto:
          targetStage === 'planificacion'
            ? item.postergado_por_proyecto || 'No'
            : `Etapa: ${stageBadge}`,
        usuario: userDisplay,
        correo: item.remitente_email,
        asunto: item.subject,
      };
    });

    const uniqueEmails = [
      ...new Set(
        items
          .map((item) => item.remitente_email.trim())
          .filter((email) => email.includes('@')),
      ),
    ];
    this.excelRecipientsText = uniqueEmails.join('; ');
    if (this.connectedEmail && !this.excelCcText) {
      this.excelCcText = this.connectedEmail;
    }

    const weekTag = this.selectedPlanningWeek
      ? `Semana ${this.extractWeekNumber(this.selectedPlanningWeek) || this.selectedPlanningWeek}`
      : 'Consolidado Semanal';

    if (targetStage === 'desarrollo') {
      this.excelSubject = `Actualización Helpdesk (${weekTag}): Solicitudes en etapa EN DESARROLLO`;
      this.excelIntroText =
        'Estimados usuarios,\nLes informamos que las siguientes solicitudes registradas en Helpdesk se encuentran en la etapa de EN DESARROLLO.';
      this.excelFilename = `Seguimiento_En_Desarrollo_${weekTag.replace(/\s+/g, '_')}.xlsx`;
    } else if (targetStage === 'produccion') {
      this.excelSubject = `Actualización Helpdesk (${weekTag}): Solicitudes puestas EN PRODUCCIÓN`;
      this.excelIntroText =
        'Estimados usuarios,\nLes informamos que las siguientes solicitudes registradas en Helpdesk han sido desplegadas y se encuentran EN PRODUCCIÓN.';
      this.excelFilename = `Seguimiento_En_Produccion_${weekTag.replace(/\s+/g, '_')}.xlsx`;
    } else if (targetStage === 'caida') {
      this.excelSubject = `Actualización Helpdesk (${weekTag}): Solicitudes en Semana Caída / Reprogramación`;
      this.excelIntroText =
        'Estimados usuarios,\nLes compartimos la actualización de las solicitudes pendientes de la semana anterior para su seguimiento.';
      this.excelFilename = `Seguimiento_Semana_Caida_${weekTag.replace(/\s+/g, '_')}.xlsx`;
    } else {
      this.excelSubject = `Planificación Semanal de Solicitudes (${weekTag}) - Helpdesk`;
      this.excelIntroText =
        'Estimados usuarios,\nAdjunto encontrarán el cuadro de planificación semanal de solicitudes registradas en Helpdesk.';
      this.excelFilename = `Planificacion_Helpdesk_${weekTag.replace(/\s+/g, '_')}.xlsx`;
    }

    if (!this.excelScheduledAt) {
      this.excelScheduledAt = this.buildPresetDateTime('nextMonday8am');
    }
    this.excelPreviewOpen = true;
  }

  async quickTransitionStage(
    items: MailItem[],
    targetStage: PlanningStageTab,
    event?: Event,
  ): Promise<void> {
    if (event) {
      event.stopPropagation();
    }
    if (!items.length || this.stageTransitionBusy) {
      return;
    }
    this.stageTransitionBusy = true;
    this.errorMessage = '';
    this.successMessage = '';
    const nowIso = new Date().toISOString().slice(0, 19);
    const stageLabels: Record<PlanningStageTab, string> = {
      planificacion: 'Planificado',
      caida: 'Semana Caída',
      desarrollo: 'En Desarrollo',
      produccion: 'En Producción',
    };
    try {
      await firstValueFrom(
        this.http.post(
          `${this.apiUrl}/planificacion/cambiar-etapa`,
          {
            message_ids: items.map((i) => i.id),
            items: items.map((i) => ({
              message_id: i.id,
              subject: i.subject,
              semana: this.formatPlanBadge(i),
              semana_iso: i.semana_iso || '',
              semana_planificada_inicio: i.semana_planificada_inicio || '',
              semana_planificada_fin: i.semana_planificada_fin || '',
              usuario: i.remitente_nombre || '',
              correo: i.remitente_email || '',
              postergado_por_proyecto: i.postergado_por_proyecto || 'No',
            })),
            nueva_etapa: targetStage,
            notify_users: false,
          },
          { withCredentials: true },
        ),
      );
      for (const item of items) {
        const prevHist = item.historial_etapas ?? {};
        const patch: Partial<MailItem> = {
          etapa: targetStage,
          es_semana_caida: targetStage === 'caida',
          estado_planificacion: stageLabels[targetStage],
          historial_etapas: {
            ...prevHist,
            ...(targetStage === 'desarrollo' ? { desarrollo_at: nowIso } : {}),
            ...(targetStage === 'produccion' ? { produccion_at: nowIso } : {}),
            ...(targetStage === 'caida' ? { caida_at: nowIso } : {}),
          },
        };
        this.applyPlanToMessage(item.id, patch);
        this.selectedPlanningIds.delete(item.id);
        if (this.selectedMessage && this.selectedMessage.id === item.id) {
          this.selectedMessage = { ...this.selectedMessage, ...patch };
        }
      }
      this.successMessage = `✓ ${items.length} solicitud(es) cambiada(s) a estado "${stageLabels[targetStage]}" (sin envío de correo obligatorio). Puedes ir a la pestaña "${stageLabels[targetStage]}" para filtrar por semana y enviar el correo cuando gustes.`;
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(error, 'No se pudo cambiar la etapa de la solicitud.');
    } finally {
      this.stageTransitionBusy = false;
    }
  }

  async rolloverFallenToCurrentWeek(items: MailItem[], event?: Event): Promise<void> {
    if (event) {
      event.stopPropagation();
    }
    const currentWk = this.availableWeeks[0];
    if (!currentWk || !items.length || this.stageTransitionBusy) {
      return;
    }
    this.stageTransitionBusy = true;
    this.errorMessage = '';
    this.successMessage = '';
    const nowIso = new Date().toISOString().slice(0, 19);
    try {
      await firstValueFrom(
        this.http.post(
          `${this.apiUrl}/planificacion/cambiar-etapa`,
          {
            message_ids: items.map((i) => i.id),
            items: items.map((i) => ({
              message_id: i.id,
              subject: i.subject,
              semana: currentWk.label,
              semana_iso: currentWk.isoWeek,
              semana_planificada_inicio: currentWk.startDate,
              semana_planificada_fin: currentWk.endDate,
              usuario: i.remitente_nombre || '',
              correo: i.remitente_email || '',
              postergado_por_proyecto: i.postergado_por_proyecto || 'No',
            })),
            nueva_etapa: 'planificacion',
            notify_users: false,
            new_start_date: currentWk.startDate,
            new_end_date: currentWk.endDate,
          },
          { withCredentials: true },
        ),
      );
      for (const item of items) {
        const prevHist = item.historial_etapas ?? {};
        this.applyPlanToMessage(item.id, {
          semana_iso: currentWk.isoWeek,
          semana_numero: currentWk.weekNumber,
          semana_planificada_inicio: currentWk.startDate,
          semana_planificada_fin: currentWk.endDate,
          estado_planificacion: 'Planificado',
          etapa: 'planificacion',
          es_semana_caida: false,
          historial_etapas: {
            ...prevHist,
            planificacion_at: nowIso,
          },
        });
      }
      this.selectedStageTab = 'planificacion';
      this.successMessage = `↪ ${items.length} solicitud(es) de la semana caída reprogramada(s) en Semana ${currentWk.weekNumber} (${currentWk.shortRange}).`;
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(error, 'No se pudo reprogramar a la semana actual.');
    } finally {
      this.stageTransitionBusy = false;
    }
  }

  openExcelPreview(): void {
    this.openStageNotificationModal(this.eligibleStageMessages, this.selectedStageTab);
  }

  buildPresetDateTime(preset: 'tomorrow8am' | 'nextMonday8am' | 'today5pm' | 'in2Hours'): string {
    const now = new Date();
    const target = new Date(now.getTime());

    if (preset === 'tomorrow8am') {
      target.setDate(target.getDate() + 1);
      target.setHours(8, 0, 0, 0);
    } else if (preset === 'nextMonday8am') {
      const day = target.getDay(); // 0=Sun, 1=Mon...
      const daysUntilMonday = day === 0 ? 1 : day === 1 && target.getHours() < 8 ? 0 : 8 - day;
      target.setDate(target.getDate() + daysUntilMonday);
      target.setHours(8, 0, 0, 0);
    } else if (preset === 'today5pm') {
      target.setHours(17, 0, 0, 0);
      if (target <= now) {
        target.setDate(target.getDate() + 1);
      }
    } else if (preset === 'in2Hours') {
      target.setHours(target.getHours() + 2, 0, 0, 0);
    }

    const yyyy = target.getFullYear();
    const mm = String(target.getMonth() + 1).padStart(2, '0');
    const dd = String(target.getDate()).padStart(2, '0');
    const hh = String(target.getHours()).padStart(2, '0');
    const min = String(target.getMinutes()).padStart(2, '0');
    return `${yyyy}-${mm}-${dd}T${hh}:${min}`;
  }

  applySchedulePreset(
    scope: 'excel' | 'planner',
    preset: 'tomorrow8am' | 'nextMonday8am' | 'today5pm' | 'in2Hours',
  ): void {
    const value = this.buildPresetDateTime(preset);
    if (scope === 'excel') {
      this.excelScheduleEnabled = true;
      this.excelScheduledAt = value;
    } else {
      this.plannerScheduleEnabled = true;
      this.plannerScheduledAt = value;
    }
  }

  formatScheduledLabel(isoLocal: string): string {
    if (!isoLocal) {
      return '';
    }
    const d = new Date(isoLocal);
    if (Number.isNaN(d.getTime())) {
      return isoLocal;
    }
    const weekdays = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];
    const dayName = weekdays[d.getDay()];
    const dayNum = d.getDate();
    const month = SHORT_MONTHS[d.getMonth()];
    const year = d.getFullYear();
    const hh = String(d.getHours()).padStart(2, '0');
    const mm = String(d.getMinutes()).padStart(2, '0');
    return `${dayName} ${dayNum} ${month} ${year}, ${hh}:${mm}`;
  }

  private syncExcelPreviewEditsToPlan(): void {
    for (const row of this.excelPreviewRows) {
      if (!row.message_id) {
        continue;
      }
      const existing =
        this.plannedMessages.find((item) => item.id === row.message_id) ||
        this.messages.find((item) => item.id === row.message_id);
      if (existing) {
        this.applyPlanToMessage(row.message_id, {
          semana_planificada_inicio: existing.semana_planificada_inicio || 'POSTERGADO',
          semana_planificada_fin: existing.semana_planificada_fin || '',
          semana_iso: existing.semana_iso || 'POSTERGADO',
          semana_numero: existing.semana_numero ?? undefined,
          estado_planificacion: existing.estado_planificacion || 'Postergado',
          postergado_por_proyecto: row.postergado_por_proyecto || existing.postergado_por_proyecto || 'No',
          remitente_email: row.correo?.trim() || existing.remitente_email,
          remitente_nombre: row.usuario?.trim() || existing.remitente_nombre,
        });
      }
    }
  }

  async downloadExcelFile(): Promise<void> {
    if (!this.excelPreviewRows.length) {
      this.openExcelPreview();
    }
    if (!this.excelPreviewRows.length) {
      return;
    }
    this.syncExcelPreviewEditsToPlan();
    try {
      const blob = await firstValueFrom(
        this.http.post(
          `${this.apiUrl}/planificacion/excel`,
          {
            filename: this.excelFilename,
            rows: this.excelPreviewRows,
          },
          { responseType: 'blob', withCredentials: true },
        ),
      );
      const url = window.URL.createObjectURL(blob);
      const anchor = document.createElement('a');
      anchor.href = url;
      anchor.download = this.excelFilename || 'Planificacion_Helpdesk.xlsx';
      anchor.click();
      window.URL.revokeObjectURL(url);
      this.successMessage = `Archivo Excel "${this.excelFilename}" descargado correctamente.`;
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(error, 'No se pudo generar el archivo Excel.');
    }
  }

  async approveAndSendExcel(mode: 'send' | 'display'): Promise<void> {
    const recipients = this.excelRecipientsText
      .split(/[;,]/)
      .map((r) => r.trim())
      .filter((r) => r.includes('@'));
    const ccRecipients = this.excelCcText
      .split(/[;,]/)
      .map((r) => r.trim())
      .filter((r) => r.includes('@'));

    if (!recipients.length) {
      this.errorMessage = 'Ingresa al menos un correo destinatario válido para aprobar el envío.';
      return;
    }

    const scheduledIso =
      this.excelScheduleEnabled && this.excelScheduledAt ? this.excelScheduledAt : null;

    this.syncExcelPreviewEditsToPlan();
    this.excelSendingBusy = true;
    this.errorMessage = '';
    const messageIds = this.excelPreviewRows.map((r) => r.message_id).filter(Boolean);
    const markStage = this.excelTargetStage || null;
    try {
      const batch = await firstValueFrom(
        this.http.post<SentBatchRecord>(
          `${this.apiUrl}/planificacion/enviar-excel`,
          {
            recipients,
            cc_recipients: ccRecipients,
            subject: this.excelSubject,
            intro_text: this.excelIntroText,
            filename: this.excelFilename,
            mode,
            scheduled_at: scheduledIso,
            rows: this.excelPreviewRows,
            message_ids: messageIds,
            mark_stage: markStage,
          },
          { withCredentials: true },
        ),
      );
      this.sentBatches = [batch, ...this.sentBatches];
      if (markStage) {
        const nowIso = new Date().toISOString().slice(0, 19);
        const stageLabels: Record<PlanningStageTab, string> = {
          planificacion: 'Planificado',
          caida: 'Semana Caída',
          desarrollo: 'En Desarrollo',
          produccion: 'En Producción',
        };
        for (const mid of messageIds) {
          const existing = this.messages.find((m) => m.id === mid);
          const prevHist = existing?.historial_etapas ?? {};
          this.applyPlanToMessage(mid, {
            etapa: markStage,
            es_semana_caida: markStage === 'caida',
            estado_planificacion: stageLabels[markStage],
            ultimo_lote_notificacion: batch.batch_id,
            ultima_notificacion_at: nowIso,
            historial_etapas: {
              ...prevHist,
              ...(markStage === 'desarrollo' ? { desarrollo_at: nowIso } : {}),
              ...(markStage === 'produccion' ? { produccion_at: nowIso } : {}),
              ...(markStage === 'caida' ? { caida_at: nowIso } : {}),
            },
          });
        }
        this.selectedStageTab = markStage;
      }
      this.excelPreviewOpen = false;
      if (batch.status === 'scheduled' && scheduledIso) {
        this.successMessage = `🕒 Envío programado para ${this.formatScheduledLabel(scheduledIso)} (${recipients.length} destinatario(s), archivo ${this.excelFilename}). El sistema lo despachará automáticamente por Outlook en el horario exacto.`;
      } else if (batch.status === 'draft_scheduled' && scheduledIso) {
        this.successMessage = `Se abrió el borrador en Outlook con entrega programada para ${this.formatScheduledLabel(scheduledIso)}.`;
      } else if (mode === 'display') {
        this.successMessage =
          'Se abrió el borrador en tu Outlook con el Excel adjunto y la tabla lista para tu revisión final.';
      } else {
        this.successMessage = `Planificación aprobada y enviada por Outlook a ${recipients.length} destinatario(s) con el archivo ${this.excelFilename} adjunto.`;
      }
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(
        error,
        'No se pudo enviar la planificación desde Outlook.',
      );
    } finally {
      this.excelSendingBusy = false;
    }
  }

  async dispatchBatchNow(batch: SentBatchRecord): Promise<void> {
    if (!batch?.batch_id || this.batchActionBusyId) {
      return;
    }
    this.batchActionBusyId = batch.batch_id;
    this.errorMessage = '';
    this.successMessage = '';
    try {
      const updated = await firstValueFrom(
        this.http.post<SentBatchRecord>(
          `${this.apiUrl}/planificacion/envios/${encodeURIComponent(batch.batch_id)}/enviar-ahora`,
          {},
          { withCredentials: true },
        ),
      );
      this.sentBatches = this.sentBatches.map((b) =>
        b.batch_id === batch.batch_id ? updated : b,
      );
      this.successMessage = `✓ Correo "${batch.subject}" enviado inmediatamente por Outlook a ${batch.recipients.length} destinatario(s) y limpiado de la cola.`;
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(
        error,
        'No se pudo despachar el correo desde Outlook local.',
      );
    } finally {
      this.batchActionBusyId = null;
    }
  }

  async cancelScheduledBatch(batch: SentBatchRecord): Promise<void> {
    if (!batch?.batch_id || this.batchActionBusyId) {
      return;
    }
    this.batchActionBusyId = batch.batch_id;
    this.errorMessage = '';
    this.successMessage = '';
    try {
      await firstValueFrom(
        this.http.post(
          `${this.apiUrl}/planificacion/envios/${encodeURIComponent(batch.batch_id)}/cancelar`,
          {},
          { withCredentials: true },
        ),
      );
      this.sentBatches = this.sentBatches.filter((b) => b.batch_id !== batch.batch_id);
      this.successMessage = `Envío programado "${batch.subject}" cancelado y eliminado de la cola.`;
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(
        error,
        'No se pudo cancelar el envío programado.',
      );
    } finally {
      this.batchActionBusyId = null;
    }
  }

  clearNotices(): void {
    this.errorMessage = '';
    this.successMessage = '';
  }

  private applyPlanToMessage(messageId: string, plan: Partial<MailItem>): void {
    let matchedItem: MailItem | undefined;
    const baseItem =
      this.messages.find((i) => i.id === messageId) ||
      (this.plannerMessage?.id === messageId ? this.plannerMessage : undefined);
    const targetTopic = baseItem
      ? this.cleanConversationTopic(baseItem.subject, baseItem.conversation_topic).toLocaleLowerCase('es')
      : '';

    this.messages = this.messages.map((item) => {
      const itemTopic = this.cleanConversationTopic(item.subject, item.conversation_topic).toLocaleLowerCase('es');
      if (item.id === messageId || (targetTopic && targetTopic !== '(sin asunto)' && itemTopic === targetTopic)) {
        const updated = { ...item, ...plan };
        if (item.id === messageId || !matchedItem) {
          matchedItem = updated;
        }
        return updated;
      }
      return item;
    });
    if (!matchedItem && this.plannerMessage && this.plannerMessage.id === messageId) {
      matchedItem = { ...this.plannerMessage, ...plan };
      this.messages = [matchedItem, ...this.messages];
    }
    try {
      const storageKey = this.getScopedPlansKey();
      if (storageKey) {
        const storedRaw = localStorage.getItem(storageKey);
        const stored: Record<string, Partial<MailItem>> = storedRaw ? JSON.parse(storedRaw) : {};
        if (targetTopic && targetTopic !== '(sin asunto)') {
          for (const [k, val] of Object.entries(stored)) {
            if (
              k !== messageId &&
              val?.subject &&
              this.cleanConversationTopic(val.subject, val.conversation_topic).toLocaleLowerCase('es') === targetTopic
            ) {
              delete stored[k];
            }
          }
        }
        stored[messageId] = matchedItem ? { ...matchedItem, ...plan } : plan;
        localStorage.setItem(storageKey, JSON.stringify(stored));
      }
    } catch {
      // ignore storage errors
    }
    this.rebuildGroupedMessages();
  }

  private cleanConversationTopic(rawSubject: string, rawTopic?: string): string {
    const base = (rawTopic || rawSubject || '').trim();
    const cleaned = base.replace(HomePage.REPLY_PREFIX_RE, '').trim();
    return cleaned || base || '(Sin asunto)';
  }

  private isSentFolderName(folderPath: string): boolean {
    const lower = (folderPath || '').toLocaleLowerCase('es');
    return (
      lower.includes('elementos enviados') ||
      lower.includes('sent items') ||
      lower.includes('enviados')
    );
  }

  private isPrimaryInboxFolder(folderPath: string): boolean {
    const lower = (folderPath || '').trim().toLocaleLowerCase('es');
    return lower === 'bandeja de entrada' || lower === 'inbox';
  }

  private normalizeTopicKey(topic: string): string {
    return (topic || '')
      .toLocaleLowerCase('es')
      .replace(/[.\s]+$/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  private rebuildGroupedMessages(): void {
    if (!this.messages.length) {
      this.groupedMessages = [];
      return;
    }

    const adminEmailLower = (this.connectedEmail || '').trim().toLocaleLowerCase('es');
    const buckets = new Map<string, MailItem[]>();

    for (const msg of this.messages) {
      const topic = this.cleanConversationTopic(msg.subject, msg.conversation_topic);
      const normKey = this.normalizeTopicKey(topic);
      const isGenericOrEmpty = topic === '(Sin asunto)' || normKey.length < 4;
      const key = isGenericOrEmpty ? `single::${msg.id}` : `topic::${normKey}`;
      const existing = buckets.get(key);
      if (existing) {
        existing.push(msg);
      } else {
        buckets.set(key, [msg]);
      }
    }

    const consolidated: MailItem[] = [];
    for (const group of buckets.values()) {
      if (group.length === 1) {
        const single = group[0];
        const cleanSingleTopic = this.cleanConversationTopic(single.subject, single.conversation_topic);
        consolidated.push({
          ...single,
          subject: cleanSingleTopic,
          conversation_topic: cleanSingleTopic,
          thread_count: 1,
          thread_messages: [single],
        });
        continue;
      }

      // Sort chronologically from oldest to newest, and newestFirst from latest arrived to oldest
      const chronological = [...group].sort((a, b) =>
        (a.received_at || '').localeCompare(b.received_at || ''),
      );
      const newestFirst = [...chronological].reverse();
      const latestMsg = newestFirst[0];

      // 1) Prefer the newest incoming message in Bandeja de entrada (not sent by admin)
      // 2) Then newest message in Bandeja de entrada
      // 3) Then newest incoming message in any non-Sent folder
      // 4) Then newest message in any non-Sent folder
      const latestIncomingCandidate =
        newestFirst.find(
          (m) =>
            this.isPrimaryInboxFolder(m.carpeta_origen) &&
            (!adminEmailLower || m.remitente_email.toLocaleLowerCase('es') !== adminEmailLower),
        ) ||
        newestFirst.find((m) => this.isPrimaryInboxFolder(m.carpeta_origen)) ||
        newestFirst.find(
          (m) =>
            (!adminEmailLower || m.remitente_email.toLocaleLowerCase('es') !== adminEmailLower) &&
            !this.isSentFolderName(m.carpeta_origen),
        ) ||
        newestFirst.find(
          (m) => !this.isSentFolderName(m.carpeta_origen),
        ) ||
        newestFirst.find(
          (m) => !adminEmailLower || m.remitente_email.toLocaleLowerCase('es') !== adminEmailLower,
        ) ||
        latestMsg;

      // Merge all unique categories across the entire conversation thread (newest first)
      const mergedCategoriesSet = new Set<string>();
      for (const m of newestFirst) {
        if (m.categorias?.length) {
          for (const c of m.categorias) {
            if (c) mergedCategoriesSet.add(c);
          }
        } else if (m.categoria) {
          mergedCategoriesSet.add(m.categoria);
        }
      }
      const mergedCategories = Array.from(mergedCategoriesSet);
      const primaryCategory = mergedCategories[0] ?? null;

      // Prefer Bandeja de entrada if the latest incoming message is there; otherwise prefer latest categorized non-Sent folder
      const preferredFolderMsg =
        (this.isPrimaryInboxFolder(latestIncomingCandidate.carpeta_origen)
          ? latestIncomingCandidate
          : null) ||
        newestFirst.find((m) => !!m.categoria && !this.isSentFolderName(m.carpeta_origen)) ||
        newestFirst.find((m) => !this.isSentFolderName(m.carpeta_origen)) ||
        latestIncomingCandidate;

      // Inherit planning metadata if any message in the thread was already planned
      const plannedMsg = newestFirst.find((m) => !!m.semana_planificada_inicio);
      const cleanTopic = this.cleanConversationTopic(
        latestIncomingCandidate.subject,
        latestIncomingCandidate.conversation_topic,
      );

      consolidated.push({
        ...latestIncomingCandidate,
        id: plannedMsg ? plannedMsg.id : latestIncomingCandidate.id,
        remitente_email: latestIncomingCandidate.remitente_email || plannedMsg?.remitente_email || '',
        remitente_nombre: latestIncomingCandidate.remitente_nombre || plannedMsg?.remitente_nombre,
        subject: cleanTopic,
        conversation_topic: cleanTopic,
        categoria: primaryCategory,
        categorias: mergedCategories,
        carpeta_origen: preferredFolderMsg.carpeta_origen,
        received_at: latestIncomingCandidate.received_at || latestMsg.received_at,
        ano_fiscal: latestIncomingCandidate.ano_fiscal ?? latestMsg.ano_fiscal,
        semana_planificada_inicio: plannedMsg?.semana_planificada_inicio,
        semana_planificada_fin: plannedMsg?.semana_planificada_fin,
        semana_iso: plannedMsg?.semana_iso,
        semana_numero: plannedMsg?.semana_numero,
        estado_planificacion: plannedMsg?.estado_planificacion,
        outlook_event_id: plannedMsg?.outlook_event_id,
        postergado_por_proyecto: plannedMsg?.postergado_por_proyecto,
        etapa: plannedMsg?.etapa,
        es_semana_caida: plannedMsg?.es_semana_caida,
        historial_etapas: plannedMsg?.historial_etapas,
        ultimo_lote_notificacion: plannedMsg?.ultimo_lote_notificacion,
        ultima_notificacion_at: plannedMsg?.ultima_notificacion_at,
        thread_count: group.length,
        thread_messages: newestFirst,
      });
    }

    consolidated.sort((a, b) => (b.received_at || '').localeCompare(a.received_at || ''));
    this.groupedMessages = consolidated;
  }

  private restoreLocalPlans(): void {
    try {
      const storageKey = this.getScopedPlansKey();
      if (!storageKey) {
        return;
      }
      const storedRaw = localStorage.getItem(storageKey) || localStorage.getItem(this.localPlansKeyPrefix);
      if (!storedRaw) {
        return;
      }
      // Migrate legacy global key to account-scoped key and remove global key
      if (!localStorage.getItem(storageKey) && localStorage.getItem(this.localPlansKeyPrefix)) {
        localStorage.setItem(storageKey, storedRaw);
        localStorage.removeItem(this.localPlansKeyPrefix);
      }
      const stored: Record<string, Partial<MailItem>> = JSON.parse(storedRaw);
      const byTopic = new Map<string, Partial<MailItem>>();
      for (const saved of Object.values(stored)) {
        if (saved?.subject) {
          const t = this.cleanConversationTopic(saved.subject, saved.conversation_topic).toLocaleLowerCase('es');
          if (t && t !== '(sin asunto)') {
            byTopic.set(t, saved);
          }
        }
      }

      const matchedIds = new Set<string>();
      const matchedTopics = new Set<string>();

      this.messages = this.messages.map((item) => {
        const direct = stored[item.id];
        const itemTopic = this.cleanConversationTopic(item.subject, item.conversation_topic).toLocaleLowerCase('es');
        const topicMatch = !direct && itemTopic ? byTopic.get(itemTopic) : undefined;
        const plan = direct || topicMatch;
        if (!plan) {
          return item;
        }
        matchedIds.add(item.id);
        if (plan.id) matchedIds.add(plan.id);
        if (itemTopic) matchedTopics.add(itemTopic);
        return {
          ...item,
          remitente_email: plan.remitente_email || item.remitente_email,
          remitente_nombre: plan.remitente_nombre || item.remitente_nombre,
          semana_planificada_inicio: plan.semana_planificada_inicio,
          semana_planificada_fin: plan.semana_planificada_fin,
          semana_iso: plan.semana_iso,
          semana_numero: plan.semana_numero,
          estado_planificacion: plan.estado_planificacion,
          outlook_event_id: plan.outlook_event_id,
          postergado_por_proyecto: plan.postergado_por_proyecto,
          etapa: plan.etapa ?? item.etapa,
          es_semana_caida: plan.es_semana_caida ?? item.es_semana_caida,
          historial_etapas: plan.historial_etapas ?? item.historial_etapas,
          ultimo_lote_notificacion: plan.ultimo_lote_notificacion ?? item.ultimo_lote_notificacion,
          ultima_notificacion_at: plan.ultima_notificacion_at ?? item.ultima_notificacion_at,
        };
      });

      // Keep any planned/postponed item visible even if its folder changed or before sync completes
      for (const [savedId, savedItem] of Object.entries(stored)) {
        const savedTopic = savedItem.subject
          ? this.cleanConversationTopic(savedItem.subject, savedItem.conversation_topic).toLocaleLowerCase('es')
          : '';
        if (
          !matchedIds.has(savedId) &&
          (!savedTopic || !matchedTopics.has(savedTopic)) &&
          savedItem.semana_planificada_inicio &&
          savedItem.subject &&
          savedItem.remitente_email
        ) {
          this.messages.push(savedItem as MailItem);
        }
      }
    } catch {
      // ignore storage errors
    }
  }

  private extractWeekNumber(isoWeek: string): number | undefined {
    const match = /W(\d{1,2})$/i.exec(isoWeek);
    return match ? Number(match[1]) : undefined;
  }

  private buildUpcomingWeeks(count: number): WeekOption[] {
    const today = new Date();
    const dayOfWeek = today.getDay(); // 0=Sun, 1=Mon, ...
    const diffToMonday = dayOfWeek === 0 ? -6 : 1 - dayOfWeek;
    const baseMonday = new Date(today.getFullYear(), today.getMonth(), today.getDate() + diffToMonday);

    const options: WeekOption[] = [];
    for (let i = 0; i < count; i++) {
      const monday = new Date(baseMonday.getFullYear(), baseMonday.getMonth(), baseMonday.getDate() + i * 7);
      const friday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 4);
      const { year, week } = this.getIsoWeek(monday);
      const isoWeek = `${year}-W${String(week).padStart(2, '0')}`;
      const startDate = this.toIsoDateString(monday);
      const endDate = this.toIsoDateString(friday);
      const shortRange = `${monday.getDate()} ${SHORT_MONTHS[monday.getMonth()]} – ${friday.getDate()} ${SHORT_MONTHS[friday.getMonth()]}`;
      const tag = i === 0 ? ' · Esta semana' : i === 1 ? ' · Próxima semana' : '';
      options.push({
        isoWeek,
        weekNumber: week,
        year,
        startDate,
        endDate,
        shortRange,
        label: `Semana ${week} (${shortRange} ${friday.getFullYear()})${tag}`,
      });
    }
    return options;
  }

  private computeWeekRangeFromIso(isoWeek: string): { startDate: string; endDate: string } | null {
    const match = /^(\d{4})-W(\d{1,2})$/i.exec(isoWeek.trim());
    if (!match) {
      return null;
    }
    const year = Number(match[1]);
    const week = Number(match[2]);
    const jan4 = new Date(year, 0, 4);
    const jan4Day = jan4.getDay() || 7;
    const mondayWeek1 = new Date(year, 0, 4 - (jan4Day - 1));
    const monday = new Date(mondayWeek1.getFullYear(), mondayWeek1.getMonth(), mondayWeek1.getDate() + (week - 1) * 7);
    const friday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 4);
    return {
      startDate: this.toIsoDateString(monday),
      endDate: this.toIsoDateString(friday),
    };
  }

  private getIsoWeek(d: Date): { year: number; week: number } {
    const target = new Date(d.getFullYear(), d.getMonth(), d.getDate());
    const dayNr = (target.getDay() + 6) % 7;
    target.setDate(target.getDate() - dayNr + 3);
    const firstThursday = new Date(target.getFullYear(), 0, 4);
    const diff = target.getTime() - firstThursday.getTime();
    const week = 1 + Math.round(diff / (7 * 24 * 3600 * 1000));
    return { year: target.getFullYear(), week };
  }

  private toIsoDateString(d: Date): string {
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  private async loadMessages(): Promise<void> {
    this.loading = true;
    try {
      const result = await firstValueFrom(
        this.http.get<{ items: MailItem[] }>(`${this.apiUrl}/correos?page_size=1000000`, {
          withCredentials: true,
        }),
      );
      this.messages = result.items ?? [];
      this.restoreLocalPlans();
      this.rebuildGroupedMessages();
      this.usingDemoData = false;
      this.currentPage = 1;
      await this.loadSentBatches();
    } catch (error: unknown) {
      this.errorMessage = this.getApiError(error, 'No se pudieron cargar los mensajes.');
    } finally {
      this.loading = false;
    }
  }

  private async loadSentBatches(): Promise<void> {
    try {
      const batchesResp = await firstValueFrom(
        this.http.get<{ items: SentBatchRecord[] }>(`${this.apiUrl}/planificacion/envios`, {
          withCredentials: true,
        }),
      );
      this.sentBatches = [...(batchesResp.items ?? [])].reverse();
    } catch {
      // ignore if batches endpoint fails
    }
  }

  private getApiError(error: unknown, fallback: string): string {
    if (typeof error === 'object' && error !== null && 'error' in error) {
      const payload = (error as { error?: { detail?: unknown } }).error;
      if (typeof payload?.detail === 'string') {
        return payload.detail;
      }
    }
    return fallback;
  }
}
