/**
 * MÓDULO M1 — Bandeja Inteligente, Consolidación de Hilos y Triaje Semántico
 * Contiene la lógica pura de normalización de asuntos (`RE:`, `RV:`, `FW:`),
 * agrupación multi-año de conversaciones y detección semántica de incidentes.
 */

import { MailItem } from '../../core/models/umbral.models';

export const REPLY_PREFIX_RE =
  /^(?:\s*(?:re|rv|fw|fwd|res|enc|tr|aw|wg)\s*(?:\[\d+\])?\s*:\s*)+/i;

export const SAMPLE_MESSAGES: MailItem[] = [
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

export function cleanConversationTopic(rawSubject: string, rawTopic?: string): string {
  const base = (rawTopic || rawSubject || '').trim();
  const cleaned = base.replace(REPLY_PREFIX_RE, '').trim();
  return cleaned || base || '(Sin asunto)';
}

export function isSentFolderName(folderPath: string): boolean {
  const lower = (folderPath || '').toLocaleLowerCase('es');
  return (
    lower.includes('elementos enviados') ||
    lower.includes('sent items') ||
    lower.includes('enviados')
  );
}

export function isPrimaryInboxFolder(folderPath: string): boolean {
  const lower = (folderPath || '').trim().toLocaleLowerCase('es');
  return lower === 'bandeja de entrada' || lower === 'inbox';
}

export function normalizeTopicKey(topic: string): string {
  return (topic || '')
    .toLocaleLowerCase('es')
    .replace(/[.\s]+$/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

export function getMessageSemanticStatus(message: MailItem): 'failure' | 'success' | 'neutral' {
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

export function consolidateMailThreads(messages: MailItem[], connectedEmail: string): MailItem[] {
  if (!messages.length) {
    return [];
  }

  const adminEmailLower = (connectedEmail || '').trim().toLocaleLowerCase('es');
  const buckets = new Map<string, MailItem[]>();

  for (const msg of messages) {
    const topic = cleanConversationTopic(msg.subject, msg.conversation_topic);
    const normKey = normalizeTopicKey(topic);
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
      const cleanSingleTopic = cleanConversationTopic(single.subject, single.conversation_topic);
      consolidated.push({
        ...single,
        subject: cleanSingleTopic,
        conversation_topic: cleanSingleTopic,
        thread_count: 1,
        thread_messages: [single],
      });
      continue;
    }

    const chronological = [...group].sort((a, b) =>
      (a.received_at || '').localeCompare(b.received_at || ''),
    );
    const newestFirst = [...chronological].reverse();
    const latestMsg = newestFirst[0];

    const latestIncomingCandidate =
      newestFirst.find(
        (m) =>
          isPrimaryInboxFolder(m.carpeta_origen) &&
          (!adminEmailLower || m.remitente_email.toLocaleLowerCase('es') !== adminEmailLower),
      ) ||
      newestFirst.find((m) => isPrimaryInboxFolder(m.carpeta_origen)) ||
      newestFirst.find(
        (m) =>
          (!adminEmailLower || m.remitente_email.toLocaleLowerCase('es') !== adminEmailLower) &&
          !isSentFolderName(m.carpeta_origen),
      ) ||
      newestFirst.find((m) => !isSentFolderName(m.carpeta_origen)) ||
      newestFirst.find(
        (m) => !adminEmailLower || m.remitente_email.toLocaleLowerCase('es') !== adminEmailLower,
      ) ||
      latestMsg;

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

    const preferredFolderMsg =
      (isPrimaryInboxFolder(latestIncomingCandidate.carpeta_origen)
        ? latestIncomingCandidate
        : null) ||
      newestFirst.find((m) => !!m.categoria && !isSentFolderName(m.carpeta_origen)) ||
      newestFirst.find((m) => !isSentFolderName(m.carpeta_origen)) ||
      latestIncomingCandidate;

    const plannedMsg = newestFirst.find((m) => !!m.semana_planificada_inicio);
    const cleanTopic = cleanConversationTopic(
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
  return consolidated;
}
