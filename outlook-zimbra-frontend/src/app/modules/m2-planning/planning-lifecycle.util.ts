/**
 * MÓDULO M2 — Planificación Semanal 4 Cupos, Postergación & Ciclo de Vida de Etapas
 * Contiene el cálculo de semanas ISO-8601, detección de Semana Caída,
 * formateo de insignias de planificación y derivación de nombres de solicitantes.
 */

import { MailItem, WeekOption } from '../../core/models/umbral.models';

export const SHORT_MONTHS = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];

export function toIsoDateString(d: Date): string {
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export function getIsoWeek(d: Date): { year: number; week: number } {
  const target = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  const dayNr = (target.getDay() + 6) % 7;
  target.setDate(target.getDate() - dayNr + 3);
  const firstThursday = new Date(target.getFullYear(), 0, 4);
  const diff = target.getTime() - firstThursday.getTime();
  const week = 1 + Math.round(diff / (7 * 24 * 3600 * 1000));
  return { year: target.getFullYear(), week };
}

export function extractWeekNumber(isoWeek: string): number | undefined {
  const match = /W(\d{1,2})$/i.exec(isoWeek);
  return match ? Number(match[1]) : undefined;
}

export function buildUpcomingWeeks(count: number): WeekOption[] {
  const today = new Date();
  const dayOfWeek = today.getDay(); // 0=Sun, 1=Mon, ...
  const diffToMonday = dayOfWeek === 0 ? -6 : 1 - dayOfWeek;
  const baseMonday = new Date(today.getFullYear(), today.getMonth(), today.getDate() + diffToMonday);

  const options: WeekOption[] = [];
  for (let i = 0; i < count; i++) {
    const monday = new Date(baseMonday.getFullYear(), baseMonday.getMonth(), baseMonday.getDate() + i * 7);
    const friday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 4);
    const { year, week } = getIsoWeek(monday);
    const isoWeek = `${year}-W${String(week).padStart(2, '0')}`;
    const startDate = toIsoDateString(monday);
    const endDate = toIsoDateString(friday);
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

export function computeWeekRangeFromIso(isoWeek: string): { startDate: string; endDate: string } | null {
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
    startDate: toIsoDateString(monday),
    endDate: toIsoDateString(friday),
  };
}

export function isFallenWeekItem(item: MailItem, currentIsoWeek?: string): boolean {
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
  const todayIso = toIsoDateString(new Date());
  if (item.semana_planificada_fin && item.semana_planificada_fin.length >= 10) {
    if (item.semana_planificada_fin.slice(0, 10) < todayIso) {
      return true;
    }
  }
  if (currentIsoWeek && item.semana_iso && /^\d{4}-W\d{2}$/i.test(item.semana_iso)) {
    if (item.semana_iso.toUpperCase() < currentIsoWeek.toUpperCase()) {
      return true;
    }
  }
  return false;
}

export function formatShortDate(isoDate: string): string {
  const parts = isoDate.slice(0, 10).split('-').map(Number);
  if (parts.length !== 3 || parts.some(isNaN)) {
    return isoDate;
  }
  const [, month, day] = parts;
  return `${day} ${SHORT_MONTHS[(month - 1) % 12]}`;
}

export function formatPlanBadge(message: MailItem): string {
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
  const start = formatShortDate(message.semana_planificada_inicio);
  const end = message.semana_planificada_fin ? formatShortDate(message.semana_planificada_fin) : '';
  const weekLabel = message.semana_numero ? `Sem. ${message.semana_numero}` : 'Planificado';
  return end ? `${weekLabel} · ${start} – ${end}` : `${weekLabel} · ${start}`;
}

export function deriveNameFromEmail(email: string): string {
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
