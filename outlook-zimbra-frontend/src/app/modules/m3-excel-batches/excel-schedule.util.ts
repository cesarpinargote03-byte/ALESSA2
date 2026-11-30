/**
 * MÓDULO M3 — Motor Excel Marca Blanca, Programador de Despacho y Cola de Lotes
 * Contiene utilidades de programación horaria rápida (presets) y formateo
 * de etiquetas de envío diferido para lotes Excel y notificaciones COM.
 */

import { SHORT_MONTHS } from '../m2-planning/planning-lifecycle.util';

export type SchedulePresetKey = 'tomorrow8am' | 'nextMonday8am' | 'today5pm' | 'in2Hours';

export function buildPresetDateTime(preset: SchedulePresetKey): string {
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

export function formatScheduledLabel(isoLocal: string): string {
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
