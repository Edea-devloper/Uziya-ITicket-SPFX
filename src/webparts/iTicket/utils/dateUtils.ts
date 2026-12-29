import { ITicket } from '../interfaces/ITicket';

/**
 * Calculates a Sunday-Saturday week number for a given ISO date string
 * (YYYY-MM-DD or full ISO format). Week 1 is the Sunday-Saturday week
 * containing January 1.
 */
export function getIsoWeekNumber(dateISO?: string): number | undefined {
  if (!dateISO) return undefined;
  const clean: string = dateISO.slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(clean)) return undefined;
  const dateParts: number[] = clean.split('-').map((part: string): number => Number(part));
  const year: number = dateParts[0];
  const month: number = dateParts[1] - 1;
  const day: number = dateParts[2];
  const date: Date = new Date(Date.UTC(year, month, day));
  if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month || date.getUTCDate() !== day) return undefined;

  const weekStart: Date = new Date(date);
  weekStart.setUTCDate(date.getUTCDate() - date.getUTCDay());

  const firstDayOfYear: Date = new Date(Date.UTC(year, 0, 1));
  const firstWeekStart: Date = new Date(firstDayOfYear);
  firstWeekStart.setUTCDate(firstDayOfYear.getUTCDate() - firstDayOfYear.getUTCDay());

  return 1 + Math.floor((weekStart.getTime() - firstWeekStart.getTime()) / (7 * 24 * 3600 * 1000));
}

/**
 * Generates searchable week string formats for a given ticket.
 * Includes numbers (e.g. "37") and text formats (e.g. "week 37", "week37", "שבוע 37").
 */
export function getTicketWeekSearchTerms(ticket: ITicket, weekPrefix?: string): string[] {
  const dates: (string | undefined)[] = [
    ticket.created,
    ticket.dueDate
  ];

  const weeks: number[] = [];
  for (let i = 0; i < dates.length; i++) {
    const wk = getIsoWeekNumber(dates[i]);
    if (wk !== undefined && weeks.indexOf(wk) === -1) {
      weeks.push(wk);
    }
  }

  const terms: string[] = [];
  const cleanPrefix = (weekPrefix || 'Week').trim().toLowerCase();

  for (let i = 0; i < weeks.length; i++) {
    const wk = weeks[i];
    const wkStr = String(wk);
    terms.push(wkStr); // e.g. "37"
    terms.push(`week ${wkStr}`); // e.g. "week 37"
    terms.push(`week${wkStr}`); // e.g. "week37"
    if (cleanPrefix && cleanPrefix !== 'week') {
      terms.push(`${cleanPrefix} ${wkStr}`);
      terms.push(`${cleanPrefix}${wkStr}`);
    }
  }

  return terms;
}
