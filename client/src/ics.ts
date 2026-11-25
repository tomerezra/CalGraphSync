// "הוספה ל-Outlook" (SharePoint version, system administrators only): events as an iCalendar file
// (.ics) that Outlook opens and adds to its calendar - one event from its details card, or the
// events of the month on screen with the filters on. Pure logic only, so that it can be tested;
// the download is in api.ts (downloadIcs).
//
// Choices made here:
// - An event with no start time is all-day: DTSTART/DTEND as dates, DTEND the day after the last
//   (iCalendar's end is exclusive).
// - A timed event is one continuous block from its first day's start time to its last day's end
//   time, in Israel time (TZID Asia/Jerusalem, with its VTIMEZONE).
// - A timed event with no end time: on one day there is no DTEND (a point in time, which Outlook
//   shows at its start time); over several days it ends at 23:59 of its last day, as the month view
//   draws it.
// - UID "<event id>@calgraphsync", so adding the same event again updates it in Outlook rather than
//   adding a copy; SEQUENCE is the time of the last update in seconds, so it only grows.
// - An event whose status is shown struck through (a cancelled event) is STATUS:CANCELLED.
// - No reminder (no VALARM).
import { addDays } from './dates.ts';
import { type CalendarEvent, type Category, HOLIDAYS, type Layer, type Status, type Unit } from './types.ts';
import { DELETED_LAYER, DELETED_UNIT } from './orphans.ts';
import { linksOf } from './links.ts';

export interface IcsLookups {
  units: Map<string, Unit>;
  layers: Map<string, Layer>;
  categories: Map<string, Category>;
  statuses: Status[];
}

const CRLF = '\r\n';
const MAX_OCTETS = 75;
const encoder = new TextEncoder();

/** A text value as iCalendar writes it: backslash, semicolon, comma and line breaks escaped. */
export function icsEscape(text: string) {
  return text
    .replace(/\\/g, '\\\\')
    .replace(/;/g, '\\;')
    .replace(/,/g, '\\,')
    .replace(/\r\n|\r|\n/g, '\\n');
}

/**
 * A content line folded to at most 75 octets (UTF-8) per line, each continuation starting with a
 * space; never in the middle of a character (Hebrew letters are 2 octets each).
 */
export function foldLine(line: string) {
  const lines: string[] = [];
  let current = '';
  let octets = 0;
  for (const char of line) {
    const size = encoder.encode(char).length;
    if (octets + size > MAX_OCTETS) {
      lines.push(current);
      current = ' ';
      octets = 1;
    }
    current += char;
    octets += size;
  }
  lines.push(current);
  return lines.join(CRLF);
}

const compactDate = (isoDate: string) => isoDate.replace(/-/g, '');
const compactTime = (time: string) => `${time.replace(':', '').padEnd(4, '0').slice(0, 4)}00`;

/** A moment in UTC, as DTSTAMP wants it: 20261107T093000Z. */
export function utcStamp(time: Date) {
  return time.toISOString().replace(/[-:]/g, '').replace(/\.\d+/, '');
}

/** Israel's rule since 2013: summer time from the Friday before March's last Sunday to October's last Sunday, at 02:00. */
export const JERUSALEM_TIMEZONE = [
  'BEGIN:VTIMEZONE',
  'TZID:Asia/Jerusalem',
  'BEGIN:STANDARD',
  'DTSTART:19701025T020000',
  'TZOFFSETFROM:+0300',
  'TZOFFSETTO:+0200',
  'TZNAME:IST',
  'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU',
  'END:STANDARD',
  'BEGIN:DAYLIGHT',
  'DTSTART:19700327T020000',
  'TZOFFSETFROM:+0200',
  'TZOFFSETTO:+0300',
  'TZNAME:IDT',
  'RRULE:FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=23,24,25,26,27,28,29;BYDAY=FR',
  'END:DAYLIGHT',
  'END:VTIMEZONE',
];

/**
 * The line under the description: its unit or layer, category and status (empty parts left out).
 * A unit or layer that is gone is "מסגרת שנמחקה" / "שכבה שנמחקה", without "מסגרת:" / "שכבה:".
 */
export function metaLine(event: CalendarEvent, lookups: IcsLookups) {
  const layer = event.layerId ? lookups.layers.get(event.layerId) : undefined;
  const unit = event.unitId ? lookups.units.get(event.unitId) : undefined;
  const owner = event.layerId
    ? (layer ? `שכבה: ${layer.name}` : DELETED_LAYER)
    : event.unitId
      ? (unit ? `מסגרת: ${unit.name}` : DELETED_UNIT)
      : '';
  const categoryName = event.categoryId ? (lookups.categories.get(event.categoryId)?.name ?? '') : '';
  const parts = [owner, categoryName && `קטגוריה: ${categoryName}`, event.status && `סטטוס: ${event.status}`];
  return parts.filter(Boolean).join(' | ');
}

/** The event's links as lines of text ("name: address", or the address alone), under "קישורים:"; or "". */
export function linksText(event: CalendarEvent) {
  const links = linksOf(event);
  return links.length ? ['קישורים:', ...links.map((link) => (link.name ? `${link.name}: ${link.url}` : link.url))].join('\n') : '';
}

/**
 * The description of the Outlook item: the event's description, its links, then the meta line -
 * a blank line between each (empty parts left out).
 */
export function icsDescription(event: CalendarEvent, lookups: IcsLookups) {
  return [event.description.trim(), linksText(event), metaLine(event, lookups)].filter(Boolean).join('\n\n');
}

/** The event's VEVENT lines (not yet folded). */
export function eventLines(event: CalendarEvent, lookups: IcsLookups, now: Date) {
  const lines = ['BEGIN:VEVENT', `UID:${event.id}@calgraphsync`, `DTSTAMP:${utcStamp(now)}`];
  const updated = Date.parse(event.updatedAt);
  lines.push(`SEQUENCE:${Number.isFinite(updated) ? Math.max(0, Math.floor(updated / 1000)) : 0}`);
  if (!event.startTime) {
    lines.push(`DTSTART;VALUE=DATE:${compactDate(event.startDate)}`);
    lines.push(`DTEND;VALUE=DATE:${compactDate(addDays(event.endDate, 1))}`);
  } else {
    lines.push(`DTSTART;TZID=Asia/Jerusalem:${compactDate(event.startDate)}T${compactTime(event.startTime)}`);
    const endTime = event.endTime || (event.endDate !== event.startDate ? '23:59' : '');
    if (endTime) lines.push(`DTEND;TZID=Asia/Jerusalem:${compactDate(event.endDate)}T${compactTime(endTime)}`);
  }
  lines.push(`SUMMARY:${icsEscape(event.title)}`);
  if (event.location.trim()) lines.push(`LOCATION:${icsEscape(event.location.trim())}`);
  const description = icsDescription(event, lookups);
  if (description) lines.push(`DESCRIPTION:${icsEscape(description)}`);
  if (lookups.statuses.some((status) => status.name === event.status && status.strike)) lines.push('STATUS:CANCELLED');
  lines.push('END:VEVENT');
  return lines;
}

/** A whole .ics file of these events: UTF-8 text with CRLF line ends and folded lines. */
export function buildIcs(events: CalendarEvent[], lookups: IcsLookups, now = new Date()) {
  const lines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//CalGraphSync//CalGraphSync//HE',
    'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH',
    ...JERUSALEM_TIMEZONE,
    ...events.flatMap((event) => eventLines(event, lookups, now)),
    'END:VCALENDAR',
  ];
  return lines.map(foldLine).join(CRLF) + CRLF;
}

/** The events of the bulk file: the days of a holidays layer are left out. */
export function bulkEvents(events: CalendarEvent[], layers: Map<string, Layer>) {
  return events.filter((event) => layers.get(event.layerId)?.kind !== HOLIDAYS);
}

/** "<title>.ics", with the characters a file name may not have replaced. */
export function icsFileName(title: string) {
  const name = title
    // eslint-disable-next-line no-control-regex
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, '-')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/[. ]+$/, '')
    .slice(0, 100)
    .trim();
  return `${name || 'מופע'}.ics`;
}

/** The bulk file's name for a month (YYYY-MM), or for a week (its Sunday, YYYY-MM-DD). */
export const bulkFileName = (month: string) => `CalGraphSync-${month}.ics`;
