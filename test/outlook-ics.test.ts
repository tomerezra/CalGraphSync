// SharePoint version, system administrators only: "הוספה ל-Outlook" - events as an iCalendar (.ics)
// file (client/src/ics.ts): escaping, folding, all-day and timed events, the Israel time zone,
// UID/SEQUENCE, cancelled statuses, the description line, and the bulk file of the month on screen
// (the list view's query, holidays left out).
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import {
  buildIcs, bulkEvents, bulkFileName, eventLines, foldLine, icsDescription, icsEscape, icsFileName, type IcsLookups,
} from '../client/src/ics.ts';
import { monthBounds } from '../client/src/dates.ts';
import { filterParams, type Filters, NO_FILTERS } from '../client/src/filters.ts';
import type { CalendarEvent, Category, Layer, Status, Unit } from '../client/src/types.ts';
import { folderSite } from './sites.ts';

const map = <T extends { id: string }>(items: T[]) => new Map(items.map((item) => [item.id, item]));

const lookups: IcsLookups = {
  units: map([{ id: 'U-OPS', name: 'מבצעים' } as Unit]),
  layers: map([
    { id: 'L-HOL', name: 'חגים ומועדים', kind: 'חגים' } as Layer,
    { id: 'L-OUT', name: 'גורם חיצוני', kind: 'מופעים' } as Layer,
  ]),
  categories: map([{ id: 'C-EVENT', name: 'אירוע' } as Category]),
  statuses: [
    { id: 'S-PLANNED', name: 'מתוכנן', strike: false, order: 1 },
    { id: 'S-CANCELLED', name: 'בוטל', strike: true, order: 2 },
  ] as Status[],
};

function event(fields: Partial<CalendarEvent>): CalendarEvent {
  return {
    id: 'E-1', title: 'תרגיל', startDate: '2026-11-10', endDate: '2026-11-10', startTime: '', endTime: '',
    unitId: 'U-OPS', layerId: '', categoryId: 'C-EVENT', location: '', description: '', status: 'מתוכנן',
    showInGraph: false, blockedUnits: '', locked: false, createdBy: 'admin', createdAt: '2026-11-01T08:00:00.000Z',
    updatedBy: 'admin', updatedAt: '2026-11-02T08:00:00.000Z', version: 1, ...fields,
  };
}

const NOW = new Date('2026-11-07T09:30:15.123Z');
/** The file's lines with the folding undone. */
const unfold = (text: string) => text.replace(/\r\n /g, '').split('\r\n');

describe('Outlook (.ics) - the file', () => {
  test('text values: backslash, semicolon, comma and line breaks escaped', () => {
    assert.equal(icsEscape('a\\b;c,d\ne\r\nf'), 'a\\\\b\\;c\\,d\\ne\\nf');
  });

  test('lines folded at 75 octets, never inside a Hebrew letter; unfolding gives the line back', () => {
    const line = `SUMMARY:${'מופע ארוך מאוד '.repeat(12)}`;
    const folded = foldLine(line);
    const parts = folded.split('\r\n');
    assert.ok(parts.length > 2);
    for (const part of parts) assert.ok(Buffer.byteLength(part, 'utf8') <= 75, part);
    for (const part of parts.slice(1)) assert.equal(part[0], ' ');
    assert.ok(!folded.includes('�'));
    assert.equal(folded.replace(/\r\n /g, ''), line);
    assert.equal(foldLine('SHORT:x'), 'SHORT:x');
  });

  test('the whole file: CRLF line ends, PRODID, METHOD:PUBLISH, the Jerusalem time zone, every line within 75 octets', () => {
    const text = buildIcs([event({ description: 'שורה '.repeat(40) })], lookups, NOW);
    assert.ok(text.startsWith('BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:'));
    assert.ok(text.endsWith('END:VCALENDAR\r\n'));
    assert.ok(!/[^\r]\n/.test(text));
    for (const part of text.split('\r\n')) assert.ok(Buffer.byteLength(part, 'utf8') <= 75);
    const lines = unfold(text);
    assert.ok(lines.includes('METHOD:PUBLISH'));
    const zone = lines.slice(lines.indexOf('BEGIN:VTIMEZONE'), lines.indexOf('END:VTIMEZONE') + 1);
    assert.ok(zone.includes('TZID:Asia/Jerusalem'));
    assert.ok(zone.includes('RRULE:FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=23,24,25,26,27,28,29;BYDAY=FR'));
    assert.ok(zone.includes('RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU'));
    assert.ok(lines.includes('DTSTAMP:20261107T093015Z'));
    assert.ok(!text.includes('VALARM'));
  });

  test('all-day: dates only, the end the day after the last day', () => {
    const lines = eventLines(event({ startDate: '2026-11-29', endDate: '2026-11-30' }), lookups, NOW);
    assert.ok(lines.includes('DTSTART;VALUE=DATE:20261129'));
    assert.ok(lines.includes('DTEND;VALUE=DATE:20261201'));
  });

  test('timed: Israel time; over several days one block; no end time on one day has no DTEND', () => {
    const multi = eventLines(event({ startDate: '2026-11-10', endDate: '2026-11-12', startTime: '09:00', endTime: '08:30' }), lookups, NOW);
    assert.ok(multi.includes('DTSTART;TZID=Asia/Jerusalem:20261110T090000'));
    assert.ok(multi.includes('DTEND;TZID=Asia/Jerusalem:20261112T083000'));
    const point = eventLines(event({ startTime: '14:15' }), lookups, NOW);
    assert.ok(point.includes('DTSTART;TZID=Asia/Jerusalem:20261110T141500'));
    assert.ok(!point.some((line) => line.startsWith('DTEND')));
    // Over several days with no end time: to the end of the last day, as the month view draws it.
    const open = eventLines(event({ endDate: '2026-11-11', startTime: '10:00' }), lookups, NOW);
    assert.ok(open.includes('DTEND;TZID=Asia/Jerusalem:20261111T235900'));
  });

  test('UID from the event id; SEQUENCE the last update in seconds', () => {
    const lines = eventLines(event({ id: 'E-42', updatedAt: '2026-11-02T08:00:00.000Z' }), lookups, NOW);
    assert.ok(lines.includes('UID:E-42@calgraphsync'));
    assert.ok(lines.includes(`SEQUENCE:${Date.parse('2026-11-02T08:00:00.000Z') / 1000}`));
    const later = eventLines(event({ id: 'E-42', updatedAt: '2026-11-03T08:00:00.000Z' }), lookups, NOW);
    const sequence = (all: string[]) => Number(all.find((line) => line.startsWith('SEQUENCE:'))!.slice(9));
    assert.ok(sequence(later) > sequence(lines));
  });

  test('a struck-through status is CANCELLED; any other has no STATUS line', () => {
    assert.ok(eventLines(event({ status: 'בוטל' }), lookups, NOW).includes('STATUS:CANCELLED'));
    assert.ok(!eventLines(event({}), lookups, NOW).some((line) => line.startsWith('STATUS:')));
  });

  test('SUMMARY, LOCATION and DESCRIPTION: the description, a blank line, then unit/layer, category and status', () => {
    const full = event({ title: 'כנס, שנתי', location: 'אולם; קומה 2', description: 'פרטים\nנוספים' });
    assert.equal(icsDescription(full, lookups), 'פרטים\nנוספים\n\nמסגרת: מבצעים | קטגוריה: אירוע | סטטוס: מתוכנן');
    const lines = unfold(buildIcs([full], lookups, NOW));
    assert.ok(lines.includes('SUMMARY:כנס\\, שנתי'));
    assert.ok(lines.includes('LOCATION:אולם\\; קומה 2'));
    assert.ok(lines.includes('DESCRIPTION:פרטים\\nנוספים\\n\\nמסגרת: מבצעים | קטגוריה: אירוע | סטטוס: מתוכנן'));
    // No description: the line alone; a layer's event names its layer.
    assert.equal(icsDescription(event({ unitId: '', layerId: 'L-OUT' }), lookups), 'שכבה: גורם חיצוני | קטגוריה: אירוע | סטטוס: מתוכנן');
    // A holiday has no category nor status; no location: no LOCATION line.
    const holiday = event({ unitId: '', layerId: 'L-HOL', categoryId: '', status: '' });
    assert.equal(icsDescription(holiday, lookups), 'שכבה: חגים ומועדים');
    assert.ok(!eventLines(holiday, lookups, NOW).some((line) => line.startsWith('LOCATION')));
  });

  test('file names: characters a file name may not have are replaced; the month file', () => {
    assert.equal(icsFileName('ישיבה: 1/2 "חשוב"?'), 'ישיבה- 1-2 -חשוב--.ics');
    assert.equal(icsFileName('  שם.  '), 'שם.ics');
    assert.equal(icsFileName('***'), '---.ics');
    assert.equal(icsFileName(''), 'מופע.ics');
    assert.equal(bulkFileName('2026-11'), 'CalGraphSync-2026-11.ics');
  });
});

describe('Outlook (.ics) - the month on screen', () => {
  test('the list view\'s query: the filters, events crossing the month\'s edge included, holidays left out, internal only when shown', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      const holidays = await admin('POST', '/api/layers', { name: 'חגים ומועדים', color: '#d4a72c', kind: 'חגים' });
      const base = { categoryId: 'C-EVENT', startDate: '2026-11-10', endDate: '2026-11-10' };
      await admin('POST', '/api/events', { ...base, title: 'בחודש', unitId: ops.id });
      await admin('POST', '/api/events', { ...base, title: 'מאוקטובר', unitId: ops.id, startDate: '2026-10-28', endDate: '2026-11-02' });
      await admin('POST', '/api/events', { ...base, title: 'לדצמבר', unitId: ops.id, startDate: '2026-11-29', endDate: '2026-12-03' });
      await admin('POST', '/api/events', { ...base, title: 'בדצמבר', unitId: ops.id, startDate: '2026-12-05', endDate: '2026-12-05' });
      await admin('POST', '/api/events', { ...base, title: 'אחר', unitId: hr.id });
      await admin('POST', '/api/events', { ...base, title: 'פנימי', unitId: ops.id, internal: true });
      await admin('POST', '/api/events', { ...base, title: 'חג', unitId: '', layerId: holidays.id, categoryId: '' });

      const layers = map<Layer>(await admin('GET', '/api/layers'));
      const { first, last } = monthBounds('2026-11');
      const month = async (filters: Filters) => {
        const params = filterParams(filters);
        params.set('from', first);
        params.set('to', last);
        const found: CalendarEvent[] = await admin('GET', `/api/events?${params}`);
        return bulkEvents(found, layers).map((item) => item.title).sort();
      };
      assert.deepEqual(await month(NO_FILTERS), ['אחר', 'בחודש', 'לדצמבר', 'מאוקטובר'].sort());
      assert.deepEqual(await month({ ...NO_FILTERS, local: true, shared: true }), ['אחר', 'בחודש', 'לדצמבר', 'מאוקטובר', 'פנימי'].sort());
      assert.deepEqual(await month({ ...NO_FILTERS, units: [hr.id] }), ['אחר']);

      // The real statuses: "בוטל" is struck through, so cancelled in Outlook.
      const statuses: Status[] = await admin('GET', '/api/statuses');
      const cancelled = statuses.find((status) => status.strike)!;
      const event = await admin('POST', '/api/events', { ...base, title: 'מבוטל', unitId: ops.id, status: cancelled.name });
      const real: IcsLookups = { units: map<Unit>(await admin('GET', '/api/units')), layers, categories: map<Category>(await admin('GET', '/api/categories')), statuses };
      const lines = unfold(buildIcs([event], real, NOW));
      assert.ok(lines.includes('STATUS:CANCELLED'));
      assert.ok(lines.includes(`UID:${event.id}@calgraphsync`));
    } finally {
      await site.close();
    }
  });
});
