// The search across all dates (the panel under the search box; SharePoint version only): every event
// of any date that passes the filters on screen, matched in the title and description (not the
// location). The rows are in client/src/searchRows.ts, the query is filterParams in filters.ts.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { filterParams, type Filters, NO_FILTERS } from '../client/src/filters.ts';
import { searchable, searchRows } from '../client/src/searchRows.ts';
import type { CalendarEvent, Layer, Unit } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD } from './sites.ts';

let next = 0;
function event(fields: Partial<CalendarEvent>): CalendarEvent {
  next += 1;
  return {
    id: `E-${next}`, title: `מופע ${next}`, startDate: '2026-11-07', endDate: '2026-11-07', startTime: '', endTime: '',
    unitId: 'U-OPS', layerId: '', categoryId: 'C-EVENT', location: '', description: '', status: 'מתוכנן',
    showInGraph: false, blockedUnits: '', locked: false, internal: false, version: 1,
    ...fields,
  } as CalendarEvent;
}
const LOOKUPS = {
  units: new Map([['U-OPS', { id: 'U-OPS', name: 'מבצעים', color: '#cf222e' } as Unit]]),
  layers: new Map([
    ['L-H', { id: 'L-H', name: 'חגים', color: '#8250df', kind: 'חגים' } as Layer],
    ['L-V', { id: 'L-V', name: 'גורם חיצוני', color: '#1a7f37', kind: 'מופעים' } as Layer],
  ]),
};

describe('search across all dates - the rows', () => {
  test('from two characters, spaces at the ends not counted', () => {
    assert.equal(searchable('א'), false);
    assert.equal(searchable(' א  '), false);
    assert.equal(searchable('אב'), true);
  });

  test('by start date, past rows marked, the first row from today found; a running event counts as from today', () => {
    const today = '2026-11-07';
    const rows = searchRows(
      [
        event({ id: 'later', startDate: '2027-01-10', endDate: '2027-01-12' }),
        event({ id: 'old', startDate: '2025-03-01', endDate: '2025-03-01' }),
        event({ id: 'running', startDate: '2026-11-05', endDate: '2026-11-09' }),
        event({ id: 'ended', startDate: '2026-11-01', endDate: '2026-11-06' }),
        event({ id: 'same-day-later', startDate: '2026-11-05', endDate: '2026-11-05', startTime: '10:00' }),
      ],
      today,
      LOOKUPS,
    );
    assert.deepEqual(rows.rows.map((row) => row.event.id), ['old', 'ended', 'running', 'same-day-later', 'later']);
    assert.deepEqual(rows.rows.map((row) => row.past), [true, true, false, true, false]);
    assert.equal(rows.fromToday, 2);
    assert.equal(rows.total, 5);
    assert.equal(rows.more, 0);
    assert.equal(rows.rows[0].dates, '01/03/2025');
    assert.equal(rows.rows[4].dates, '10/01/2027 – 12/01/2027');
  });

  test('nothing from today: no row is the first from today', () => {
    const rows = searchRows([event({ startDate: '2020-01-01', endDate: '2020-01-02' })], '2026-11-07', LOOKUPS);
    assert.equal(rows.fromToday, -1);
    assert.equal(searchRows([], '2026-11-07', LOOKUPS).fromToday, -1);
  });

  test('at most 100 rows around today: up to 50 before the first from today, the other side fills; the rest counted', () => {
    // `past` events ending day by day in 2025, then `coming` events from today on, in date order.
    const day = (base: string, i: number) => new Date(Date.parse(base) + i * 86_400_000).toISOString().slice(0, 10);
    const list = (past: number, coming: number) => [
      ...Array.from({ length: past }, (_, i) => event({ id: `p${i}`, startDate: day('2025-01-01', i), endDate: day('2025-01-01', i) })),
      ...Array.from({ length: coming }, (_, i) => event({ id: `c${i}`, startDate: day('2026-11-07', i), endDate: day('2026-11-07', i) })),
    ];
    const shape = (past: number, coming: number) => {
      const found = searchRows(list(past, coming), '2026-11-07', LOOKUPS);
      return { rows: found.rows.length, first: found.rows[0]?.event.id, last: found.rows.at(-1)?.event.id, fromToday: found.fromToday, more: found.more, total: found.total };
    };
    // Both sides long: 50 and 50, cut on both sides.
    assert.deepEqual(shape(80, 70), { rows: 100, first: 'p30', last: 'c49', fromToday: 50, more: 50, total: 150 });
    // Few before today: the rows after fill in.
    assert.deepEqual(shape(10, 120), { rows: 100, first: 'p0', last: 'c89', fromToday: 10, more: 30, total: 130 });
    // Few from today: the rows before fill in.
    assert.deepEqual(shape(125, 5), { rows: 100, first: 'p30', last: 'c4', fromToday: 95, more: 30, total: 130 });
    // Nothing from today: the last 100.
    assert.deepEqual(shape(130, 0), { rows: 100, first: 'p30', last: 'p129', fromToday: -1, more: 30, total: 130 });
    // Nothing before today: the first 100.
    assert.deepEqual(shape(0, 130), { rows: 100, first: 'c0', last: 'c99', fromToday: 0, more: 30, total: 130 });
    // Fewer than 100: all of them.
    assert.deepEqual(shape(30, 20), { rows: 50, first: 'p0', last: 'c19', fromToday: 30, more: 0, total: 50 });
  });

  test('the owner is the event\'s unit, or its layer (a holidays layer drawn as one)', () => {
    const rows = searchRows(
      [
        event({ id: 'u', startDate: '2026-01-01', endDate: '2026-01-01' }),
        event({ id: 'v', startDate: '2026-01-02', endDate: '2026-01-02', unitId: '', layerId: 'L-V' }),
        event({ id: 'h', startDate: '2026-01-03', endDate: '2026-01-03', unitId: '', layerId: 'L-H' }),
      ],
      '2026-11-07',
      LOOKUPS,
    );
    assert.deepEqual(
      rows.rows.map(({ owner, color, swatch }) => ({ owner, color, swatch })),
      [
        { owner: 'מבצעים', color: '#cf222e', swatch: 'unit' },
        { owner: 'גורם חיצוני', color: '#1a7f37', swatch: 'layer' },
        { owner: 'חגים', color: '#8250df', swatch: 'holiday' },
      ],
    );
  });
});

describe('search across all dates - the query (no server)', () => {
  test('every date; title and description, not location; the filters, the internal rule; not the recycle bin', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      const outside = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
      await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
      await admin('POST', '/api/users', { username: 'team', fullName: 'עורך צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
      await admin('POST', '/api/users', { username: 'hr-editor', fullName: 'עורכת משאבי אנוש', password: PASSWORD, role: EDITOR, unitId: hr.id });
      const opsEditor = site.visitor();
      await opsEditor.login('ops');

      const on = (startDate: string, endDate = startDate) => ({ startDate, endDate, categoryId: 'C-EVENT' });
      await admin('POST', '/api/events', { ...on('2024-02-10'), title: 'תרגיל ישן', unitId: ops.id });
      await admin('POST', '/api/events', { ...on('2028-06-01', '2028-06-03'), title: 'רחוק', description: 'כולל תרגיל לילה', unitId: team.id });
      await admin('POST', '/api/events', { ...on('2026-11-20'), title: 'אחר', location: 'שטח תרגיל', unitId: hr.id });
      await admin('POST', '/api/events', { ...on('2027-03-03'), title: 'תרגיל משאבי אנוש', unitId: hr.id, categoryId: 'C-TRAINING' });
      await admin('POST', '/api/events', { ...on('2026-12-01'), title: 'תרגיל משותף', layerId: outside.id });
      await opsEditor('POST', '/api/events', { ...on('2027-05-05'), title: 'תרגיל פנימי', unitId: ops.id, internal: true });
      const binned = await admin('POST', '/api/events', { ...on('2026-11-25'), title: 'תרגיל שנמחק', unitId: ops.id });
      await admin('DELETE', `/api/events/${binned.id}`);

      const titles = async (api: any, changes: Partial<Filters>) =>
        (await api('GET', `/api/events?${filterParams({ ...NO_FILTERS, ...changes })}`)).map((found: any) => found.title).sort();
      const shows = async (api: any, changes: Partial<Filters>, expected: string[]) =>
        assert.deepEqual(await titles(api, changes), [...expected].sort());

      // Not logged in: every date, the title or the description; the location does not count.
      const visitor = site.visitor();
      await shows(visitor, { q: 'תרגיל' }, ['תרגיל ישן', 'רחוק', 'תרגיל משאבי אנוש', 'תרגיל משותף']);
      // The filters on screen hold here too.
      await shows(visitor, { q: 'תרגיל', hideUnits: [ops.id] }, ['תרגיל משאבי אנוש', 'תרגיל משותף']);
      await shows(visitor, { q: 'תרגיל', hideUnits: [ops.id], unitsExact: true }, ['רחוק', 'תרגיל משאבי אנוש', 'תרגיל משותף']);
      await shows(visitor, { q: 'תרגיל', hideCategories: ['C-TRAINING'] }, ['תרגיל ישן', 'רחוק', 'תרגיל משותף']);
      await shows(visitor, { q: 'תרגיל', hideLayers: [outside.id] }, ['תרגיל ישן', 'רחוק', 'תרגיל משאבי אנוש']);
      // An internal event: its own unit and the units beneath see it; a unit above or in another
      // branch, the administrator and a visitor only when asking for internal events.
      const internal = 'תרגיל פנימי';
      await shows(visitor, { q: internal }, []);
      await shows(visitor, { q: internal, local: true, shared: true }, [internal]);
      await shows(opsEditor, { q: internal }, [internal]);
      const teamEditor = site.visitor();
      await teamEditor.login('team');
      await shows(teamEditor, { q: internal }, [internal]);
      const hrEditor = site.visitor();
      await hrEditor.login('hr-editor');
      await shows(hrEditor, { q: internal }, []);
      await shows(admin, { q: internal }, []);
      await shows(admin, { q: internal, local: true, shared: true }, [internal]);
      // The recycle bin is never searched.
      await shows(admin, { q: 'שנמחק', local: true, shared: true }, []);
    } finally {
      await site.close();
    }
  });
});
