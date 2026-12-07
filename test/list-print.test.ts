// The list view and print (SharePoint version only): grouping by day, events of several days,
// events carried in from the month before, the filters, the print header, and the details chooser
// kept in the browser.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { monthBounds, shiftMonth } from '../client/src/dates.ts';
import { DEFAULT_DETAILS, DETAILS, readDetails, writeDetails } from '../client/src/listDetails.ts';
import { dayTitle, eventCount, groupByDay, monthTitle, rangeLabel, timeLabel } from '../client/src/listView.ts';
import { dayMaxEventsFor, describeFilters, filterLine, printedAt } from '../client/src/printHeader.ts';
import type { Filters } from '../client/src/filters.ts';
import type { CalendarEvent } from '../client/src/types.ts';
import { folderSite } from './sites.ts';

const NONE: Filters = {
  units: [], hideUnits: [], hideOwn: [], unitsExact: false, categories: [], hideCategories: [],
  statuses: [], hideStatuses: [], layers: [], hideLayers: [], local: false, shared: false, hideSeniors: false, hidePublic: false, q: '',
};

let next = 0;
function event(fields: Partial<CalendarEvent>): CalendarEvent {
  return {
    id: `E${++next}`, title: 'מופע', startDate: '2026-10-01', endDate: '2026-10-01', startTime: '', endTime: '',
    unitId: 'U-ROOT', layerId: '', categoryId: 'C-EVENT', location: '', description: '', status: 'מתוכנן',
    showInGraph: false, blockedUnits: '', locked: false, createdBy: 'admin', createdAt: '', updatedBy: 'admin',
    updatedAt: '', version: 1, ...fields,
  };
}

const HOLIDAY_LAYER = 'L-HOL';
const isHoliday = (e: CalendarEvent) => e.layerId === HOLIDAY_LAYER;
const titlesByDay = (days: ReturnType<typeof groupByDay>) =>
  days.map((day) => [day.date, day.rows.map((row) => row.event.title), day.holidays.map((h) => h.title)]);

describe('list view: grouping by day', () => {
  test('days in order, events by hour (all-day first), each day only once', () => {
    const days = groupByDay(
      [
        event({ title: 'צהריים', startDate: '2026-10-22', endDate: '2026-10-22', startTime: '13:00', endTime: '14:00' }),
        event({ title: 'בוקר', startDate: '2026-10-22', endDate: '2026-10-22', startTime: '09:00', endTime: '10:00' }),
        event({ title: 'כל היום', startDate: '2026-10-22', endDate: '2026-10-22' }),
        event({ title: 'מוקדם', startDate: '2026-10-04', endDate: '2026-10-04' }),
      ],
      '2026-10',
      isHoliday,
    );
    assert.deepEqual(titlesByDay(days), [
      ['2026-10-04', ['מוקדם'], []],
      ['2026-10-22', ['כל היום', 'בוקר', 'צהריים'], []],
    ]);
    assert.equal(eventCount(days), 4);
  });

  test('an event of several days is listed once, on its first day, with its range', () => {
    const days = groupByDay([event({ title: 'סמינר', startDate: '2026-10-11', endDate: '2026-10-13' })], '2026-10', isHoliday);
    assert.deepEqual(titlesByDay(days), [['2026-10-11', ['סמינר'], []]]);
    assert.equal(rangeLabel('2026-10-11', '2026-10-13'), '11/10/2026 – 13/10/2026 · 3 ימים');
  });

  test('an event that started in the month before is listed first on the month\'s first day', () => {
    const days = groupByDay(
      [
        event({ title: 'של הראשון', startDate: '2026-10-01', endDate: '2026-10-01', startTime: '08:00' }),
        event({ title: 'נמשך', startDate: '2026-09-28', endDate: '2026-10-03' }),
        event({ title: 'נמשך עוד יותר', startDate: '2026-09-20', endDate: '2026-11-02' }),
        event({ title: 'נגמר בספטמבר', startDate: '2026-09-20', endDate: '2026-09-30' }),
        event({ title: 'בנובמבר', startDate: '2026-11-01', endDate: '2026-11-01' }),
      ],
      '2026-10',
      isHoliday,
    );
    assert.deepEqual(titlesByDay(days), [['2026-10-01', ['נמשך עוד יותר', 'נמשך', 'של הראשון'], []]]);
    assert.deepEqual(days[0].rows.map((row) => row.carried), [true, true, false]);
  });

  test('holidays go beside the heading of each of their days in the month, and are not counted', () => {
    const days = groupByDay(
      [
        event({ title: 'סוכות', layerId: HOLIDAY_LAYER, unitId: '', categoryId: '', startDate: '2026-09-30', endDate: '2026-10-02' }),
        event({ title: 'ישיבה', startDate: '2026-10-02', endDate: '2026-10-02' }),
      ],
      '2026-10',
      isHoliday,
    );
    assert.deepEqual(titlesByDay(days), [
      ['2026-10-01', [], ['סוכות']],
      ['2026-10-02', ['ישיבה'], ['סוכות']],
    ]);
    assert.equal(eventCount(days), 1);
  });

  test('labels: range, hours, day and month', () => {
    assert.equal(rangeLabel('2026-10-05', '2026-10-05'), '', 'one day: no date, the day heading shows it');
    assert.equal(rangeLabel('2026-10-05', '2026-10-06'), '05/10/2026 – 06/10/2026 · יומיים');
    assert.equal(rangeLabel('2026-09-28', '2026-10-02'), '28/09/2026 – 02/10/2026 · 5 ימים');
    assert.equal(rangeLabel('2026-12-30', '2027-01-02'), '30/12/2026 – 02/01/2027 · 4 ימים');
    assert.equal(timeLabel({ startTime: '', endTime: '' }), 'כל היום');
    assert.equal(timeLabel({ startTime: '09:00', endTime: '11:00' }), '09:00–11:00');
    assert.equal(timeLabel({ startTime: '09:00', endTime: '' }), '09:00');
    assert.equal(dayTitle('2026-10-04'), 'יום א׳, 04/10/2026');
    assert.equal(monthTitle('2026-10'), 'אוקטובר 2026');
    assert.deepEqual(monthBounds('2026-02'), { first: '2026-02-01', last: '2026-02-28' });
    assert.deepEqual(monthBounds('2028-02'), { first: '2028-02-01', last: '2028-02-29' });
    assert.equal(shiftMonth('2026-12', 1), '2027-01');
    assert.equal(shiftMonth('2026-01', -1), '2025-12');
  });
});

describe('list view: the details chooser kept in the browser', () => {
  const memory = () => {
    const map = new Map<string, string>();
    return { map, storage: () => ({ getItem: (k: string) => map.get(k) ?? null, setItem: (k: string, v: string) => void map.set(k, v) }) };
  };

  test('nothing kept yet: the defaults', () => {
    assert.deepEqual(readDetails('U1', memory().storage), DEFAULT_DETAILS);
    assert.deepEqual(DEFAULT_DETAILS, ['time', 'unit', 'category', 'status', 'location']);
  });

  test('a choice is kept per user, in the usual order; visitors share one', () => {
    const { storage } = memory();
    writeDetails('U1', ['createdBy', 'time', 'description'], storage);
    writeDetails('U2', [], storage);
    writeDetails(null, ['status'], storage);
    assert.deepEqual(readDetails('U1', storage), ['time', 'description', 'createdBy']);
    // Everything unticked stays so (title and date still show).
    assert.deepEqual(readDetails('U2', storage), []);
    assert.deepEqual(readDetails(undefined, storage), ['status']);
    assert.deepEqual(readDetails('U3', storage), DEFAULT_DETAILS);
  });

  test('blocked or unreadable storage falls back to the defaults, and writing never throws', () => {
    const blocked = () => {
      throw new Error('SecurityError');
    };
    assert.deepEqual(readDetails('U1', blocked), DEFAULT_DETAILS);
    assert.doesNotThrow(() => writeDetails('U1', ['time'], blocked));
    const throwing = () => ({
      getItem: () => {
        throw new Error('denied');
      },
      setItem: () => {
        throw new Error('QuotaExceededError');
      },
    });
    assert.deepEqual(readDetails('U1', throwing), DEFAULT_DETAILS);
    assert.doesNotThrow(() => writeDetails('U1', ['time'], throwing));

    const { map, storage } = memory();
    for (const bad of ['not json', '{"time":true}', '"time"', 'null']) {
      map.set('calgraphsync-list-details-U1', bad);
      assert.deepEqual(readDetails('U1', storage), DEFAULT_DETAILS, bad);
    }
    // Unknown details (say, from a later version) are left out.
    map.set('calgraphsync-list-details-U1', '["status","colour",3,"time"]');
    assert.deepEqual(readDetails('U1', storage), ['time', 'status']);
  });
});

describe('print header', () => {
  const names = {
    units: new Map([['U1', { name: 'מבצעים' }], ['U2', { name: 'צוות' }]]),
    categories: new Map([['C1', { name: 'הדרכה' }]]),
    layers: new Map([['L1', { name: 'חגים' }]]),
  };

  test('says which filters are on, by name', () => {
    assert.equal(filterLine(NONE, names), 'ללא - כל המופעים');
    assert.deepEqual(
      describeFilters({ ...NONE, q: 'כנס', hideOwn: ['U1', 'U2'], hideCategories: ['C1'], hideStatuses: ['בוטל'], hideLayers: ['L1'], local: true, shared: true }, names),
      ['חיפוש: "כנס"', 'שכבות מוסתרות: חגים', 'מסגרות מוסתרות: מבצעים, צוות', 'קטגוריות מוסתרות: הדרכה', 'סטטוסים מוסתרים: בוטל', 'כולל מופעים מקומיים ומשותפים'],
    );
    // Each box alone.
    assert.equal(filterLine({ ...NONE, local: true }, names), 'כולל מופעים מקומיים');
    assert.equal(filterLine({ ...NONE, shared: true }, names), 'כולל מופעים משותפים');
    // A link from before still chooses; a מסגרת no longer known is "מסגרת שנמחקה", never its id.
    assert.equal(filterLine({ ...NONE, units: ['U1', 'U9'] }, names), 'מסגרות: מבצעים, מסגרת שנמחקה');
    // "Exact" alone, with no unit filter, filters nothing.
    assert.equal(filterLine({ ...NONE, unitsExact: true }, names), 'ללא - כל המופעים');
  });

  test('the printed month shows every event of a day; the screen shows as many as fit in the day', () => {
    assert.equal(dayMaxEventsFor(false), true);
    assert.equal(dayMaxEventsFor(true), false);
  });

  test('the "who added it" detail is worded as in the details window', () => {
    assert.equal(DETAILS.find((detail) => detail.key === 'createdBy')?.label, 'נוסף על ידי');
  });

  test('the time of printing, in Israel time', () => {
    assert.equal(printedAt(new Date('2026-10-22T11:05:00.000Z')), '22/10/2026 14:05');
  });
});

describe('list view on the SharePoint version', () => {
  test('the month\'s events with the filters on, carried-in events, internal events only when shown, and who created them', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      await admin('POST', '/api/events', { title: 'מספטמבר', startDate: '2026-09-28', endDate: '2026-10-02', unitId: ops.id, categoryId: 'C-EVENT' });
      await admin('POST', '/api/events', { title: 'של המבצעים', startDate: '2026-10-05', endDate: '2026-10-05', unitId: ops.id, categoryId: 'C-EVENT' });
      await admin('POST', '/api/events', { title: 'של משאבי אנוש', startDate: '2026-10-05', endDate: '2026-10-05', unitId: hr.id, categoryId: 'C-EVENT' });
      await admin('POST', '/api/events', { title: 'פנימי', startDate: '2026-10-07', endDate: '2026-10-07', unitId: hr.id, categoryId: 'C-EVENT', internal: true });
      await admin('POST', '/api/events', { title: 'בנובמבר', startDate: '2026-11-01', endDate: '2026-11-01', unitId: ops.id, categoryId: 'C-EVENT' });

      const { first, last } = monthBounds('2026-10');
      const list = async (query: string) => {
        const events = await site.visitor()('GET', `/api/events?from=${first}&to=${last}&${query}`);
        return titlesByDay(groupByDay(events, '2026-10', () => false));
      };

      // A visitor who is not logged in: the internal event is not listed (nor printed) unless chosen.
      assert.deepEqual(await list(''), [
        ['2026-10-01', ['מספטמבר'], []],
        ['2026-10-05', ['של המבצעים', 'של משאבי אנוש'], []],
      ]);
      assert.deepEqual(await list('internal=1'), [
        ['2026-10-01', ['מספטמבר'], []],
        ['2026-10-05', ['של המבצעים', 'של משאבי אנוש'], []],
        ['2026-10-07', ['פנימי'], []],
      ]);
      // The usual filters decide what is listed.
      assert.deepEqual(await list(`hideUnits=${ops.id}`), [['2026-10-05', ['של משאבי אנוש'], []]]);
      assert.deepEqual(await list(`q=${encodeURIComponent('מספטמבר')}`), [['2026-10-01', ['מספטמבר'], []]]);

      // "Created by" is shown by full name.
      const [one] = await site.visitor()('GET', `/api/events?from=2026-10-05&to=2026-10-05&hideUnits=${ops.id}`);
      assert.equal(one.createdBy, 'admin');
      assert.equal(one.createdByName, 'מנהל');
      const fetched = await site.visitor()('GET', `/api/events/${one.id}`);
      assert.equal(fetched.createdByName, 'מנהל');
      // Added when read, never saved.
      const files = (await fs.readdir(site.dataDir!)).filter((name) => name.startsWith('calendar-events-'));
      assert.ok(files.length > 0);
      for (const name of files) assert.ok(!(await fs.readFile(path.join(site.dataDir!, name), 'utf8')).includes('createdByName'), name);
    } finally {
      await site.close();
    }
  });
});
