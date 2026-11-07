// The week column of the month view (SharePoint version): which events each week lists, in what
// order, and how many fit before "+N נוספים". The logic is in client/src/weekColumn.ts.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { weekNumberOfRow } from '../client/src/dates.ts';
import { drawnAsEdges } from '../client/src/legend.ts';
import type { CalendarEvent, Category } from '../client/src/types.ts';
import { moreLabel, weekFit, weekItems, weekStarts } from '../client/src/weekColumn.ts';

let next = 0;
function event(fields: Partial<CalendarEvent>): CalendarEvent {
  return {
    id: `E${++next}`, title: 'מופע', startDate: '2026-11-01', endDate: '2026-11-01', startTime: '', endTime: '',
    unitId: 'U-A', layerId: '', categoryId: 'C-TRAIN', location: '', description: '', status: 'מתוכנן',
    showInGraph: false, blockedUnits: '', locked: false, createdBy: 'admin', createdAt: '', updatedBy: 'admin',
    updatedAt: '', version: 1, ...fields,
  };
}

const training: Category = { id: 'C-TRAIN', name: 'הכשרה', color: '#2da44e', edgesOnly: true, colorsDay: false };
const plain: Category = { id: 'C-1', name: 'אירוע', color: '#2da44e', edgesOnly: false, colorsDay: false };
const categories = new Map([[training.id, training], [plain.id, plain]]);
const inColumn = (e: CalendarEvent) => drawnAsEdges(e, categories.get(e.categoryId));
const titles = (events: CalendarEvent[]) => events.map((e) => e.title);

describe('week column: which events each week lists', () => {
  // November 2026: the rows start on Sundays 1.11, 8.11, 15.11, 22.11 and 29.11.
  const course = event({ title: 'קורס', startDate: '2026-11-04', endDate: '2026-11-20' });

  test('a "תחילת/סיום" event is in every week it runs in, its first and last weeks included', () => {
    assert.deepEqual(titles(weekItems([course], '2026-11-01', inColumn)), ['קורס']);
    assert.deepEqual(titles(weekItems([course], '2026-11-08', inColumn)), ['קורס']);
    assert.deepEqual(titles(weekItems([course], '2026-11-15', inColumn)), ['קורס']);
    assert.deepEqual(titles(weekItems([course], '2026-11-22', inColumn)), []);
    assert.deepEqual(titles(weekItems([course], '2026-10-25', inColumn)), []);
  });

  test('the edges of a week: starting on its Saturday or ending on its Sunday counts', () => {
    const fromSaturday = event({ title: 'משבת', startDate: '2026-11-07', endDate: '2026-11-12' });
    const toSunday = event({ title: 'עד ראשון', startDate: '2026-10-26', endDate: '2026-11-01' });
    assert.deepEqual(titles(weekItems([fromSaturday, toSunday], '2026-11-01', inColumn)), ['עד ראשון', 'משבת']);
    assert.deepEqual(titles(weekItems([fromSaturday, toSunday], '2026-11-08', inColumn)), ['משבת']);
  });

  test('only events drawn as markers: 3 days or another category is a bar in the days', () => {
    const threeDays = event({ title: 'שלושה ימים', startDate: '2026-11-02', endDate: '2026-11-04' });
    const fourDays = event({ title: 'ארבעה ימים', startDate: '2026-11-02', endDate: '2026-11-05' });
    const otherCategory = event({ title: 'כנס', categoryId: 'C-1', startDate: '2026-11-02', endDate: '2026-11-10' });
    const timed = event({ title: 'עם שעות', startDate: '2026-11-02', endDate: '2026-11-05', startTime: '23:00', endTime: '01:00' });
    assert.deepEqual(titles(weekItems([threeDays, fourDays, otherCategory, timed], '2026-11-01', inColumn)), ['ארבעה ימים', 'עם שעות']);
  });

  test('ordered by start date, then by title', () => {
    const events = [
      event({ title: 'ב', startDate: '2026-11-03', endDate: '2026-11-12' }),
      event({ title: 'ג', startDate: '2026-10-20', endDate: '2026-11-02' }),
      event({ title: 'א', startDate: '2026-11-03', endDate: '2026-11-09' }),
    ];
    assert.deepEqual(titles(weekItems(events, '2026-11-01', inColumn)), ['ג', 'א', 'ב']);
  });
});

describe('week column: fitting the fixed height of a week', () => {
  test('all fit: no "+N"', () => {
    assert.equal(weekFit(3, 66, 22), 3);
    assert.equal(weekFit(0, 10, 22), 0);
  });

  test('too many: one line is kept for "+N נוספים"', () => {
    // Room for 4 lines: 3 items and the link.
    assert.equal(weekFit(6, 90, 22), 3);
    assert.equal(weekFit(5, 88, 22), 3);
    // Room for less than two lines: only the link.
    assert.equal(weekFit(4, 30, 22), 0);
    assert.equal(weekFit(4, 0, 22), 0);
    // The link is shorter than an item: its own height is kept for it.
    assert.equal(weekFit(3, 61, 21, 19), 2);
    assert.equal(weekFit(3, 60, 21, 19), 1);
    assert.equal(moreLabel(3), '+3 נוספים');
  });

  test('before anything is measured, everything is shown', () => {
    assert.equal(weekFit(7, 0, 0), 7);
  });
});

describe('week column: the rows and their numbers', () => {
  test('one row per week of the view', () => {
    assert.deepEqual(weekStarts('2026-11-01', '2026-12-06'), ['2026-11-01', '2026-11-08', '2026-11-15', '2026-11-22', '2026-11-29']);
  });

  test('numbered like Outlook with Israeli settings: Sunday to Saturday, week 1 holds January 1', () => {
    assert.equal(weekNumberOfRow('2026-11-01'), 45);
    // The row of 2026-12-27 holds 2027-01-01, so it is week 1 of 2027; 2026 has no week 53.
    assert.equal(weekNumberOfRow('2026-12-20'), 52);
    assert.equal(weekNumberOfRow('2026-12-27'), 1);
    assert.equal(weekNumberOfRow('2027-01-03'), 2);
    // 2028 starts on a Saturday, so its last full row is week 53.
    assert.equal(weekNumberOfRow('2027-12-26'), 1);
    assert.equal(weekNumberOfRow('2028-12-24'), 53);
    assert.equal(weekNumberOfRow('2028-12-31'), 1);
    // A year that starts on a Sunday: week 1 starts on January 1 itself.
    assert.equal(weekNumberOfRow('2023-01-01'), 1);
    assert.equal(weekNumberOfRow('2022-12-25'), 53);
  });
});
