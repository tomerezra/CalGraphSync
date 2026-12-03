// SharePoint version only: the stays ("תעסוקה") in the monthly and weekly calendar are never printed
// (user, 3.12: a month with many stays printed as an empty grid).
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { OCCUPANCY_CATEGORY_ID, printedOnScreen, showStays, stayDisplay, stayEvent } from '../client/src/stayEvents.ts';
import type { Space, Stay, Unit } from '../client/src/types.ts';
import { readComponent } from './source.ts';

const OCC = OCCUPANCY_CATEGORY_ID;
const unit = (id: string, parentId = ''): Unit => ({ id, name: id, parentId, color: '#cf222e', order: 0 }) as Unit;
const UNITS = [unit('T1'), unit('G11', 'T1'), unit('T2')];
const SPACES: Space[] = [{ id: 'N', name: 'צפון', unitId: 'T1', classification: 'ציבורי', active: true }];
const stay = (id: string): Stay => ({
  id, plan: 'approved', spaceId: 'N', unitId: 'G11', start: '2031-03-01', end: '2031-03-31',
  version: 1, updatedAt: '2031-01-01T00:00:00.000Z', updatedBy: 'admin',
});

describe('the stays are never printed (SharePoint version)', () => {
  test('hidden on paper and back after, as their view draws them', () => {
    assert.equal(stayDisplay(undefined, false, true), 'none');
    assert.equal(stayDisplay('bar', true, true), 'none');
    assert.equal(stayDisplay('edges', false, true), 'none');
    assert.equal(stayDisplay(undefined, false, false), 'block');
    // The month: "תחילת"/"סיום"; the week: one bar.
    assert.deepEqual([stayDisplay('edges', false, false), stayDisplay('bar', false, false)], ['block', 'none']);
    assert.deepEqual([stayDisplay('edges', true, false), stayDisplay('bar', true, false)], ['none', 'block']);

    const source = stayEvent(stay('S1'), UNITS, SPACES);
    const drawn = (extendedProps: object) => {
      const props: Record<string, string> = {};
      return { extendedProps, props, setProp: (name: string, value: string) => { props[name] = value; } };
    };
    const events = [
      drawn({ source }), drawn({ source, longForm: 'edges' }), drawn({ source, longForm: 'bar' }),
      // A real event and a holiday tint: never touched.
      drawn({ source: { ...source, stay: undefined, id: 'E1' } }), drawn({}),
    ];
    showStays(events as any, false, true);
    assert.deepEqual(events.map((event) => event.props.display), ['none', 'none', 'none', undefined, undefined]);
    showStays(events as any, false, false);
    assert.deepEqual(events.map((event) => event.props.display), ['block', 'block', 'none', undefined, undefined]);
  });

  test('the legend on paper leaves out "תעסוקה"; on screen it stays', () => {
    const shown = { units: new Set(['G11']), layers: new Set<string>(), categories: new Set(['C-EVENT', OCC]) };
    assert.equal(printedOnScreen(shown, false), shown);
    const printed = printedOnScreen(shown, true);
    assert.deepEqual([...printed.categories], ['C-EVENT']);
    assert.deepEqual([...printed.units], ['G11']);
    // The screen's own is not changed.
    assert.ok(shown.categories.has(OCC));
  });

  test('the calendar hides them before laying the page out, in the week column too, and when loaded while printing', () => {
    const calendar = readComponent('MonthCalendar.tsx').replace(/\s+/g, ' ');
    // beforeprint/afterprint: the stays and the legend, then the layout.
    assert.match(calendar, /printingRef\.current = forPrint;/);
    assert.match(calendar, /onScreenChangeRef\.current\(printedOnScreen\(lastOnScreen\.current, forPrint\)\)/);
    assert.match(calendar, /showStays\(api\.getEvents\(\), weekMode\.current, forPrint\)/);
    assert.ok(calendar.indexOf('showStays(api.getEvents()') < calendar.indexOf('relayout(); // SharePoint version only'));
    // The week column on paper has no stay.
    assert.match(calendar, /weekItems\(columnItems, sunday, \(item\) => !\(printing && isStayEvent\(item\.source\)\)\)/);
    // Loaded while printing: hidden from the start.
    assert.match(calendar, /stayDisplay\(input\.extendedProps\?\.longForm, inWeek, printingRef\.current\)/);
    assert.match(calendar, /onScreenChange\(printedOnScreen\(shown, printingRef\.current\)\)/);
  });
});
