// SharePoint version only, "תעסוקה" package 3: the approved plan's stays in the monthly and weekly
// calendar, as read-only pseudo-events of the fixed pseudo-category "תעסוקה" (stayEvents.ts), drawn
// like a category with "רק תחילה וסיום"; never a draft; never in the list, the search, the exports
// or the "מופעים" graph (they read the events only).
import assert from 'node:assert/strict';
import { after, before, describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import { drawnAsEdges, EDGES_MIN_DAYS } from '../client/src/legend.ts';
import { weekItems } from '../client/src/weekColumn.ts';
import { NO_FILTERS, type Filters } from '../client/src/filters.ts';
import { clashText, durationChoices, quotedSpace } from '../client/src/occupancyRules.ts';
import {
  calendarCard, isStayEvent, OCCUPANCY_CATEGORY, occupancyCategory, OCCUPANCY_CATEGORY_ID, OCCUPANCY_COLOR, stayEvent, stayEvents, stayTitle, withOccupancyCategory,
} from '../client/src/stayEvents.ts';
import { Database } from '../client/src/files/database.ts';
import { FolderStorage } from '../client/src/files/storage.ts';
import type { Space, Stay, Unit } from '../client/src/types.ts';
import { COLOR_TABLE } from '../client/src/palette.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';
import { readComponent } from './source.ts';

/** A file of client/src (a screen split over several files: all of them, see PARTS). */
const read = (file: string) => readComponent(file);

const unit = (id: string, parentId = '', name = id): Unit =>
  ({ id, name, parentId, color: '#ff4a4b', order: 1, icon: '', schedulable: true });
// Two branches: T1 > G11 > P1, and T2 > G12.
const UNITS: Unit[] = [unit('T1', '', 'חטיבה 7'), unit('G11', 'T1', 'גדוד 11'), unit('P1', 'G11', 'פלוגה א'), unit('T2', '', 'חטיבה 8'), unit('G12', 'T2', 'גדוד 12')];
const SPACES: Space[] = [
  { id: 'N', name: 'צפון', unitId: 'T1', classification: 'ציבורי', active: true },
  { id: 'S', name: 'דרום', unitId: 'T2', classification: 'ציבורי', active: true },
];
let seq = 0;
const stay = (fields: Partial<Stay>): Stay => ({
  id: `S${(seq += 1)}`, plan: 'approved', spaceId: 'N', unitId: 'G11', start: '2031-03-01', end: '2031-03-31',
  version: 1, updatedAt: '2031-01-01T00:00:00.000Z', updatedBy: 'admin', ...fields,
});
const filters = (more: Partial<Filters> = {}): Filters => ({ ...NO_FILTERS, ...more });
const MONTH = ['2031-03-01', '2031-04-30'] as const;
const ids = (list: { stay: Stay }[]) => list.map((item) => item.stay.id);

describe('stays in the monthly and weekly calendar (pure, SharePoint version)', () => {
  test('a stay is a read-only event of "תעסוקה": its title, its category and its one colour', () => {
    const event = stayEvent(stay({ id: 'X' }), UNITS, SPACES);
    assert.equal(event.title, "גדוד 11 ב'צפון'");
    assert.equal(event.id, 'stay:X');
    assert.deepEqual([event.startDate, event.endDate, event.categoryId, event.unitId], ['2031-03-01', '2031-03-31', OCCUPANCY_CATEGORY_ID, 'G11']);
    assert.ok(isStayEvent(event));
    assert.equal(isStayEvent({ ...event, stay: undefined } as never), false);
    // No marks: not locked, not blocking, public, never "changed lately".
    assert.deepEqual([event.locked, event.blockedUnits, event.internal, event.audience, event.updatedAt], [false, '', false, '', '']);
    assert.deepEqual(OCCUPANCY_CATEGORY, { id: OCCUPANCY_CATEGORY_ID, name: 'תעסוקה', color: OCCUPANCY_COLOR, edgesOnly: true, colorsDay: false });
    assert.deepEqual(withOccupancyCategory([]).map((category) => category.name), ['תעסוקה']);
    // A deleted מסגרת: the name its stays kept.
    assert.equal(stayEvent(stay({ unitId: 'GONE', unitName: 'גדוד 99' }), UNITS, SPACES).title, "גדוד 99 ב'צפון'");
    // A space name with a geresh of its own takes double quotes, never a doubled ''.
    assert.equal(stayTitle('גדוד 12', "שטח אימונים א'"), 'גדוד 12 ב"שטח אימונים א\'"');
    assert.equal(stayTitle('גדוד 12', 'בה"ד 1 א\''), 'גדוד 12 בבה"ד 1 א\'');
  });

  test('a space\'s name is quoted the same way everywhere: single quotes, double ones around a geresh, bare with both', () => {
    assert.equal(quotedSpace('צפון'), "'צפון'");
    assert.equal(quotedSpace("שטח אימונים א'"), '"שטח אימונים א\'"');
    assert.equal(quotedSpace('בסיס "ים" א\''), 'בסיס "ים" א\'');
    const spaces = [...SPACES, { id: 'G', name: "שטח אימונים א'", unitId: 'T1', classification: 'ציבורי' as const, active: true }];
    assert.equal(stayEvent(stay({ spaceId: 'G' }), UNITS, spaces).title, 'גדוד 11 ב"שטח אימונים א\'"');
    // The clash and the disabled length in the graph, by the same helper.
    const other = stay({ id: 'O', spaceId: 'G', unitId: 'G11', start: '2031-03-01', end: '2031-03-31' });
    assert.equal(clashText({ kind: 'unit', stay: other }, UNITS, spaces), 'גדוד 11 כבר ב"שטח אימונים א\'" עד 31.03');
    assert.equal(clashText({ kind: 'space', stay: other }, UNITS, spaces), '"שטח אימונים א\'" תפוס על ידי גדוד 11 עד 31.03');
    const lengths = durationChoices([{ ...other, plan: 'B', start: '2031-04-20', end: '2031-05-31' }], 'B', 'N', 'G11', '2031-03-01', UNITS, spaces);
    assert.ok(lengths.some((choice) => choice.disabled.includes('גדוד 11 ב"שטח אימונים א\'" מ־20.04')), JSON.stringify(lengths));
    // No space name is quoted by hand in the graph or the rules.
    for (const file of ['OccupancyGraph.tsx', 'occupancyRules.ts', 'stayEvents.ts', 'StayDetails.tsx', 'SpacesTab.tsx', 'files/health.ts']) {
      // In template strings (ב'${…}') and in JSX text (ב'{…}', or '{…}' standing alone).
      assert.doesNotMatch(read(file), /[בלמ]'\$\{/, file);
      assert.doesNotMatch(read(file), /'\{[^}]*\}'/, file);
      // Quotes around a JSX tag (ל'<b>{…}</b>').
      assert.doesNotMatch(read(file), /'<[a-z]+[ >]|<\/[a-z]+>'/, file);
      // Fixed double quotes around a space's name in text (המרחב "${spaceName}"), not in a selector.
      assert.doesNotMatch(read(file), /[\u0590-\u05FF ]"\$?\{[^}]*space[^}]*\}"/i, file);
    }
  });

  test('a stay\'s hover card has no "שעה" line; a real event\'s keeps it', () => {
    const content = { title: 'x', time: 'כל היום' };
    assert.equal(calendarCard(stayEvent(stay({}), UNITS, SPACES), content).time, undefined);
    const { stay: _stay, unitName: _unit, spaceName: _space, ...plain } = stayEvent(stay({}), UNITS, SPACES);
    assert.equal(calendarCard(plain, content).time, 'כל היום');
    assert.match(read('MonthCalendar.tsx'), /hoverCard\.show\(calendarCard\(event, cardContent\(/);
  });

  test('drawn like "רק תחילה וסיום": 4 days or more as "תחילת"/"סיום", a shorter stay a normal bar', () => {
    const days = (count: number) => stayEvent(stay({ start: '2031-03-01', end: `2031-03-${String(count).padStart(2, '0')}` }), UNITS, SPACES);
    assert.equal(EDGES_MIN_DAYS, 4);
    assert.equal(drawnAsEdges(days(4), OCCUPANCY_CATEGORY), true);
    assert.equal(drawnAsEdges(days(3), OCCUPANCY_CATEGORY), false);
    assert.equal(drawnAsEdges(days(1), OCCUPANCY_CATEGORY), false);
  });

  test('in the week column of every week the stay runs in; a short one in none', () => {
    const long = stayEvent(stay({ id: 'L', start: '2031-03-05', end: '2031-03-20' }), UNITS, SPACES);
    const short = stayEvent(stay({ id: 'Sh', start: '2031-03-10', end: '2031-03-11' }), UNITS, SPACES);
    const inColumn = (event: typeof long) => drawnAsEdges(event, OCCUPANCY_CATEGORY);
    // The Sundays of March 2031: 2, 9, 16, 23.
    const weeks = ['2031-03-02', '2031-03-09', '2031-03-16', '2031-03-23'].map((sunday) => ids(weekItems([long, short], sunday, inColumn)));
    assert.deepEqual(weeks, [['L'], ['L'], ['L'], []]);
  });

  test('the approved plan only: a draft\'s stay never reaches the calendar; only the days on screen', () => {
    const list = [stay({ id: 'OK' }), stay({ id: 'DA', plan: 'A' }), stay({ id: 'DB', plan: 'B' }), stay({ id: 'DC', plan: 'C' }), stay({ id: 'LATE', start: '2031-06-01', end: '2031-06-30' })];
    assert.deepEqual(ids(stayEvents(list, UNITS, SPACES, filters(), ...MONTH)), ['OK']);
  });

  test('the מסגרת filter, by the placed מסגרת: above, beneath, another branch, "(עצמה)", an old link', () => {
    const list = [stay({ id: 'g11', unitId: 'G11' }), stay({ id: 'p1', unitId: 'P1', spaceId: 'S' }), stay({ id: 'g12', unitId: 'G12', spaceId: 'S' })];
    const shown = (more: Partial<Filters>) => ids(stayEvents(list, UNITS, SPACES, filters(more), ...MONTH)).sort();
    assert.deepEqual(shown({}), ['g11', 'g12', 'p1']);
    // A unit above hidden: everything beneath it goes, the other branch stays.
    assert.deepEqual(shown({ hideUnits: ['T1'] }), ['g12']);
    // A unit beneath hidden: the one above stays.
    assert.deepEqual(shown({ hideUnits: ['P1'] }), ['g11', 'g12']);
    // "(עצמה)": only the unit's own stays.
    assert.deepEqual(shown({ hideOwn: ['G11'] }), ['g12', 'p1']);
    // Another branch hidden.
    assert.deepEqual(shown({ hideUnits: ['T2'] }), ['g11', 'p1']);
    // An old link choosing units: those and the units beneath them.
    assert.deepEqual(shown({ units: ['G11'] }), ['g11', 'p1']);
    assert.deepEqual(shown({ units: ['G11'], unitsExact: true }), ['g11']);
  });

  test('the category filter hides "תעסוקה"; the status filter does not apply; the search text shows no stay', () => {
    const list = [stay({ id: 'one' })];
    const shown = (more: Partial<Filters>) => ids(stayEvents(list, UNITS, SPACES, filters(more), ...MONTH));
    assert.deepEqual(shown({ hideCategories: [OCCUPANCY_CATEGORY_ID] }), []);
    assert.deepEqual(shown({ hideCategories: ['C-EVENT'] }), ['one']);
    // An old link choosing categories: only when "תעסוקה" is among them.
    assert.deepEqual(shown({ categories: ['C-EVENT'] }), []);
    assert.deepEqual(shown({ categories: ['C-EVENT', OCCUPANCY_CATEGORY_ID] }), ['one']);
    // Statuses, hidden or chosen: no effect.
    assert.deepEqual(shown({ hideStatuses: ['מתוכנן', 'בוטל'] }), ['one']);
    assert.deepEqual(shown({ statuses: ['מתוכנן'] }), ['one']);
    // The search does not look at stays.
    assert.deepEqual(shown({ q: 'גדוד' }), []);
    // Layers and "מקומי"/"משותף" are about events: no effect.
    assert.deepEqual(shown({ hideLayers: ['L-HOL'], local: true }), ['one']);
  });

  test('the calendar asks for the approved plan only, and a stay is never dragged; the details offer "פתח בתעסוקה", no editing', () => {
    const calendar = read('MonthCalendar.tsx');
    assert.ok(calendar.includes("fetchStays('approved')"));
    assert.ok(calendar.includes('const editable = !stay && canEditEvent(event);'));
    const details = read('StayDetails.tsx');
    assert.ok(details.includes('OPEN_IN_OCCUPANCY'));
    for (const word of ['עריכה', 'שכפול', 'מחיקה']) assert.ok(!details.includes(word), word);
    // The list, the search, the Outlook export and the yearly graph read the events only.
    for (const file of ['EventList.tsx', 'SearchResults.tsx', 'OutlookDialog.tsx', 'YearTimeline.tsx']) {
      assert.ok(!/fetchStays|stayEvents/.test(read(file)), file);
    }
  });
});

describe('stays and the events\' lists (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  let G11: any;
  let north: any;
  let database: Database;

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    const T1 = await admin('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
    G11 = await admin('POST', '/api/units', { name: 'גדוד 11', parentId: T1.id });
    north = await admin('POST', '/api/spaces', { name: 'צפון', unitId: T1.id, classification: 'ציבורי', active: true });
    await admin('POST', '/api/users', { username: 'editor1', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: T1.id });
    database = new Database(new FolderStorage(site.folderUrl!));
    await database.mutate((draft) => {
      draft.stays = [
        stay({ id: 'OK', spaceId: north.id, unitId: G11.id, start: '2031-03-01', end: '2031-03-31' }),
        stay({ id: 'DRAFT', plan: 'B', spaceId: north.id, unitId: G11.id, start: '2031-04-01', end: '2031-04-30' }),
      ];
    });
    await admin('POST', '/api/events', { title: 'תרגיל', startDate: '2031-03-10', endDate: '2031-03-12', unitId: G11.id, categoryId: 'C-EVENT' });
  });
  after(() => site.close());

  test('the calendar\'s request: the approved plan only, for a visitor too', async () => {
    const asked = async (api: Api) => (await api('GET', '/api/stays?plan=approved')).map((one: Stay) => one.id);
    assert.deepEqual(await asked(site.visitor()), ['OK']);
    assert.deepEqual(await asked(admin.reopen()), ['OK']);
  });

  test('the events (calendar, list, search, the yearly graph, Outlook) and the Excel export have no stay', async () => {
    const titles = (list: any[]) => list.map((event) => event.title);
    assert.deepEqual(titles(await admin.reopen()('GET', '/api/events?from=2031-01-01&to=2031-12-31&internal=1')), ['תרגיל']);
    assert.deepEqual(titles(await admin.reopen()('GET', '/api/events?q=%D7%92%D7%93%D7%95%D7%93')), []);
    assert.deepEqual(titles(await admin.reopen()('GET', '/api/events?from=2031-01-01&to=2031-12-31&graph=1')), ['תרגיל']);
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await admin.reopen().backend!.exportFile({ from: '2031-01-01', to: '2031-12-31', units: [G11.id], layers: [] }));
    const rows: string[] = [];
    workbook.getWorksheet('מופעים')!.eachRow((row, index) => index > 1 && rows.push(String(row.getCell(1).value)));
    assert.deepEqual(rows, ['תרגיל']);
  });

  test('the colour of "תעסוקה": the default, an administrator\'s choice in the settings, shown on the stays; editors and visitors cannot', async () => {
    const color = COLOR_TABLE.find((entry) => entry.color !== OCCUPANCY_COLOR)!.color;
    const settings = async () => admin.reopen()('GET', '/api/settings');
    // The default, until changed (old settings have no such field).
    assert.equal((await settings()).occupancyColor, undefined);
    // The default is a colour of the table ("אפור-כחלחל עמוק"), so the picker names it and offers it again.
    assert.equal(OCCUPANCY_COLOR, '#546577');
    assert.ok(COLOR_TABLE.some((entry) => entry.color === OCCUPANCY_COLOR));
    assert.equal(occupancyCategory(undefined).color, OCCUPANCY_COLOR);
    assert.equal(withOccupancyCategory([], undefined)[0].color, OCCUPANCY_COLOR);
    // The administrator chooses a colour of the table; everyone reads it, a visitor too.
    await admin.reopen()('PUT', '/api/settings', { occupancyColor: color });
    assert.equal((await settings()).occupancyColor, color);
    assert.equal((await site.visitor()('GET', '/api/settings')).occupancyColor, color);
    // It is the colour the calendar draws the stays in, its name and its "רק תחילה וסיום" fixed.
    const chosen = withOccupancyCategory([], color)[0];
    assert.deepEqual(chosen, { ...OCCUPANCY_CATEGORY, color });
    assert.equal(drawnAsEdges(stayEvent(stay({}), UNITS, SPACES), chosen), true);
    assert.match(read('App.tsx'), /withOccupancyCategory\(lookups\?\.categories \?\? \[\], settings\.occupancyColor\)/);
    assert.match(read('App.tsx'), /categories=\{filterCategoriesById\}/);
    const calendar = read('MonthCalendar.tsx');
    assert.match(calendar, /const occupancy = categories\.get\(OCCUPANCY_CATEGORY_ID\) \?\? OCCUPANCY_CATEGORY;/);
    assert.match(calendar, /stay \? occupancy\.color :/);
    // Not a colour of the table: refused, the choice kept. The default (or "") clears it.
    await assert.rejects(admin.reopen()('PUT', '/api/settings', { occupancyColor: '#123456' }), refused(400));
    assert.equal((await settings()).occupancyColor, color);
    // Editors and visitors cannot change it.
    const editor = site.visitor();
    await editor.login('editor1');
    await assert.rejects(editor('PUT', '/api/settings', { occupancyColor: OCCUPANCY_COLOR }), refused(403));
    await assert.rejects(site.visitor()('PUT', '/api/settings', { occupancyColor: OCCUPANCY_COLOR }), refused(401));
    assert.equal((await settings()).occupancyColor, color);
    // Never renamed nor deleted: it is not a stored category, and its window has its colour only.
    assert.ok(!(await admin.reopen()('GET', '/api/categories')).some((category: any) => category.id === OCCUPANCY_CATEGORY_ID));
    await assert.rejects(admin.reopen()('PUT', `/api/categories/${OCCUPANCY_CATEGORY_ID}`, { name: 'אחר', color }));
    await assert.rejects(admin.reopen()('DELETE', `/api/categories/${OCCUPANCY_CATEGORY_ID}`));
    const tab = read('CategoriesTab.tsx');
    const dialog = tab.slice(tab.indexOf('function OccupancyColorDialog'), tab.indexOf('function CategoryDialog'));
    assert.ok(dialog.includes("updateSettings({ occupancyColor: picked })"));
    assert.doesNotMatch(dialog, /onDelete|<input/);
    // Backup and restore bring the colour back; the default clears the choice.
    await admin.reopen()('POST', '/api/backups');
    const backup = (await admin.reopen()('GET', '/api/backups')).find((candidate: any) => candidate.label === 'גיבוי ידני');
    await admin.reopen()('PUT', '/api/settings', { occupancyColor: OCCUPANCY_COLOR });
    assert.equal((await settings()).occupancyColor, undefined);
    await admin.reopen()('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    assert.equal((await settings()).occupancyColor, color);
    await admin.reopen()('PUT', '/api/settings', { occupancyColor: '' });
    assert.equal((await settings()).occupancyColor, undefined);
  });
});
