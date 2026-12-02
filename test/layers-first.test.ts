// Package 3, stage 1 (SharePoint version): layers always come before מסגרות - in the filter bar,
// the print header, the event form's list, "שינויים אחרונים", "מחיקת מופעים", the export picker
// and the Excel file's dropdown (that one is checked in excel-tool.test.ts) - the wording is
// "שכבה או מסגרת", and the settings tab "שכבות" is the first. The screens are checked in their
// source, as other tests here do.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { describe, test } from 'node:test';
import { describeFilters } from '../client/src/printHeader.ts';
import { NO_OWNER } from '../client/src/files/excel.ts';
import { COLOR_TAKEN, NO_FREE_COLOR } from '../client/src/palette.ts';
import { readComponent } from './source.ts';

const SRC = new URL('../client/src/', import.meta.url);
/** A file of client/src (a screen split over several files: all of them, see PARTS). */
const read = (file: string) => readComponent(file);

/** Asserts that `first` appears in `text`, and before `second`. */
function before(text: string, first: string, second: string, where: string) {
  const a = text.indexOf(first);
  const b = text.indexOf(second);
  assert.ok(a >= 0, `${where}: missing ${first}`);
  assert.ok(b >= 0, `${where}: missing ${second}`);
  assert.ok(a < b, `${where}: ${first} should come before ${second}`);
}

describe('layers before מסגרות', () => {
  test('the filter bar: "שכבה" comes before "מסגרת" (the panels, and the server version\'s menus)', () => {
    before(read('FilterBar.tsx'), 'label="שכבה"', 'label="מסגרת"', 'FilterBar');
    before(read('FilterBar.tsx'), '<Dropdown label="שכבה"', '<Dropdown label="מסגרת"', 'FilterBar');
  });

  test('the print header names the layers before the מסגרות', () => {
    const names = {
      units: new Map([['U1', { name: 'מבצעים' }]]),
      categories: new Map(),
      layers: new Map([['L1', { name: 'חגים' }], ['L2', { name: 'ביקורים' }]]),
    };
    const none = { q: '', units: [], hideUnits: [], hideOwn: [], unitsExact: false, layers: [], hideLayers: [], categories: [], hideCategories: [], statuses: [], hideStatuses: [] } as any;
    assert.deepEqual(
      describeFilters({ ...none, units: ['U1'], layers: ['L1'] }, names),
      ['שכבות: חגים', 'מסגרות: מבצעים'],
    );
    assert.deepEqual(
      describeFilters({ ...none, hideUnits: ['U1'], hideLayers: ['L2'] }, names),
      ['שכבות מוסתרות: ביקורים', 'קבוצה מבצעים מוסתרת'],
    );
  });

  test('the event form, "שינויים אחרונים" and "מחיקת מופעים": the layers group comes first', () => {
    for (const file of ['EventForm.tsx', 'RecentChanges.tsx', 'DeleteEventsTab.tsx']) {
      before(read(file), '<optgroup label="שכבות">', '<optgroup label="מסגרות">', file);
    }
  });

  test('the export picker: layers first, in the list and in its keys', () => {
    // The picker's columns and keys are checked in filter-panel.test.ts ("שכבות" first).
    const transfer = read('TransferTab.tsx');
    assert.match(transfer, /const keys = exportKeys\(pickLayers, pickUnits\);/);
  });

  test('settings: "שכבות" is the first tab; the settings still open on "מסגרות"', () => {
    const settings = read('SettingsPage.tsx');
    const tabs = [...settings.matchAll(/\{ id: '([a-z-]+)', label: '([^']+)'/g)].map((match) => match[2]);
    assert.deepEqual(tabs.slice(0, 2), ['שכבות', 'מסגרות']);
    assert.equal(tabs.filter((label) => label === 'שכבות').length, 1);
    assert.match(settings, /useState<\(typeof TABS\)\[number\]\['id'\]>\('units'\)/);
  });
});

describe('the wording "שכבה או מסגרת"', () => {
  test('the messages and labels', () => {
    assert.equal(NO_OWNER, 'חובה לבחור שכבה או מסגרת');
    assert.equal(NO_FREE_COLOR, 'אין צבע פנוי – יש לשחרר צבע משכבה או ממסגרת אחרת');
    assert.equal(COLOR_TAKEN, 'הצבע שנבחר כבר תפוס על ידי שכבה או מסגרת אחרת. יש לבחור צבע פנוי.');
    const form = read('EventForm.tsx');
    assert.match(form, /'שכבה או מסגרת' : 'מסגרת'/);
    assert.match(form, /'יש לבחור שכבה או מסגרת' : 'יש לבחור מסגרת'/);
    const changes = read('RecentChanges.tsx');
    assert.match(changes, /aria-label="שכבה או מסגרת"/);
    assert.match(changes, />כל השכבות והמסגרות</);
  });

  test('the old order is gone from the site\'s text (old release notes aside)', () => {
    const files: string[] = [];
    const walk = (dir: string) => {
      for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) walk(full);
        else if (/\.tsx?$/.test(entry.name) && entry.name !== 'version.ts') files.push(full);
      }
    };
    walk(new URL(SRC).pathname);
    for (const file of files) {
      // Whitespace (line breaks too) is collapsed, so a phrase split over two lines is caught.
      const text = fs.readFileSync(file, 'utf8').replace(/\s+/g, ' ');
      for (const old of ['מסגרת או שכבה', 'המסגרת או השכבה', 'המסגרות והשכבות']) {
        assert.ok(!text.includes(old), `${path.basename(file)} still says "${old}"`);
      }
    }
  });
});
