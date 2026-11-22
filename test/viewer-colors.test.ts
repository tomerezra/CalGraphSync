// The colours each user sees (SharePoint version only, user, 18.11): every view of the calendar
// shows the units in the colours of the user's own chain (App.tsx, unitsForViewer); the settings
// keep the stored ones. And the "צבע" column of the units' tab (UnitsTab.tsx, colorColumn) by role,
// with the warning before an administrator's colour clears editors' choices.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { COLOR_TABLE } from '../client/src/palette.ts';
import type { Layer, Unit } from '../client/src/types.ts';
import {
  choicesClearedBy, clearWarningLine, clearWarningTitle, colorColumn, EDITORS_CHOOSE, SAME_AS_ABOVE, SET_ABOVE, unitsForViewer,
} from '../client/src/unitColors.ts';

const byName = (name: string) => COLOR_TABLE.find((entry) => entry.name === name)!.color;
const RED = byName('אדום');
const ORANGE = byName('כתום');
const BLUE = byName('כחול');
const GREEN = byName('ירוק');
const PINK = byName("ורוד-מג'נטה");
const AMBER = byName('ענבר');

const unit = (id: string, parentId: string, color: string, order = 1): Unit => ({ id, name: `שם ${id}`, parentId, color, order, icon: '' });
// T (red) > A > A1; T > B; another top O (orange) > O1; a layer (amber).
const UNITS = [unit('T', '', RED), unit('A', 'T', RED, 1), unit('A1', 'A', RED), unit('B', 'T', RED, 2), unit('O', '', ORANGE, 2), unit('O1', 'O', ORANGE)];
const LAYERS: Layer[] = [{ id: 'L', name: 'חגים', color: AMBER, kind: 'חגים', editors: '', order: 1, icon: '' }];
const CHOICES = { T: { A: BLUE, B: GREEN }, A: { A1: PINK } };
const colorsOf = (units: Unit[]) => Object.fromEntries(units.map((u) => [u.id, u.color]));

describe('the colours each user sees', () => {
  test('the units as each viewer sees them; nothing else of a unit changes, and unchanged units stay the same objects', () => {
    assert.deepEqual(colorsOf(unitsForViewer(UNITS, LAYERS, CHOICES, 'A1')), { T: RED, A: BLUE, A1: PINK, B: GREEN, O: ORANGE, O1: ORANGE });
    assert.deepEqual(colorsOf(unitsForViewer(UNITS, LAYERS, CHOICES, 'B')), { T: RED, A: BLUE, A1: BLUE, B: GREEN, O: ORANGE, O1: ORANGE });
    assert.deepEqual(colorsOf(unitsForViewer(UNITS, LAYERS, CHOICES, 'O1')), { T: RED, A: RED, A1: RED, B: RED, O: ORANGE, O1: ORANGE });
    assert.deepEqual(colorsOf(unitsForViewer(UNITS, LAYERS, CHOICES, null)), colorsOf(UNITS));
    const seen = unitsForViewer(UNITS, LAYERS, CHOICES, 'A1');
    assert.equal(seen[0], UNITS[0]);
    assert.deepEqual({ ...seen[1], color: RED }, UNITS[1]);
    // A choice that no longer counts (a layer's colour now) is not shown.
    assert.equal(unitsForViewer(UNITS, LAYERS, { T: { A: AMBER } }, 'A').find((u) => u.id === 'A')!.color, RED);
  });

  test('App.tsx feeds every view the viewer colours, the settings the stored ones', () => {
    const app = fs.readFileSync(new URL('../client/src/App.tsx', import.meta.url), 'utf8');
    // The settings come with the units (no flicker) and the viewer is the user's own unit.
    assert.match(app, /Promise\.all\(\[fetchUnits\(\), fetchCategories\(\), fetchStatuses\(\), fetchLayers\(\), fetchLocations\(\), fetchSettings\(\)/);
    assert.match(app, /unitsForViewer\(stored\.units, stored\.layers, settings\.unitColorChoices, viewerUnitId\)/);
    assert.match(app, /const viewerUnitId = user\?\.unitId \|\| null;/);
    // Only the settings page reads the stored lists.
    const storedUses = app.match(/stored\.\w+/g) ?? [];
    assert.deepEqual([...new Set(storedUses)].sort(), ['stored.categories', 'stored.layers', 'stored.locations', 'stored.statuses', 'stored.units']);
    assert.match(app, /<SettingsPage\s+units=\{stored\.units\}/);
    assert.match(app, /<AppLegend\s[^>]*ownTopId=\{legendOwnTop\}/);
  });
});

describe('the "צבע" column of the units tab', () => {
  const admin = { role: 'מנהל מערכת', unitId: '' };
  test('an administrator: top units chosen (other tops and layers taken); the units beneath are the editors\'', () => {
    const top = colorColumn(admin, true, UNITS, LAYERS, CHOICES, 'T');
    assert.equal(top.kind, 'active');
    if (top.kind !== 'active') return;
    assert.deepEqual([top.color, top.caption, top.value, top.parent], [RED, 'אדום', RED, undefined]);
    assert.deepEqual([...top.taken.entries()], [[AMBER, 'שכבה "חגים"'], [ORANGE, 'המסגרת העליונה שם O']]);
    assert.deepEqual(colorColumn(admin, true, UNITS, LAYERS, CHOICES, 'A'), { kind: 'disabled', color: RED, caption: EDITORS_CHOOSE });
    // An administrator with a unit of their own: the same.
    assert.equal(colorColumn({ ...admin, unitId: 'A' }, true, UNITS, LAYERS, CHOICES, 'A1').kind, 'disabled');
  });

  test('an editor: their own unit set above; beneath it, their choice or "כמו המסגרת שמעל", with what is blocked', () => {
    const editor = { role: 'עורך מסגרת', unitId: 'T' };
    assert.deepEqual(colorColumn(editor, false, UNITS, LAYERS, CHOICES, 'T'), { kind: 'locked', color: RED, caption: SET_ABOVE });
    const a = colorColumn(editor, false, UNITS, LAYERS, CHOICES, 'A');
    assert.ok(a.kind === 'active');
    if (a.kind !== 'active') return;
    assert.deepEqual([a.color, a.caption, a.value, a.parent], [BLUE, 'כחול', BLUE, { name: 'שם T', color: RED }]);
    // Blocked: the layer, the other top unit and B beside it - not its own blue, not red above.
    assert.deepEqual([...a.taken.keys()].sort(), [AMBER, GREEN, ORANGE].sort());
    assert.deepEqual(Object.fromEntries(a.taken), { [AMBER]: 'שכבה "חגים"', [ORANGE]: 'המסגרת העליונה שם O', [GREEN]: 'המסגרת המקבילה שם B' });
    // A1, chosen by A's editors only: to T's editors it is "כמו המסגרת שמעל", blue as they see A.
    const a1 = colorColumn(editor, false, UNITS, LAYERS, CHOICES, 'A1');
    assert.ok(a1.kind === 'active');
    if (a1.kind !== 'active') return;
    assert.deepEqual([a1.color, a1.caption, a1.value, a1.parent], [BLUE, SAME_AS_ABOVE, null, { name: 'שם A', color: BLUE }]);
    // A's editor: their own unit locked (blue, as T's editors set it); A1 their pink.
    const aEditor = { role: 'עורך מסגרת', unitId: 'A' };
    assert.deepEqual(colorColumn(aEditor, false, UNITS, LAYERS, CHOICES, 'A'), { kind: 'locked', color: BLUE, caption: SET_ABOVE });
    const own = colorColumn(aEditor, false, UNITS, LAYERS, CHOICES, 'A1');
    assert.ok(own.kind === 'active' && own.value === PINK && own.caption === "ורוד-מג'נטה");
    // Above or in another branch: never active.
    assert.equal(colorColumn(aEditor, false, UNITS, LAYERS, CHOICES, 'T').kind, 'disabled');
    assert.equal(colorColumn(aEditor, false, UNITS, LAYERS, CHOICES, 'O1').kind, 'disabled');
  });

  test('the warning: how many units go back to the colour above, under which top unit, and each by name', () => {
    const cleared = choicesClearedBy(UNITS, LAYERS, CHOICES, { owner: 'top', id: 'T', color: byName('סגול') });
    assert.equal(cleared.count, 3);
    assert.equal(clearWarningTitle(cleared.count, 'שם T'), 'שינוי הצבע יאפס את הצבעים שהעורכים בחרו ל־3 מסגרות תחת שם T. להמשיך?');
    assert.equal(clearWarningTitle(1), 'שינוי הצבע יאפס את הצבעים שהעורכים בחרו למסגרת אחת. להמשיך?');
    assert.equal(clearWarningTitle(2), 'שינוי הצבע יאפס את הצבעים שהעורכים בחרו ל־2 מסגרות. להמשיך?');
    assert.equal(clearWarningLine('שם A'), 'שם A – תחזור לצבע של המסגרת שמעליה');
    // A layer given a chosen colour.
    assert.equal(choicesClearedBy(UNITS, LAYERS, CHOICES, { owner: 'layer', id: 'L', color: GREEN }).count, 1);
  });

  test('UnitsTab and LayersTab: the column replaces the square beside the name, and the warning waits for "המשך"', () => {
    const tab = fs.readFileSync(new URL('../client/src/UnitsTab.tsx', import.meta.url), 'utf8');
    assert.match(tab, /\{FILE_ONLY && <th>צבע<\/th>\}/);
    assert.match(tab, /\{!FILE_ONLY && <span className="swatch"/);
    assert.match(tab, /if \(cleared\.count > 0\) \{[\s\S]*?setWarning\(/);
    assert.match(tab, /onContinue=\{\(\) => saveColor\(warning\.unit, warning\.color\)\}/);
    const layersTab = fs.readFileSync(new URL('../client/src/LayersTab.tsx', import.meta.url), 'utf8');
    assert.match(layersTab, /choicesClearedBy\(units, layers, choices, \{ owner: 'layer', id, color \}\)/);
    // The layers' tab: the same column (other layers and top units taken), saved at once, with the warning.
    assert.match(layersTab, /\{FILE_ONLY && <th>צבע<\/th>\}/);
    assert.match(layersTab, /taken=\{heldBy\(units, layers, \{ owner: 'layer', id: layer\.id \}\)\}/);
    assert.match(layersTab, /await updateLayer\(layer\.id, \{ color \}\)/);
    assert.match(layersTab, /choicesClearedBy\(units, layers, settings\.unitColorChoices, \{ owner: 'layer', id: layer\.id, color \}\)/);
    assert.match(layersTab, /onContinue=\{\(\) => saveColor\(warning\.layer, warning\.color\)\}/);
  });
});
