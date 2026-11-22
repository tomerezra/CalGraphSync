// The editors' colour choices (SharePoint version only, user, 18.11; unitColors.ts): which count,
// what each user sees, what an editor cannot choose, and what an administrator's colour clears.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { COLOR_TABLE } from '../client/src/palette.ts';
import type { Layer, Unit } from '../client/src/types.ts';
import { blockedFor, choicesClearedBy, chosenColors, colorsForViewer, resetScope, validChoices } from '../client/src/unitColors.ts';

const byName = (name: string) => COLOR_TABLE.find((entry) => entry.name === name)!.color;
const RED = byName('אדום');
const ORANGE = byName('כתום');
const BLUE = byName('כחול');
const GREEN = byName('ירוק');
const PINK = byName("ורוד-מג'נטה");
const AMBER = byName('ענבר');
const GREY = byName('אפור-כחלחל');

const unit = (id: string, parentId: string, color: string, order = 1): Unit => ({ id, name: `שם ${id}`, parentId, color, order, icon: '' });
const layer = (id: string, color: string): Layer => ({ id, name: id, color, kind: 'מופעים', editors: '', order: 1, icon: '' });

// T (red) > A > A1 > A11; T > B; another top O (orange) > O1.
const UNITS = [
  unit('T', '', RED), unit('A', 'T', RED, 1), unit('A1', 'A', RED), unit('A11', 'A1', RED), unit('B', 'T', RED, 2),
  unit('O', '', ORANGE, 2), unit('O1', 'O', ORANGE),
];
const LAYERS = [layer('L', AMBER)];

describe('the editors\' colour choices', () => {
  test('a choice counts only by an existing unit, for a unit beneath it, in a colour of the table no layer or top unit holds', () => {
    const valid = validChoices(UNITS, LAYERS, {
      T: { A: BLUE.toUpperCase(), B: AMBER, O1: GREEN, T: GREEN, A11: GREEN },
      A: { A1: PINK, B: GREEN, A11: '#123456' },
      GONE: { A: GREEN },
      O: { O1: RED },
    });
    assert.deepEqual(valid, { T: { A: BLUE, A11: GREEN }, A: { A1: PINK } });
    assert.deepEqual(validChoices(UNITS, LAYERS, undefined), {});
  });

  test('each sees the choices of their own chain: the deepest one wins; another branch and no unit see the top colour', () => {
    const choices = { T: { A: BLUE, B: GREEN, A1: GREY }, A: { A1: PINK } };
    const seen = (viewer: string | null) => {
      const colors = colorsForViewer(UNITS, choices, viewer);
      return ['T', 'A', 'A1', 'A11', 'B', 'O', 'O1'].map((id) => colors.get(id));
    };
    // Beneath A: A's choice for A1 (deeper than T's), and A11 follows A1.
    assert.deepEqual(seen('A11'), [RED, BLUE, PINK, PINK, GREEN, ORANGE, ORANGE]);
    assert.deepEqual(seen('A'), [RED, BLUE, PINK, PINK, GREEN, ORANGE, ORANGE]);
    // Beside A (B): only T's choices.
    assert.deepEqual(seen('B'), [RED, BLUE, GREY, GREY, GREEN, ORANGE, ORANGE]);
    assert.deepEqual(seen('T'), [RED, BLUE, GREY, GREY, GREEN, ORANGE, ORANGE]);
    // Another branch, an administrator without a unit, a visitor: the top colours.
    for (const viewer of ['O1', null, 'MISSING']) assert.deepEqual(seen(viewer), [RED, RED, RED, RED, RED, ORANGE, ORANGE], String(viewer));
  });

  test('blocked for an editor: layers, top units and the units beside, as they see them - but the colour above', () => {
    const choices = { T: { B: GREEN }, A: { A1: PINK } };
    const forA = blockedFor(UNITS, LAYERS, choices, 'T', 'A');
    // The layer, the other top unit, and B beside it (green as T's editors see it).
    for (const color of [AMBER, ORANGE, GREEN]) assert.ok(forA.has(color), color);
    // T's own red is the colour above A: choosing it means "כמו המסגרת שמעל". A's editors' pink is not seen by T's.
    assert.ok(!forA.has(RED) && !forA.has(PINK) && !forA.has(BLUE));
    // For A1, beneath A that T's editors made blue: blue is the colour above; red (a top unit's) is not.
    const forA1 = blockedFor(UNITS, LAYERS, { T: { A: BLUE } }, 'T', 'A1');
    assert.ok(!forA1.has(BLUE), 'the colour above is free (it means "כמו המסגרת שמעל")');
    assert.ok(forA1.has(RED) && forA1.has(AMBER));
  });

  test('a top unit given another colour resets its branch; a colour an editor chose clears that choice anywhere', () => {
    const choices = { T: { A: BLUE, B: GREEN }, A: { A1: PINK }, O: { O1: GREY } };
    assert.deepEqual(resetScope(UNITS, choices, 'T').sort(), ['A', 'T']);
    assert.deepEqual(resetScope(UNITS, choices, 'O'), ['O']);
    const top = choicesClearedBy(UNITS, LAYERS, choices, { owner: 'top', id: 'T', color: GREY });
    assert.equal(top.count, 4);
    assert.deepEqual(top.names, ['שם A', 'שם A1', 'שם B', 'שם O1']);
    // The same colour again: nothing.
    assert.equal(choicesClearedBy(UNITS, LAYERS, choices, { owner: 'top', id: 'T', color: RED }).count, 0);
    // A layer (new, or another colour) given a chosen colour: that choice only.
    const newLayer = choicesClearedBy(UNITS, LAYERS, choices, { owner: 'layer', color: PINK });
    assert.deepEqual([newLayer.count, newLayer.names, newLayer.cleared], [1, ['שם A1'], [{ editorUnitId: 'A', unitId: 'A1' }]]);
    assert.equal(choicesClearedBy(UNITS, LAYERS, choices, { owner: 'layer', id: 'L', color: byName('סגול') }).count, 0);
    // Another top unit given a chosen colour.
    assert.deepEqual(choicesClearedBy(UNITS, LAYERS, choices, { owner: 'top', id: 'O', color: GREEN }).names, ['שם B', 'שם O1']);
  });

  test('"כמו המסגרת שמעל" on purpose: the colour above as the viewer sees it, the deepest choice still wins', () => {
    const choices = { T: { A: BLUE, A1: GREEN }, A: { A1: 'above' } };
    assert.deepEqual(validChoices(UNITS, LAYERS, choices), choices);
    // Beneath A: the marker - A's blue, not T's green.
    assert.equal(colorsForViewer(UNITS, choices, 'A1').get('A1'), BLUE);
    assert.equal(colorsForViewer(UNITS, choices, 'A11').get('A11'), BLUE);
    // T's editors and B (A's marker not in their chain): T's green.
    assert.equal(colorsForViewer(UNITS, choices, 'B').get('A1'), GREEN);
    // Not counted as a colour anyone holds.
    assert.ok(!chosenColors(UNITS, LAYERS, choices).has('above'));
  });
});
