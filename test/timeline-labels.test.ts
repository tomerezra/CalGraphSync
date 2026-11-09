// The "מסגרת" column of the yearly graph fits its longest label (SharePoint version only). The logic
// is in client/src/timelineLabels.ts.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { chartUnits, LABEL_MAX_WIDTH, LABEL_MIN_WIDTH, labelColumnWidth, PIN_WIDTH } from '../client/src/timelineLabels.ts';
import type { Unit } from '../client/src/types.ts';

const unit = (id: string, name: string, parentId = '', icon = ''): Unit => ({ id, name, parentId, color: '#1f6feb', order: 1, icon });
// Every letter is 7px wide.
const textWidth = (text: string) => text.length * 7;
const noFilter = { units: [], hideUnits: [], unitsExact: false };

describe('yearly graph: the label column', () => {
  test('short names keep the narrowest width', () => {
    assert.equal(labelColumnWidth([{ name: 'הארגון', depth: 0, icon: false }], textWidth), LABEL_MIN_WIDTH);
    assert.equal(labelColumnWidth([], textWidth), LABEL_MIN_WIDTH);
  });

  test('the longest label counts its indentation, arrow, colour square, icon, name and freeze button', () => {
    const name = 'x'.repeat(20); // 140px
    // 8 + 22 + 16 + 140 + 24 (freeze button) + 8 + 1 + 2 = 221
    assert.equal(PIN_WIDTH, 24);
    assert.equal(labelColumnWidth([{ name, depth: 0, icon: false }], textWidth), 221);
    // Two levels deeper: + 32; with an icon: + 24.
    assert.equal(labelColumnWidth([{ name, depth: 2, icon: false }], textWidth), 253);
    assert.equal(labelColumnWidth([{ name, depth: 2, icon: true }, { name: 'קצר', depth: 0, icon: false }], textWidth), 277);
    // A bold label (a holidays layer) is measured bold.
    assert.equal(labelColumnWidth([{ name, depth: 0, icon: false, bold: true }], (text, bold) => text.length * (bold ? 8 : 7)), 241);
  });

  test('a very long name stops at the widest width (it ends with "…")', () => {
    assert.equal(labelColumnWidth([{ name: 'x'.repeat(100), depth: 0, icon: false }], textWidth), LABEL_MAX_WIDTH);
  });

  test('the units listed do not depend on collapsing; depth counts from the shallowest one', () => {
    const units = [unit('U-TOP', 'הארגון'), unit('U-OPS', 'מבצעים', 'U-TOP'), unit('U-TEAM', 'צוות', 'U-OPS', 'icon.png'), unit('U-HR', 'משאבי אנוש', 'U-TOP')];
    const all = chartUnits(units, noFilter).listed.map(({ unit: u, depth }) => [u.id, depth]);
    assert.deepEqual(all, [['U-TOP', 0], ['U-OPS', 1], ['U-TEAM', 2], ['U-HR', 1]]);
    // A unit filter: only the chosen unit and what is beneath it, indented from it.
    const ops = chartUnits(units, { ...noFilter, units: ['U-OPS'] }).listed.map(({ unit: u, depth }) => [u.id, depth]);
    assert.deepEqual(ops, [['U-OPS', 0], ['U-TEAM', 1]]);
    // An unticked unit is left out with what is beneath it.
    const noOps = chartUnits(units, { ...noFilter, hideUnits: ['U-OPS'] }).listed.map(({ unit: u }) => u.id);
    assert.deepEqual(noOps, ['U-TOP', 'U-HR']);
  });
});
