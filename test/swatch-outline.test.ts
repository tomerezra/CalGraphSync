// Every colour square (.swatch: the legend, the hover card, the list, the settings) has a thin
// see-through grey edge, so a very light colour still shows on a white card (user, 7.11).
// The edge is an inset shadow, so no square changes size; a holiday square keeps only its own
// coloured outline. Only the shared CSS is checked here.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';

const css = fs.readFileSync(new URL('../client/src/styles.css', import.meta.url), 'utf8');
/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)\\s*${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}

test('a colour square has a thin inset grey edge, and the holiday square keeps its own outline', () => {
  const swatch = rule('.swatch');
  assert.match(swatch, /box-shadow:\s*inset 0 0 0 1px rgb\(0 0 0 \/ 0\.18\)/);
  // The base sizes are unchanged.
  assert.match(swatch, /width:\s*10px/);
  assert.match(swatch, /height:\s*10px/);
  const holiday = rule('.swatch.holiday-swatch');
  assert.match(holiday, /outline:\s*1px solid var\(--layer-color\)/);
  assert.match(holiday, /box-shadow:\s*none/);
  // No other square rule replaces the edge (no border, no other box-shadow).
  for (const selector of ['.legend-card .swatch', '.hovercard-path .swatch', '.color-picker-trigger .swatch', '.color-same-as-above .swatch', '.swatch.layer-swatch']) {
    assert.doesNotMatch(rule(selector), /box-shadow|border:/, selector);
  }
  // The squares, edge included, keep their colours in print.
  const print = css.slice(css.indexOf('@media print'));
  assert.match(print, /\.swatch,[^{]*\{\s*-webkit-print-color-adjust: exact;/);
});
