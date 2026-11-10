// The "למי מוצג" marks (user, 9.11, choice "A"): an internal event is one person in outline
// (.internal-mark), a parent-level event two people, one behind the other (.parent-mark). Both are
// masks in currentColor, drawn alike in the shared mark slot (see mark-slots.test.ts), and keep
// their colour in print. Only the shared CSS is checked here.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';

const css = fs.readFileSync(new URL('../client/src/styles.css', import.meta.url), 'utf8');
/** The declarations of the mark's own drawing rule (after the shared slot rule, whose list may end in it). */
function drawing(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`\\n${escaped} \\{\\n  background: currentColor;([^}]*)\\}`));
  assert.ok(match, `missing drawing rule ${selector}`);
  return `\n  background: currentColor;${match[1]}`;
}
const encode = (svg: string) => `data:image/svg+xml,${svg.replace(/</g, '%3C').replace(/>/g, '%3E')}`;

const ONE_PERSON = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='black' stroke-width='2.6' stroke-linecap='round' stroke-linejoin='round'><circle cx='12' cy='7.5' r='4'/><path d='M4.5 21a7.5 7.5 0 0 1 15 0'/></svg>";
// Its picture box starts 0.7 lower, so the drawing (lines at y 3.1-22.3) is in its middle.
const TWO_PEOPLE = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0.7 24 24' fill='none' stroke='black' stroke-width='2.6' stroke-linecap='round' stroke-linejoin='round'><circle cx='9' cy='8' r='3.6'/><path d='M2 21a7 7 0 0 1 14 0'/><path d='M16 4.4a3.6 3.6 0 0 1 0 7.2'/><path d='M19 14.4c1.9 1.3 3 3.6 3 6.6'/></svg>";

test('the internal mark is one person and the parent-level mark two people, both drawn alike', () => {
  for (const [selector, svg] of [['.internal-mark', ONE_PERSON], ['.parent-mark', TWO_PEOPLE]]) {
    const body = drawing(selector);
    const url = `url("${encode(svg)}") center / calc(var(--mark-draw) + 2px) no-repeat;`;
    assert.ok(body.includes(`-webkit-mask: ${url}`), `${selector} -webkit-mask`);
    assert.ok(body.includes(`\n  mask: ${url}`), `${selector} mask`);
    // The size and place come from the shared slot only.
    assert.doesNotMatch(body, /\n  (width|height|vertical-align|margin[a-z-]*|display):/, selector);
    assert.match(body, /background:\s*currentColor/, selector);
    // No eye is left in either mark.
    assert.doesNotMatch(body, /M2 12s3\.5-7/, selector);
  }
  // Both keep their colour in print.
  const print = css.slice(css.indexOf('@media print'));
  assert.match(print, /\.internal-mark,\s*\.parent-mark,[^{]*\{\s*-webkit-print-color-adjust: exact;/);
});
