// Every mark before an event's name - the icon's white circle in a month bar, the orange "changed"
// dot, the lock, the no-entry sign, the one-person (internal) and two-people (shown to the unit
// above) marks - sits centred in one square slot of whole
// pixels, and the slot is centred on its bar's or row's middle (SharePoint version). Unit and layer
// icons are shown without their transparent edges (only on screen; the saved icon is unchanged),
// and the lock in text is the drawn lock, not an emoji. Layout was measured in Chrome at text
// scales 1, 1.1 and 1.2 (month bars, list, yearly graph, legend, hover card, event details: every
// mark's centre within 0.5px of its line's centre); this guards the rules that make it so.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';
import { circleFit, needsTrim, opaqueBounds } from '../client/src/iconTrim.ts';

const read = (file: string) => fs.readFileSync(new URL(`../client/src/${file}`, import.meta.url), 'utf8');
const css = read('styles.css');
/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)\\s*${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}
const MARKS = ['.recent-mark', '.lock-mark', '.noentry-mark', '.internal-mark', '.parent-mark', '.clash-mark'];
const SIZES = ['--mark', '--mark-draw', '--mark-dot', '--mark-icon'];

test('the mark sizes are whole pixels at every text scale, and the month print uses the normal ones', () => {
  const root = css.slice(css.indexOf(':root {'), css.indexOf('* {'));
  const blocks = [root.slice(0, root.indexOf('@media')), ...root.split('@media').slice(1)];
  assert.equal(blocks.length, 3);
  const normal: Record<string, string> = {};
  for (const [index, block] of blocks.entries()) {
    for (const name of SIZES) {
      const value = block.match(new RegExp(`${name}:\\s*([^;]+);`))?.[1];
      assert.match(value ?? '', /^\d+px$/, `${name} in block ${index}`);
      if (index === 0) normal[name] = value!;
    }
  }
  // The slot is as tall as a month bar with its border (13px * scale + 2px), rounded.
  assert.deepEqual(blocks.map((block) => block.match(/--mark:\s*(\d+)px/)![1]), ['15', '16', '18']);
  // A drawing has whole pixels around it in its slot: --mark and --mark-draw are both odd or both even.
  for (const block of blocks) {
    const [mark, draw] = ['--mark', '--mark-draw'].map((name) => Number(block.match(new RegExp(`${name}:\\s*(\\d+)px`))![1]));
    assert.equal((mark - draw) % 2, 0, `--mark ${mark}px, --mark-draw ${draw}px`);
  }
  const printFit = read('printFit.ts');
  for (const name of SIZES) assert.match(printFit, new RegExp(`${name}: ${normal[name]} !important`));
});

test('one slot for every mark: square, its drawing centred, centred on its line', () => {
  const slot = rule(MARKS.join(',\n'));
  assert.match(slot, /display:\s*inline-flex/);
  assert.match(slot, /align-items:\s*center/);
  assert.match(slot, /justify-content:\s*center/);
  assert.match(slot, /width:\s*var\(--mark\)/);
  assert.match(slot, /height:\s*var\(--mark\)/);
  assert.match(slot, /vertical-align:\s*top/);
  assert.match(slot, /margin-inline:\s*0 2px/);
  assert.match(slot, /margin-block:\s*calc\(\(var\(--mark-line, 1lh\) - var\(--mark\)\) \/ 2\)/);
  // The line to centre on: a month bar's line, and the yearly graph's.
  assert.match(rule('.fc .fc-daygrid-event'), /--mark-line:\s*var\(--bar-line\)/);
  const yearBar = css.match(/\n\.yt-event \{([^}]*)\}/)![1];
  assert.match(yearBar, /line-height:\s*20px/);
  assert.match(yearBar, /--mark-line:\s*20px/);
  // No leftover rule moves a mark off the middle line.
  for (const mark of MARKS) {
    const own = [...css.matchAll(new RegExp(`\\n([^{}\\n]*\\${mark}[^{}]*)\\{([^}]*)\\}`, 'g'))];
    for (const [, selector, body] of own) {
      if (selector.includes('::before') || body === slot) continue;
      assert.doesNotMatch(body, /vertical-align|content:/, `${selector.trim()} keeps the slot`);
    }
  }
  // The drawings are centred in the slot, in whole pixels.
  assert.match(rule('.lock-mark'), /center \/ var\(--mark-draw\) no-repeat/);
  assert.match(rule('.noentry-mark'), /center \/ var\(--mark-draw\) no-repeat/);
  // (The drawing's own rule, after the shared one that ends in the same selector.)
  // The two people marks are drawn at the same size, a little larger than the lock (thin lines), and
  // 2px larger, so they too have whole pixels around them; the clash triangle the same.
  for (const mark of ['internal', 'parent']) {
    const drawing = css.match(new RegExp(`\\n\\.${mark}-mark \\{\\n  background: currentColor;([^}]*)\\}`))![1];
    assert.equal(drawing.match(/center \/ calc\(var\(--mark-draw\) \+ 2px\) no-repeat/g)?.length, 2, mark);
  }
  assert.match(rule('.clash-mark svg'), /width:\s*calc\(var\(--mark-draw\) \+ 2px\);\s*height:\s*calc\(var\(--mark-draw\) \+ 2px\)/);
  // Package B's drawings: one person for an internal event, two people for one shown to the unit above.
  assert.match(css.match(/\n\.internal-mark \{\n  background: currentColor;([^}]*)\}/)![1], /circle cx='12' cy='7\.5' r='4'/);
  assert.match(css.match(/\n\.parent-mark \{\n  background: currentColor;([^}]*)\}/)![1], /circle cx='9' cy='8' r='3\.6'/);
  // In the hover card a wrapped label keeps its mark on the first line by the slot's own margins.
  assert.doesNotMatch(rule('.hovercard-marks > span > span'), /translate|vertical-align/);
  const dot = rule('.recent-mark::before');
  assert.match(dot, /width:\s*var\(--mark-dot\)/);
  assert.match(dot, /border:\s*1px solid #fff/);
  // The lock's picture box is a square around the drawing (x 2-18 in the middle, y 1-22), so it is
  // not lower than its middle and is drawn at a whole size (no hairline at its edge in print).
  assert.equal(rule('.lock-mark').match(/viewBox='-0\.5 1 21 21'/g)?.length, 2);
  assert.doesNotMatch(css, /viewBox='0 0 20 22'/);
});

test('icons outside the bars are centred on their line too', () => {
  const icon = rule('.event-icon');
  assert.match(icon, /vertical-align:\s*top/);
  assert.match(icon, /margin-block:\s*calc\(\(var\(--mark-line, 1lh\) - 14px\) \/ 2\)/);
});

test('the lock in text is the drawn lock, as in the calendar', () => {
  for (const file of ['EventDetails.tsx', 'EventForm.tsx', 'HelpDialog.tsx', 'DeleteEventsTab.tsx']) {
    const source = read(file);
    assert.doesNotMatch(source, /🔒/, file);
    assert.match(source, /<span className="lock-mark"/, file);
  }
  assert.match(read('HelpDialog.tsx'), /מופע נעול מסומן ב־<span className="lock-mark" \/>\. גם/);
  // The guide's no-entry sign is the drawn one too.
  assert.match(read('HelpDialog.tsx'), /<span className="noentry-mark" \/> – המופע חוסם הוספת מופעים בתאריכים שלו\./);
  assert.doesNotMatch(read('HelpDialog.tsx'), /⛔/);
});

test('every unit and layer icon is drawn through the trimming image', () => {
  for (const file of ['AppLegend.tsx', 'LegendCards.tsx', 'YearTimeline.tsx', 'UnitsTab.tsx', 'LayersTab.tsx', 'HoverCard.tsx', 'IconField.tsx']) {
    const source = read(file);
    assert.doesNotMatch(source, /<img className="(unit|event)-icon/, file);
  }
  assert.match(read('IconField.tsx'), /<img className=\{className\} src=\{shown\.src\}/);
});

/** RGBA bytes of a w x h picture, opaque where `solid(x, y)`. */
function picture(width: number, height: number, solid: (x: number, y: number) => boolean, alpha = 255) {
  const bytes = new Uint8ClampedArray(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) if (solid(x, y)) bytes.set([10, 20, 30, alpha], (y * width + x) * 4);
  }
  return bytes;
}

test('trimming: the smallest rectangle around what is not fully transparent', () => {
  // An off-centre square: cut to it.
  const off = picture(64, 64, (x, y) => x >= 4 && x < 34 && y >= 6 && y < 36);
  assert.deepEqual(opaqueBounds(off, 64, 64), { x: 4, y: 6, width: 30, height: 30 });
  assert.equal(needsTrim(opaqueBounds(off, 64, 64), 64, 64), true);
  // Barely visible pixels count as picture (only alpha 0 is an edge).
  const faint = picture(10, 8, (x, y) => (x === 9 && y === 0) || (x === 2 && y === 7), 1);
  assert.deepEqual(opaqueBounds(faint, 10, 8), { x: 2, y: 0, width: 8, height: 8 });
  // Colour under a fully transparent pixel does not count.
  const hidden = picture(4, 4, () => false);
  hidden.set([255, 255, 255, 0], 0);
  assert.equal(opaqueBounds(hidden, 4, 4), null);
  // Nothing to cut: a full picture, or one that is all transparent, is shown as it is.
  const full = picture(5, 3, () => true);
  assert.deepEqual(opaqueBounds(full, 5, 3), { x: 0, y: 0, width: 5, height: 3 });
  assert.equal(needsTrim(opaqueBounds(full, 5, 3), 5, 3), false);
  assert.equal(needsTrim(opaqueBounds(hidden, 4, 4), 4, 4), false);
  // Cut on one side only.
  const tall = picture(6, 6, (x) => x < 3);
  assert.deepEqual(opaqueBounds(tall, 6, 6), { x: 0, y: 0, width: 3, height: 6 });
  assert.equal(needsTrim(opaqueBounds(tall, 6, 6), 6, 6), true);
});

test('circle fit: how much of the white circle an icon may fill so no corner sticks out', () => {
  const full = (w: number, h: number) => ({ x: 0, y: 0, width: w, height: h });
  // A full square: only 1/sqrt(2) of the circle.
  assert.ok(Math.abs(circleFit(picture(64, 64, () => true), 64, full(64, 64)) - Math.SQRT1_2) < 0.001);
  // A disc fills (nearly) all of it.
  const disc = picture(64, 64, (x, y) => (x + 0.5 - 32) ** 2 + (y + 0.5 - 32) ** 2 <= 32 ** 2);
  assert.ok(circleFit(disc, 64, full(64, 64)) > 0.97);
  // A wide flag (80 x 32): its corners are close to its long side's half.
  assert.ok(Math.abs(circleFit(picture(80, 32, () => true), 80, full(80, 32)) - 40 / Math.hypot(40, 16)) < 0.001);
  // A soft, nearly invisible corner does not count.
  const soft = picture(64, 64, (x, y) => (x + 0.5 - 32) ** 2 + (y + 0.5 - 32) ** 2 <= 32 ** 2);
  soft.set([0, 0, 0, 10], 0);
  assert.ok(circleFit(soft, 64, full(64, 64)) > 0.97);
});

test('the orange dot in the event details is the same drawn dot as everywhere', () => {
  assert.match(read('EventDetails.tsx'), /<p className="stamp">\s*\{isRecent\(event\.updatedAt\) && <span className="recent-mark" \/>\}/);
  assert.doesNotMatch(css, /\.stamp\.recent::before/);
});
