// The icon on a month bar sits on a white circle (SharePoint version): every month bar - the days,
// the start/end markers of a long event, the week column and both "+N" lists - is drawn by one
// BarContent, so the circle is one class (.bar-icon) that any list of bars carries. The circle is as
// tall as the whole bar with its border, never makes the bar taller, and prints. Layout was measured
// in a browser at 1920x1080 (five bars with icons still fit in a day); this guards the rules.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';

const css = fs.readFileSync(new URL('../client/src/styles.css', import.meta.url), 'utf8');
const month = fs.readFileSync(new URL('../client/src/MonthCalendar.tsx', import.meta.url), 'utf8');
/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)\\s*${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}

test('a bar shows its icon inside a circle, and a bar without an icon has no circle', () => {
  const bar = month.slice(month.indexOf('function BarContent'), month.indexOf('type DrawItem'));
  assert.match(bar, /\{icon && \(\s*<span className="bar-icon">\s*<EventIcon src=\{icon\} \/>\s*<\/span>\s*\)\}/);
  // The days (eventContent, which FullCalendar also uses in its "+N" list) and the week column
  // (and its "+N" list) both draw through BarContent.
  assert.equal(month.match(/<BarContent\b/g)?.length, 2);
  // Only the bars: the holiday names keep a plain icon.
  assert.equal(month.match(/className="bar-icon"/g)?.length, 1);
});

test('the circle: white, round, as tall as the bar with its border, and the bar keeps its height', () => {
  const circle = rule('.fc .bar-icon');
  // The shared mark slot (mark-slots.test.ts): whole pixels, as tall as the bar with its border.
  assert.match(circle, /width:\s*var\(--mark\)/);
  assert.match(circle, /height:\s*var\(--mark\)/);
  assert.match(circle, /border-radius:\s*50%/);
  assert.match(circle, /background:\s*#fff/);
  // Centred on the bar's line and reaching over the border: the line, and so the bar, keeps its height.
  assert.match(circle, /margin-block:\s*calc\(\(var\(--mark-line\) - var\(--mark\)\) \/ 2\)/);
  assert.match(rule('.fc .fc-daygrid-event'), /--mark-line:\s*var\(--bar-line\)/);
  assert.match(circle, /vertical-align:\s*top/);
  // The icon on it: at most --mark-icon, small enough that its farthest pixel stays inside the
  // circle (--icon-fit, iconTrim.ts), then in whole pixels of the circle's odd/even.
  const icon = rule('.fc .bar-icon .event-icon');
  assert.match(icon, /--icon-size:\s*min\(var\(--mark-icon\), \(var\(--mark\) - 1px\) \* var\(--icon-fit, 0\.707\)\)/);
  assert.match(icon, /width:\s*var\(--icon-size\)/);
  assert.match(icon, /margin:\s*0/);
  assert.match(css, /@supports \(width: round\(up, 1\.5px, 1px\)\) \{\s*\.fc \.bar-icon \.event-icon \{\s*width: calc\(var\(--mark\) - 2 \* round\(up, \(var\(--mark\) - var\(--icon-size\)\) \/ 2, 1px\)\);/);
  // The title still has a fixed height, and is cut at its sides only so the circle is not clipped.
  const title = rule('.fc .fc-daygrid-event .fc-event-title');
  assert.match(title, /height:\s*var\(--bar-line\)/);
  assert.match(title, /overflow:\s*clip visible/);
  assert.match(rule('.fc .week-items .fc-event-title,\n.fc .more-box .fc-event-title'), /overflow:\s*clip visible/);
  assert.match(rule('.fc .week-items .fc-event-title-container,\n.fc .more-box .fc-event-title-container'), /overflow:\s*clip visible/);
});

test('the white circle prints too', () => {
  const print = css.slice(css.indexOf('@media print'));
  assert.match(print, /\.blocked-swatch,\s*\.fc \.bar-icon \{\s*-webkit-print-color-adjust: exact;\s*print-color-adjust: exact;/);
});
