// The compact event bars of the month view (SharePoint version, stage 3 parts 3 and 4): the day
// bars, the week-column bars and the "+N" lists share one rule, and the week number block is as tall
// as a day's number area, so the first items line up. Layout itself was measured in a browser; this
// guards the shared rule in client/src/styles.css against drifting apart.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';

const css = fs.readFileSync(new URL('../client/src/styles.css', import.meta.url), 'utf8');
/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}

test('compact bars: 11.5px letters on a 13px line, scaled with the wide-screen text size', () => {
  assert.match(css, /--bar-font:\s*calc\(11\.5px \* var\(--text-scale\)\)/);
  assert.match(css, /--bar-line:\s*calc\(13px \* var\(--text-scale\)\)/);
  const bar = rule('.fc .fc-daygrid-event');
  assert.match(bar, /font-size:\s*var\(--bar-font\)/);
  assert.match(bar, /line-height:\s*var\(--bar-line\)/);
  // The title has a fixed height, so an icon or a mark never makes one bar taller than another.
  const title = rule('.fc .fc-daygrid-event .fc-event-title');
  assert.match(title, /height:\s*var\(--bar-line\)/);
  assert.match(title, /padding:\s*0 1px/);
  assert.match(rule('.fc .fc-daygrid-more-link'), /line-height:\s*var\(--bar-line\)/);
});

test('the week number block is as tall as a day\'s number area', () => {
  assert.match(rule('.fc .fc-daygrid-day-top'), /height:\s*var\(--day-top\)/);
  const weekNum = rule('.fc .week-num');
  assert.match(weekNum, /height:\s*var\(--day-top\)/);
  assert.match(weekNum, /margin:\s*0 4px;/);
  // 1px above the first item, as FullCalendar leaves above a day's bars.
  assert.match(rule('.fc .week-items'), /padding:\s*1px 2px 2px/);
});
