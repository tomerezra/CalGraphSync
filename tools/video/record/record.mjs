// Records the site for one scene as still frames (DPR 2) plus a timeline of "keys": the frame, the
// cursor position and the rectangles of the elements the camera will aim at. The cursor is drawn
// later by render.py, so moves between keys need no frames unless the screen changes (a drag).
//
//   node record/record.mjs occupancy        -> ../build/rec-occupancy/{frames/*.png, timeline.json}
//
// Needs the temporary environment running (node record/env.ts start). Logs in as the EDITOR.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { launch } from './browser.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const env = JSON.parse(fs.readFileSync(path.join(here, '../build/env.json'), 'utf8'));
const VIEW = { width: 1280, height: 800 };

const scene = process.argv[2] ?? 'occupancy';
const out = path.join(here, '../build', `rec-${scene}`);
fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(path.join(out, 'frames'), { recursive: true });

const browser = await launch();
const page = await browser.newPage({ viewport: VIEW, deviceScaleFactor: 2, locale: 'he-IL', timezoneId: 'Asia/Jerusalem' });
// The page clock: mid-January of the sample year, so every stay and event is ahead.
await page.clock.install({ time: new Date(`${env.year}-01-12T09:00:00+02:00`) });
await page.clock.resume();
page.on('pageerror', (e) => console.log('PAGEERROR', e.message));

const timeline = { view: VIEW, scale: 2, keys: [], frames: [] };
let cursor = { x: VIEW.width / 2, y: VIEW.height - 60 };
let n = 0;
async function frame() {
  const file = `frames/${String(n++).padStart(4, '0')}.png`;
  await page.screenshot({ path: path.join(out, file) });
  timeline.frames.push({ file, cursor: { ...cursor } });
  return timeline.frames.length - 1;
}
const rectOf = async (locator) => {
  const b = await locator.first().boundingBox();
  return b && { x: b.x, y: b.y, w: b.width, h: b.height };
};
/** A key: the screen as it is now, named, with the rectangles given. */
async function key(id, rects = {}, extra = {}) {
  const at = await frame();
  const r = {};
  for (const [name, loc] of Object.entries(rects)) r[name] = await rectOf(loc);
  timeline.keys.push({ id, frame: at, cursor: { ...cursor }, rects: r, ...extra });
  console.log('key', id);
}
const centre = (b) => ({ x: b.x + b.width / 2, y: b.y + b.height / 2 });
async function moveTo(p, steps = 12) {
  await page.mouse.move(p.x, p.y, { steps });
  cursor = { ...p };
}

// ---------- the scene ----------
await page.goto(`${env.folderUrl}/calendar.html`);
await page.getByText('התחברות לעריכה').click();
const inputs = page.locator('dialog input');
await inputs.nth(0).fill('editor');
await inputs.nth(1).fill(env.editorPw);
await page.keyboard.press('Enter');
await page.getByRole('button', { name: 'הבנתי' }).click();
await page.getByText('גרף שנתי', { exact: true }).click();
await page.waitForTimeout(800);
await page.mouse.move(cursor.x, cursor.y);

const occBtn = page.locator('.mode-seg button', { hasText: 'תעסוקה' });
const graph = page.locator('.yt');
await key('events', { graph, modeSeg: page.locator('.mode-seg'), toolbar: page.locator('.yt-toolbar') });

// Tap "תעסוקה".
await moveTo(centre(await occBtn.boundingBox()), 20);
await key('atSwitch', { modeSeg: page.locator('.mode-seg') });
await page.mouse.down(); await page.mouse.up();
await page.waitForTimeout(900);
await key('occupancy', { graph, modeSeg: page.locator('.mode-seg'), rows: page.locator('.yt-scroll'), planSeg: page.locator('.plan-seg') }, { click: true });

// Hover a stay: "גדוד 75" in "שטח דרום" (approved).
const rows = page.locator('.yt-scroll .occ-row');
const labels = await rows.locator('.yt-label').allInnerTexts();
const row = (name) => rows.nth(labels.findIndex((t) => t.includes(name)));
const hoverBar = row('שטח דרום').locator('.occ-bar', { hasText: 'גדוד 75' });
const hb = await hoverBar.boundingBox();
await moveTo({ x: hb.x + hb.width * 0.55, y: hb.y + hb.height / 2 }, 25);
await page.waitForTimeout(700);
await key('hover', { bar: hoverBar, tip: page.locator('.occ-tip'), rows: page.locator('.yt-scroll') });

// Draft ב'.
const draftBtn = page.locator('.plan-seg button', { hasText: "טיוטה ב'" });
await moveTo(centre(await draftBtn.boundingBox()), 25);
await page.waitForTimeout(300);
await key('atDraft', { planSeg: page.locator('.plan-seg'), btn: draftBtn });
await page.mouse.down(); await page.mouse.up();
await page.waitForTimeout(900);
await key('draft', { planSeg: page.locator('.plan-seg'), bar: page.locator('.draft-bar'), rows: page.locator('.yt-scroll'), graph }, { click: true });

// Drag "BX" (גדוד 76, last in 'שטח דרום') to the gap in 'מחנה הגבעה'.
const bx = page.locator('.occ-bar[data-stay="BX"]');
const bb = await bx.boundingBox();
const start = { x: bb.x + bb.width / 2, y: bb.y + bb.height / 2 };
const track = await row('מחנה הגבעה').locator('.yt-track').boundingBox();
const dayFrac = (31 + 28 + 31 + 15) / 365; // mid-April, inside the gap
const target = { x: track.x + track.width * (1 - dayFrac), y: track.y + track.height / 2 };
await moveTo(start, 25);
await page.waitForTimeout(300);
await key('atBar', { bar: bx, source: row('שטח דרום'), target: row('מחנה הגבעה'), rows: page.locator('.yt-scroll') });
await page.mouse.down();
const STEPS = 48;
const ease = (t) => (t < 0.5 ? 2 * t * t : 1 - (-2 * t + 2) ** 2 / 2);
const dragFrames = [];
for (let i = 1; i <= STEPS; i += 1) {
  // Along its own row first (no red "אין מקום" on the way), then down into the gap.
  const t = i / STEPS;
  const tx = ease(Math.min(1, t / 0.75));
  const ty = ease(Math.max(0, (t - 0.65) / 0.35));
  cursor = { x: start.x + (target.x - start.x) * tx, y: start.y + (target.y - start.y) * ty };
  await page.mouse.move(cursor.x, cursor.y);
  await page.waitForTimeout(16);
  dragFrames.push(await frame());
}
await page.waitForTimeout(300);
await key('dragged', { source: row('שטח דרום'), target: row('מחנה הגבעה'), rows: page.locator('.yt-scroll') }, { dragFrames });
await page.mouse.up();
await page.waitForTimeout(800);
const bubble = page.locator('.bub');
const ok = bubble.locator('button.primary', { hasText: 'אישור' });
await key('confirm', { bubble, ok, target: row('מחנה הגבעה') });
await moveTo(centre(await ok.boundingBox()), 18);
await page.waitForTimeout(250);
await key('atOk', { bubble, ok });
await page.mouse.down(); await page.mouse.up();
await page.waitForTimeout(1500);
// Move the pointer off the bars so nothing is hovered in the end shot.
await key('done', { target: row('מחנה הגבעה'), source: row('שטח דרום'), rows: page.locator('.yt-scroll'), graph }, { click: true });

fs.writeFileSync(path.join(out, 'timeline.json'), JSON.stringify(timeline, null, 1));
await browser.close();
console.log(`frames: ${timeline.frames.length}`);
