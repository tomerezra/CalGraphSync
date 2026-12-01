// Records the FULL 1.7 video in one browser session (the scenes follow each other, so each starts
// where the previous left the data): frames (DPR 2) + timeline.json with named keys "<scene>.<name>".
//   node record/full.mjs   -> ../build/rec-full/{frames/*.png, timeline.json}
// Needs the temporary environment running (node record/env.ts start). Logs in as the EDITOR.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { launch } from './browser.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const env = JSON.parse(fs.readFileSync(path.join(here, '../build/env.json'), 'utf8'));
const VIEW = { width: 1280, height: 800 };
const out = path.join(here, '../build', 'rec-full');
fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(path.join(out, 'frames'), { recursive: true });

const browser = await launch();
const page = await browser.newPage({ viewport: VIEW, deviceScaleFactor: 2, locale: 'he-IL', timezoneId: 'Asia/Jerusalem' });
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
  const b = await locator.first().boundingBox().catch(() => null);
  return b && { x: b.x, y: b.y, w: b.width, h: b.height };
};
async function key(id, rects = {}, extra = {}) {
  const at = await frame();
  const r = {};
  for (const [name, loc] of Object.entries(rects)) r[name] = await rectOf(loc);
  timeline.keys.push({ id, frame: at, cursor: { ...cursor }, rects: r, ...extra });
  console.log('key', id, Object.entries(r).filter(([, v]) => !v).map(([k]) => `MISSING ${k}`).join(' '));
}
const centre = (b) => ({ x: b.x + b.width / 2, y: b.y + b.height / 2 });
async function moveTo(p, steps = 12) {
  await page.mouse.move(p.x, p.y, { steps });
  cursor = { ...p };
}
async function moveOnto(locator, steps = 16) {
  await moveTo(centre(await locator.first().boundingBox()), steps);
  await page.waitForTimeout(250);
}
async function click() { await page.mouse.down(); await page.mouse.up(); }
const ease = (t) => (t < 0.5 ? 2 * t * t : 1 - (-2 * t + 2) ** 2 / 2);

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

const graph = page.locator('.yt');
const scroll = page.locator('.yt-scroll');
const modeSeg = page.locator('.mode-seg');
const planSeg = page.locator('.plan-seg');
const rowsL = page.locator('.yt-scroll .occ-row');
const row = async (name) => {
  const labels = await rowsL.locator('.yt-label').allInnerTexts();
  return rowsL.nth(labels.findIndex((t) => t.includes(name)));
};

// ===== 1. occupancy graph =====
await key('s1.events', { graph, modeSeg, toolbar: page.locator('.yt-toolbar') });
const occBtn = page.locator('.mode-seg button', { hasText: 'תעסוקה' });
await moveOnto(occBtn, 20);
await key('s1.atSwitch', { modeSeg });
await click();
await page.waitForTimeout(900);
await key('s1.occupancy', { graph, modeSeg, rows: scroll, planSeg }, { click: true });
const hoverBar = (await row('שטח דרום')).locator('.occ-bar', { hasText: 'גדוד 75' });
const hb = await hoverBar.boundingBox();
await moveTo({ x: hb.x + hb.width * 0.55, y: hb.y + hb.height / 2 }, 25);
await page.waitForTimeout(700);
await key('s1.hover', { bar: hoverBar, tip: page.locator('.occ-tip'), rows: scroll });

// ===== 2. approved plan and drafts =====
await moveTo({ x: 640, y: 330 }, 12);
await page.waitForTimeout(500);
const roNote = page.locator('.ro-note');
await key('s2.approved', { note: roNote, planSeg, rows: scroll, graph });
const mine = page.getByRole('button', { name: 'מעבר לטיוטה שלי' });
await moveOnto(mine, 18);
await key('s2.atMine', { note: roNote, btn: mine });
await click();
await page.waitForTimeout(900);
await key('s2.mine', { bar: page.locator('.draft-bar'), hint: page.locator('.c-hint'), planSeg, rows: scroll, graph }, { click: true });
const cBtn = page.locator('.plan-seg button', { hasText: "טיוטה ג'" });
await moveOnto(cBtn, 18);
await key('s2.atC', { planSeg, btn: cBtn });
await click();
await page.waitForTimeout(900);
await key('s2.draftC', { bar: page.locator('.draft-bar'), ro: page.locator('.ro-tag'), planSeg, rows: scroll, graph }, { click: true });
// Back to draft ב' off camera (under the next title card).
const bBtn = page.locator('.plan-seg button', { hasText: "טיוטה ב'" });
await moveOnto(bBtn, 4);
await click();
await page.waitForTimeout(900);
await moveTo({ x: 640, y: 400 }, 4);

// ===== 3. new stay with "+" =====
await key('s3.start', { rows: scroll, graph, bar: page.locator('.draft-bar') });
const plus = page.locator('.c-plus[aria-label*="שטח הנגב"]').first();
const negev = await row('שטח הנגב');
await moveOnto(plus, 22);
await key('s3.atPlus', { plus, row: negev, rows: scroll });
await click();
await page.waitForTimeout(600);
const bub = page.locator('.bub');
await key('s3.bubNew', { bubble: bub, plus, row: negev }, { click: true });
const unitBtn = page.locator('.b-units button', { hasText: 'גדוד 78' });
await moveOnto(unitBtn, 16);
await key('s3.atUnit', { bubble: bub, btn: unitBtn });
await click();
await page.waitForTimeout(500);
await key('s3.bubLen', { bubble: bub, len: page.locator('.len-seg') }, { click: true });
const lenBtn = page.locator('.len-seg button', { hasText: '4 חודשים' });
await moveOnto(lenBtn, 16);
await key('s3.atLen', { bubble: bub, btn: lenBtn, len: page.locator('.len-seg') });
await click();
await page.waitForTimeout(500);
const saveBtn = page.locator('.bub button.primary', { hasText: 'שמירה' });
await key('s3.bubSave', { bubble: bub, save: saveBtn }, { click: true });
await moveOnto(saveBtn, 16);
await key('s3.atSave', { bubble: bub, save: saveBtn });
await click();
await page.waitForTimeout(1500);
const newBar = negev.locator('.occ-bar', { hasText: 'גדוד 78' });
await key('s3.saved', { row: negev, bar: newBar, rows: scroll }, { click: true });
await moveTo({ x: 640, y: 720 }, 14);
await page.waitForTimeout(400);
await key('s3.away', { row: negev, rows: scroll });

// ===== 4. drag in the draft =====
const bx = page.locator('.occ-bar[data-stay="BX"]');
const bb = await bx.boundingBox();
const start = { x: bb.x + bb.width / 2, y: bb.y + bb.height / 2 };
const track = await (await row('מחנה הגבעה')).locator('.yt-track').boundingBox();
const dayFrac = (31 + 28 + 31 + 15) / 365;
const target = { x: track.x + track.width * (1 - dayFrac), y: track.y + track.height / 2 };
await moveTo(start, 25);
await page.waitForTimeout(300);
await key('s4.atBar', { bar: bx, source: await row('שטח דרום'), target: await row('מחנה הגבעה'), rows: scroll });
await page.mouse.down();
const dragFrames = [];
for (let i = 1; i <= 48; i += 1) {
  const t = i / 48;
  const tx = ease(Math.min(1, t / 0.75));
  const ty = ease(Math.max(0, (t - 0.65) / 0.35));
  cursor = { x: start.x + (target.x - start.x) * tx, y: start.y + (target.y - start.y) * ty };
  await page.mouse.move(cursor.x, cursor.y);
  await page.waitForTimeout(16);
  dragFrames.push(await frame());
}
await page.waitForTimeout(300);
await key('s4.dragged', { source: await row('שטח דרום'), target: await row('מחנה הגבעה'), rows: scroll }, { dragFrames });
await page.mouse.up();
await page.waitForTimeout(800);
const ok = bub.locator('button.primary', { hasText: 'אישור' });
await key('s4.confirm', { bubble: bub, ok, target: await row('מחנה הגבעה') });
await moveOnto(ok, 18);
await key('s4.atOk', { bubble: bub, ok });
await click();
await page.waitForTimeout(1500);
await key('s4.done', { target: await row('מחנה הגבעה'), source: await row('שטח דרום'), rows: scroll }, { click: true });
// Drag the new stay to the full row "שטח צפון": no room until the end of the year.
const nb = await newBar.boundingBox();
const s2 = { x: nb.x + nb.width / 2, y: nb.y + nb.height / 2 };
const north = await row('שטח צפון');
const nt = await north.locator('.yt-track').boundingBox();
const t2 = { x: s2.x + 30, y: nt.y + nt.height / 2 };
await moveTo(s2, 22);
await page.waitForTimeout(300);
await key('s4.atNew', { bar: newBar, north, row: negev, rows: scroll });
await page.mouse.down();
const pastFrames = [];
for (let i = 1; i <= 40; i += 1) {
  const t = ease(i / 40);
  cursor = { x: s2.x + (t2.x - s2.x) * t, y: s2.y + (t2.y - s2.y) * t };
  await page.mouse.move(cursor.x, cursor.y);
  await page.waitForTimeout(16);
  pastFrames.push(await frame());
}
await page.waitForTimeout(400);
await key('s4.past', { north, row: negev, rows: scroll, tip: page.locator('.occ-tip, .drag-tip').first() }, { dragFrames: pastFrames });
await page.mouse.up();
await page.waitForTimeout(800);
const closeX = bub.locator('.close');
await key('s4.cannot', { bubble: bub, bar: newBar, rows: scroll, close: closeX });
await moveOnto(closeX, 16);
await key('s4.atClose', { bubble: bub, close: closeX });
await click();
await page.waitForTimeout(600);
await moveTo({ x: 700, y: 320 }, 10);
await key('s4.closed', { rows: scroll, bar: newBar }, { click: true });

// ===== 5. compare with the approved plan =====
const cmpBtn = page.getByRole('button', { name: 'השוואה למאושרת' });
await moveOnto(cmpBtn, 20);
await key('s5.atCmp', { btn: cmpBtn, bar: page.locator('.draft-bar') });
await click();
await page.waitForTimeout(900);
await moveTo({ x: 640, y: 760 }, 10);
await page.waitForTimeout(300);
await key('s5.cmp', {
  cmpBar: page.locator('.cmp-bar'), rows: scroll, graph, btn: cmpBtn,
  added: page.locator('.occ-bar[data-stay="BX"]'), changed: page.locator('.occ-bar[data-stay="B5"]'),
  deleted: page.locator('.cmp-del'), newBar, south: await row('שטח דרום'), hill: await row('מחנה הגבעה'), negev,
}, { click: true });

// ===== 6. stays in the monthly calendar =====
const monthBtn = page.getByText('לוח חודשי', { exact: true });
await moveOnto(monthBtn, 20);
await key('s6.atMonth', { btn: monthBtn });
await click();
await page.waitForTimeout(1200);
const evt = page.locator('.fc-event:visible', { hasText: "תחילת גדוד 77 ב'מחנה החורש'" });
await key('s6.month', { cal: page.locator('.fc'), evt, week: page.locator('.fc-event:visible', { hasText: "גדוד 71 ב'שטח צפון'" }) }, { click: true });
await moveOnto(evt, 22);
await key('s6.atEvt', { evt, cal: page.locator('.fc') });
await click();
await page.waitForTimeout(800);
const dlg = page.locator('dialog[open]').last();
const openBtn = page.getByRole('button', { name: 'פתח בתעסוקה' });
await key('s6.details', { dialog: dlg, open: openBtn }, { click: true });
await moveOnto(openBtn, 16);
await key('s6.atOpen', { dialog: dlg, open: openBtn });
await click();
await page.waitForTimeout(1500);
await moveTo({ x: 900, y: 760 }, 10);
await page.waitForTimeout(300);
await key('s6.opened', { bubble: bub, graph, rows: scroll, bar: page.locator('.occ-bar.is-flash, .occ-bar[data-stay="P16"]') , planSeg }, { click: true });

fs.writeFileSync(path.join(out, 'timeline.json'), JSON.stringify(timeline, null, 1));
await browser.close();
console.log(`frames: ${timeline.frames.length}`);
