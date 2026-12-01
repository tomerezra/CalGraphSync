// Temporary environment for recording: a fake SharePoint folder (scripts/fakeSharePoint.js) serving the
// current sharepoint/calendar.html, seeded with sample data. Never touches sharepoint-trial.
//
//   node record/env.ts start   -> seeds a fresh data folder in ../build/env-data, serves it, writes ../build/env.json
//   node record/env.ts stop    -> stops the server and deletes the data folder and logins
//
// Logins: an administrator and an editor, with passwords generated inside a browser page
// (crypto.getRandomValues) and kept only in ../build/env.json (mode 600, deleted on stop).
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { spawn } from 'node:child_process';
import { launch } from './browser.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const REPO = path.resolve(here, '../../..');   // the repository root (tools/video/record -> repo)
const BUILD = path.resolve(here, '../build');
const DATA = path.join(BUILD, 'env-data');
const STATE = path.join(BUILD, 'env.json');

const { Backend } = await import(`${REPO}/client/src/files/backend.ts`);
const { Database } = await import(`${REPO}/client/src/files/database.ts`);
const { FolderStorage } = await import(`${REPO}/client/src/files/storage.ts`);
const { FOLDER } = await import(`${REPO}/scripts/fakeSharePoint.js`);

/** The sample year shown in the video; the page clock is set inside it (see record.mjs). */
export const YEAR = 2027;

async function freePort() {
  const net = await import('node:net');
  return new Promise<number>((resolve) => { const s = net.createServer(); s.listen(0, () => { const p = (s.address() as any).port; s.close(() => resolve(p)); }); });
}

async function start() {
  fs.rmSync(DATA, { recursive: true, force: true });
  fs.mkdirSync(DATA, { recursive: true });
  if (!fs.existsSync(path.join(REPO, 'sharepoint/calendar.html'))) throw new Error('sharepoint/calendar.html is missing - run npm run build:sharepoint first');
  const port = await freePort();
  // The server runs as its own process so the recorder can use it.
  const child = spawn(process.execPath, [path.join(REPO, 'scripts/fakeSharePoint.js'), String(port)], {
    env: { ...process.env, FAKE_SP_DIR: DATA }, cwd: REPO, detached: true, stdio: 'ignore',
  });
  child.unref();
  const folderUrl = `http://127.0.0.1:${port}${encodeURI(FOLDER)}`;
  for (let i = 0; i < 50; i += 1) { try { await fetch(`${folderUrl}/calendar.html`, { method: 'HEAD' }); break; } catch { await new Promise((r) => setTimeout(r, 200)); } }

  // Passwords generated inside a page.
  const browser = await launch();
  const page = await browser.newPage();
  const [adminPw, editorPw] = await page.evaluate(() => [0, 1].map(() => Array.from(crypto.getRandomValues(new Uint8Array(12)), (b) => (b % 36).toString(36)).join('') + 'A9'));
  await browser.close();

  const visitor = () => {
    const memory = new Map<string, string>();
    const session = { getItem: (k: string) => memory.get(k) ?? null, setItem: (k: string, v: string) => void memory.set(k, v), removeItem: (k: string) => void memory.delete(k) };
    const backend = new Backend(new Database(new FolderStorage(folderUrl)), session, 4, true);
    return (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
  };
  const admin = visitor();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל המערכת', password: adminPw });

  // מסגרות: the editor's top מסגרת owns draft ב'.
  const top = await admin('POST', '/api/units', { name: 'חטיבה 7', parentId: '' });
  const other = await admin('POST', '/api/units', { name: 'חטיבה 8', parentId: '' });
  const names = ['גדוד 71', 'גדוד 72', 'גדוד 73', 'גדוד 74', 'גדוד 75', 'גדוד 76', 'גדוד 77', 'גדוד 78', 'גדוד 79'];
  const bats: any[] = [];
  for (const name of names) bats.push(await admin('POST', '/api/units', { name, parentId: top.id }));
  const otherBat = await admin('POST', '/api/units', { name: 'גדוד 81', parentId: other.id });
  for (const unit of [...bats, otherBat]) await admin('PUT', `/api/units/${unit.id}/schedulable`, { schedulable: true });
  await admin('PUT', '/api/occupancy/owners', { B: top.id, C: other.id });

  const spaceNames = ['שטח צפון', 'שטח דרום', 'מחנה הגבעה', 'שטח אימונים', 'בסיס העמק', 'מחנה החורש', 'שטח הנגב'];
  const spaces: any[] = [];
  for (const name of spaceNames) spaces.push(await admin('POST', '/api/spaces', { name, unitId: top.id }));

  await admin('POST', '/api/users', { username: 'editor', fullName: 'דנה כהן', password: editorPw, role: 'עורך מסגרת', unitId: top.id });

  // Stays: approved plan, and draft ב' a copy of it with a gap in "מחנה הגבעה" (row 2) for the drag.
  const y = YEAR;
  const d = (m: number, day: number) => `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
  const plan: [number, number, [number, number], [number, number]][] = [
    // space, battalion, start(m,d), end(m,d) - no battalion is in two places at once
    [0, 0, [1, 1], [3, 31]], [0, 1, [4, 1], [7, 15]], [0, 2, [7, 16], [12, 31]],
    [1, 3, [1, 1], [5, 31]], [1, 4, [6, 1], [9, 30]], [1, 0, [10, 1], [12, 31]],
    [2, 1, [1, 1], [3, 15]], [2, 6, [6, 15], [12, 31]],
    [3, 2, [1, 1], [4, 30]], [3, 0, [5, 1], [8, 31]], [3, 3, [9, 1], [12, 31]],
    [4, 4, [1, 1], [2, 28]], [4, 7, [3, 1], [6, 14]], [4, 8, [6, 15], [12, 31]],
    [5, 5, [1, 1], [1, 31]], [5, 6, [2, 1], [6, 14]], [5, 7, [6, 15], [9, 15]], [5, 1, [9, 16], [12, 31]],
    [6, 8, [1, 1], [6, 14]], [6, 5, [6, 15], [9, 30]], [6, 4, [10, 1], [12, 31]],
  ];
  const now = `${y}-01-10T08:00:00.000Z`;
  const stays: any[] = [];
  plan.forEach(([s, b, [m1, d1], [m2, d2]], i) => {
    const base = { spaceId: spaces[s].id, unitId: bats[b].id, start: d(m1, d1), end: d(m2, d2), version: 1, updatedAt: now, updatedBy: 'admin' };
    stays.push({ id: `P${i}`, plan: 'approved', ...base });
    stays.push({ id: `B${i}`, plan: 'B', originId: `P${i}`, ...base });
  });
  // One extra draft stay the editor will drag into the gap in "מחנה הגבעה" (16.3-14.6).
  stays.push({ id: 'BX', plan: 'B', spaceId: spaces[1].id, unitId: bats[5].id, start: d(12, 1), end: d(12, 31), version: 1, updatedAt: now, updatedBy: 'admin' });
  // Keep row "שטח דרום" whole in the draft: the moved stay's place is then filled by the next one.
  // Full video: draft ב' also ends "שטח הנגב" without its last stay (a free row end for "+",
  // and a deleted stay in the compare view); draft ג' (חטיבה 8) is a copy with one change.
  const drop = new Set(['B5', 'B20']);
  const extra = [
    { ...stays.find((o) => o.id === 'B5'), id: 'B5', end: d(11, 30) },
  ];
  const cStays = plan.map((_, i) => ({ ...stays.find((o) => o.id === `P${i}`), id: `C${i}`, plan: 'C', originId: `P${i}` }));
  const c3 = cStays[3]; c3.end = d(4, 30);
  const c4 = cStays[4]; c4.start = d(5, 1);
  const db = new Database(new FolderStorage(folderUrl));
  await db.mutate((draft: any) => { draft.stays = stays.filter((one) => !drop.has(one.id)).concat(extra, cStays); });

  // A few events shown in the yearly graph ("מופעים").
  const events: [number, string, [number, number], [number, number]][] = [
    [0, 'תרגיל חטיבתי', [2, 7], [2, 18]], [1, 'השתלמות מפקדים', [3, 14], [3, 18]], [2, 'אימון ירי', [4, 4], [4, 22]],
    [3, 'כנס הדרכה', [5, 9], [5, 12]], [4, 'מבחן כשירות', [6, 6], [6, 24]], [5, 'סיור שטח', [7, 11], [7, 15]],
    [6, 'אימון לילה', [8, 15], [8, 26]], [7, 'תרגיל גדודי', [9, 19], [10, 1]], [8, 'יום עיון', [10, 24], [10, 28]],
    [0, 'אימון מסכם', [11, 7], [11, 25]], [3, 'סדנת צוות', [1, 17], [1, 21]], [6, 'השתלמות', [12, 5], [12, 9]],
  ];
  for (const [b, title, [m1, d1], [m2, d2]] of events) {
    await admin('POST', '/api/events', { title, startDate: d(m1, d1), endDate: d(m2, d2), unitId: bats[b].id, categoryId: 'C-EVENT', showInGraph: true });
  }

  fs.writeFileSync(STATE, JSON.stringify({ pid: child.pid, port, folderUrl, editorPw, adminPw, year: y }), { mode: 0o600 });
  console.log(`serving ${folderUrl}/calendar.html (pid ${child.pid})`);
}

function stop() {
  if (fs.existsSync(STATE)) {
    const { pid } = JSON.parse(fs.readFileSync(STATE, 'utf8'));
    try { process.kill(-pid); } catch { try { process.kill(pid); } catch { /* gone */ } }
    fs.rmSync(STATE, { force: true });
  }
  fs.rmSync(DATA, { recursive: true, force: true });
  console.log('stopped and cleaned');
}

if (process.argv[2] === 'start') await start();
else if (process.argv[2] === 'stop') stop();
