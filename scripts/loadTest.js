// Load test: many editors saving at the same moment into a workbook of a given size.
// Runs against a throwaway copy, never the real data.  npm run load-test
//   EVENTS=5000   events already in the workbook
//   EDITORS=20    editors working at once
//   WRITES=5      saves each editor makes, one after the other
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { createApp } from '../server/app.js';
import { loadConfig } from '../server/config.js';
import { ExcelStore } from '../server/store/excelStore.js';
import { ADMIN, createUser, EDITOR } from '../server/users.js';

process.env.BCRYPT_ROUNDS = '4';
const EVENTS = Number(process.env.EVENTS ?? 5000);
const EDITORS = Number(process.env.EDITORS ?? 20);
const WRITES = Number(process.env.WRITES ?? 5);
const PASSWORD = 'load-test-password';

const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-load-'));
const config = loadConfig({ DATA_DIR: dataDir });
const seconds = (ms) => `${(ms / 1000).toFixed(2)} שנ׳`;

try {
  let store = await new ExcelStore(config).init();
  await createUser(store, { username: 'admin', fullName: 'מנהל', password: PASSWORD, role: ADMIN });
  for (let i = 0; i < EDITORS; i++) {
    await createUser(store, {
      username: `editor${i}`, fullName: `עורך ${i}`, password: PASSWORD, role: EDITOR, unitId: 'U-ROOT',
    });
  }
  const stamp = new Date().toISOString();
  await store.mutate((tables) => {
    for (let i = 0; i < EVENTS; i++) {
      const day = String((i % 28) + 1).padStart(2, '0');
      const month = String((i % 12) + 1).padStart(2, '0');
      tables.events.push({
        id: `E-SEED-${i}`, title: `מופע קיים ${i}`, startDate: `2026-${month}-${day}`, endDate: `2026-${month}-${day}`,
        startTime: '', endTime: '', unitId: 'U-ROOT', categoryId: 'C-EVENT', location: 'אולם', description: 'תיאור קצר',
        status: 'מתוכנן', showInGraph: false, createdBy: 'admin', createdAt: stamp, updatedBy: 'admin', updatedAt: stamp, version: 1,
      });
    }
  });
  const fileSize = (await fs.stat(config.file)).size;

  let server = createApp(store, { sessionSecret: 'load-test' }).listen(0);
  await new Promise((resolve) => server.once('listening', resolve));
  const base = `http://localhost:${server.address().port}`;

  // Each editor logs in, then adds an event and keeps editing it.
  const latencies = [];
  async function editor(index) {
    const login = await fetch(`${base}/api/auth/login`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ username: `editor${index}`, password: PASSWORD }),
    });
    const cookie = login.headers.get('set-cookie').split(';')[0];
    const call = async (method, url, body) => {
      const started = performance.now();
      const response = await fetch(base + url, {
        method, headers: { 'content-type': 'application/json', cookie }, body: JSON.stringify(body),
      });
      latencies.push(performance.now() - started);
      if (!response.ok) throw new Error(`${method} ${url}: ${response.status} ${await response.text()}`);
      return response.json();
    };

    let event = await call('POST', '/api/events', {
      title: `עורך ${index} שמירה 1`, startDate: '2026-06-01', endDate: '2026-06-02', unitId: 'U-ROOT', categoryId: 'C-EVENT',
    });
    for (let write = 2; write <= WRITES; write++) {
      event = await call('PUT', `/api/events/${event.id}`, { title: `עורך ${index} שמירה ${write}`, version: event.version });
    }
    return event;
  }

  const readStarted = performance.now();
  await (await fetch(`${base}/api/events?from=2026-06-01&to=2026-06-30`)).json();
  const readTime = performance.now() - readStarted;

  // Meanwhile a viewer keeps opening the calendar: reading must stay quick while saves are written.
  let saving = true;
  const readsDuringSaves = [];
  const viewer = (async () => {
    while (saving) {
      const readAt = performance.now();
      await (await fetch(`${base}/api/events?from=2026-06-01&to=2026-06-30`)).json();
      readsDuringSaves.push(performance.now() - readAt);
      await new Promise((resolve) => setTimeout(resolve, 100));
    }
  })();

  const started = performance.now();
  const saved = await Promise.all(Array.from({ length: EDITORS }, (_, index) => editor(index)));
  const total = performance.now() - started;
  saving = false;
  await viewer;

  // Restart from the file, as after a crash, and check that every last save is there.
  await new Promise((resolve) => server.close(resolve));
  const restartStarted = performance.now();
  store = await new ExcelStore(config).init();
  const restartTime = performance.now() - restartStarted;
  const byId = new Map(store.table('events').map((event) => [event.id, event]));
  const lost = saved.filter((event) => {
    const stored = byId.get(event.id);
    return !stored || stored.title !== event.title || stored.version !== WRITES;
  });

  latencies.sort((a, b) => a - b);
  const at = (fraction) => latencies[Math.min(latencies.length - 1, Math.floor(latencies.length * fraction))];
  console.log(`מופעים קיימים בקובץ:      ${EVENTS.toLocaleString()} (${(fileSize / 1024 / 1024).toFixed(1)} MB)`);
  console.log(`עורכים בו-זמנית:          ${EDITORS}, ${WRITES} שמירות כל אחד (${latencies.length} שמירות)`);
  console.log(`זמן כולל:                 ${seconds(total)}`);
  console.log(`זמן המתנה לשמירה:         חציון ${seconds(at(0.5))}, 95% ${seconds(at(0.95))}, הארוך ביותר ${seconds(at(1))}`);
  console.log(`קריאת חודש מהלוח:         ${seconds(readTime)}`);
  console.log(`קריאה בזמן שמירות:        הארוכה ביותר ${seconds(Math.max(...readsDuringSaves))} (${readsDuringSaves.length} קריאות)`);
  console.log(`עליית השרת מהקובץ:        ${seconds(restartTime)}`);
  console.log(`מופעים בקובץ אחרי הבדיקה: ${store.table('events').length.toLocaleString()} (צפוי ${(EVENTS + EDITORS).toLocaleString()})`);
  console.log(lost.length === 0 ? 'תוצאה: כל השמירות נשמרו, ללא אובדן.' : `תוצאה: אבדו ${lost.length} שמירות!`);
  process.exitCode = lost.length === 0 && store.table('events').length === EVENTS + EDITORS ? 0 : 1;
} finally {
  await fs.rm(dataDir, { recursive: true, force: true });
}
