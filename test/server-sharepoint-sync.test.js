// The frozen server version (server/, see docs/next-steps.md): its copy of the Excel data file to a
// SharePoint folder and back (server/sharepoint.js). Not the SharePoint version of the site - that one
// is tested on the stand-in folder (test/sites.ts, folderSite).
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { after, before, test } from 'node:test';
import ExcelJS from 'exceljs';
import { loadConfig } from '../server/config.js';
import { createSharePointFolder, restoreFromSharePointFolder } from '../server/sharepoint.js';
import { ExcelStore } from '../server/store/excelStore.js';
import { SHEETS } from '../server/store/schema.js';
import { createTestServer, sampleEvent } from './helpers.js';

const SHAREPOINT = 'https://contoso.sharepoint.com';

let ctx;
let admin;
let folder;
let sharePoint;

async function titlesIn(file) {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(file);
  const titles = [];
  workbook.getWorksheet(SHEETS.events.name).eachRow((row, n) => n > 1 && titles.push(row.values[2]));
  return titles;
}

before(async () => {
  folder = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-sharepoint-'));
  // The folder object needs the paths before the server exists; the server reports its status.
  const holder = { status: () => sharePoint.status() };
  ctx = await createTestServer({ embedOrigins: [SHAREPOINT], trustProxy: 1, sharePoint: holder });
  sharePoint = createSharePointFolder({ folder, file: ctx.config.file, backupDir: ctx.config.backupDir });
  ctx.store.onSaved = () => sharePoint.schedule();
  admin = ctx.client();
  await admin.login('admin');
});

after(async () => {
  await ctx.cleanup();
  await fs.rm(folder, { recursive: true, force: true });
});

test('every save reaches the SharePoint folder, backups included', async () => {
  await admin('POST', '/api/events', sampleEvent({ title: 'נשמר ל-SharePoint' }));
  await sharePoint.flush();

  assert.deepEqual(await titlesIn(path.join(folder, 'calendar.xlsx')), ['נשמר ל-SharePoint']);
  assert.deepEqual(await fs.readdir(path.join(folder, 'backups')), await fs.readdir(ctx.config.backupDir));
  assert.ok(!(await fs.readdir(folder)).some((name) => name.endsWith('.tmp')), 'no half-written files');

  const status = await (await admin('GET', '/api/sharepoint')).json();
  assert.equal(status.folder, folder);
  assert.equal(status.error, null);
  assert.ok(Date.parse(status.lastSavedAt) > Date.now() - 60_000);
  assert.equal((await ctx.client()('GET', '/api/sharepoint')).status, 401);
});

test('an unreachable folder does not fail saves, and is reported', async () => {
  const broken = createSharePointFolder({
    folder: path.join(folder, 'calendar.xlsx', 'not-a-folder'),
    file: ctx.config.file,
    backupDir: ctx.config.backupDir,
  });
  const working = sharePoint;
  sharePoint = broken;
  try {
    const response = await admin('POST', '/api/events', sampleEvent({ title: 'נשמר למרות התקלה' }));
    assert.equal(response.status, 201);
    await broken.flush();
    const status = await (await admin('GET', '/api/sharepoint')).json();
    assert.ok(status.error, 'the failure is visible to the administrator');
    assert.equal(status.lastSavedAt, null);
  } finally {
    sharePoint = working;
  }
  // Once the folder is back, the next copy brings it up to date.
  await sharePoint.flush();
  assert.ok((await titlesIn(path.join(folder, 'calendar.xlsx'))).includes('נשמר למרות התקלה'));
});

test('a server with no data starts from the SharePoint folder', async () => {
  await sharePoint.flush();
  const freshDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-fresh-'));
  try {
    const config = loadConfig({ DATA_DIR: freshDir });
    const location = { folder, file: config.file, backupDir: config.backupDir };
    assert.equal(await restoreFromSharePointFolder(location), true);
    assert.equal(await restoreFromSharePointFolder(location), false, 'existing local data is never replaced');

    const store = await new ExcelStore(config).init();
    assert.deepEqual(
      store.table('events').map((event) => event.title).sort(),
      ['נשמר ל-SharePoint', 'נשמר למרות התקלה'].sort(),
    );
    assert.equal(store.table('users').length, 1, 'users come along, so people can still log in');
  } finally {
    await fs.rm(freshDir, { recursive: true, force: true });
  }
});

test('only the configured SharePoint site may show the calendar inside its pages', async () => {
  const embedded = (await admin('GET', '/api/health')).headers.get('content-security-policy');
  assert.match(embedded, new RegExp(`frame-ancestors 'self' ${SHAREPOINT}`));

  const plain = await createTestServer();
  try {
    const policy = (await plain.client()('GET', '/api/health')).headers.get('content-security-policy');
    assert.match(policy, /frame-ancestors 'none'/);
  } finally {
    await plain.cleanup();
  }
});

test('inside SharePoint over HTTPS the login cookie is one the browser will send', async () => {
  const login = (headers) =>
    fetch(`${ctx.base}/api/auth/login`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', ...headers },
      body: JSON.stringify({ username: 'admin', password: 'test-password-1' }),
    });

  const https = (await login({ 'x-forwarded-proto': 'https' })).headers.get('set-cookie');
  assert.match(https, /SameSite=None/);
  assert.match(https, /Partitioned/);
  assert.match(https, /Secure/);
  assert.match(https, /HttpOnly/);

  // Without HTTPS such a cookie would be refused by browsers, so the strict one is kept.
  const http = (await login({})).headers.get('set-cookie');
  assert.match(http, /SameSite=Strict/);
  assert.doesNotMatch(http, /Partitioned|Secure/);
});

test('changes are refused when they come from a page of another site', async () => {
  const cookie = (await admin.login('admin')).headers.get('set-cookie').split(';')[0];
  const post = (origin) =>
    fetch(`${ctx.base}/api/events`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', cookie, ...(origin ? { origin } : {}) },
      body: JSON.stringify(sampleEvent({ title: `מ-${origin}` })),
    });

  assert.equal((await post('https://evil.example')).status, 403);
  // Even the SharePoint site itself: it shows the calendar, it does not act for the user.
  assert.equal((await post(SHAREPOINT)).status, 403);
  assert.equal((await post(ctx.base)).status, 201);

  // Reading is not affected.
  const read = await fetch(`${ctx.base}/api/events`, { headers: { origin: 'https://evil.example' } });
  assert.equal(read.status, 200);
  // Behind the organisation's reverse proxy, the public address counts as the site's own.
  const proxied = await fetch(`${ctx.base}/api/auth/logout`, {
    method: 'POST',
    headers: { origin: 'https://calendar.corp.example', 'x-forwarded-host': 'calendar.corp.example' },
  });
  assert.equal(proxied.status, 204);
});
