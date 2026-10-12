import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { createApp } from '../server/app.js';
import { loadConfig } from '../server/config.js';
import { ExcelStore } from '../server/store/excelStore.js';
import { ADMIN, createUser } from '../server/users.js';

process.env.BCRYPT_ROUNDS = '4';

export const PASSWORD = 'test-password-1';

/** A server on a throwaway data directory, with one admin user ("admin"). */
export async function createTestServer(appOptions = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-test-'));
  const config = loadConfig({ DATA_DIR: dataDir });
  const context = { config, store: null, base: '' };
  let server;

  context.start = async () => {
    context.store = await new ExcelStore(config).init();
    server = createApp(context.store, { sessionSecret: 'test-secret', ...appOptions }).listen(0);
    await new Promise((resolve) => server.once('listening', resolve));
    context.base = `http://localhost:${server.address().port}`;
  };
  context.stop = () => new Promise((resolve) => server.close(resolve));
  context.cleanup = async () => {
    await context.stop();
    await fs.rm(dataDir, { recursive: true, force: true });
  };

  /** A browser-like client that remembers its session cookie. */
  context.client = () => {
    let cookie = '';
    const api = async (method, url, body) => {
      const response = await fetch(context.base + url, {
        method,
        headers: { 'content-type': 'application/json', cookie },
        body: body && JSON.stringify(body),
      });
      const setCookie = response.headers.get('set-cookie');
      if (setCookie) cookie = setCookie.split(';')[0];
      return response;
    };
    api.login = (username, password = PASSWORD) =>
      api('POST', '/api/auth/login', { username, password });
    return api;
  };

  context.sheetRows = async (sheetName) => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(config.file);
    const rows = [];
    workbook.getWorksheet(sheetName).eachRow((row) => rows.push(row.values.slice(1)));
    return rows;
  };

  await context.start();
  await createUser(context.store, {
    username: 'admin', fullName: 'מנהל בדיקות', password: PASSWORD, role: ADMIN,
  });
  return context;
}

export const sampleEvent = (overrides = {}) => ({
  title: 'כנס שנתי',
  startDate: '2026-11-03',
  endDate: '2026-11-05',
  unitId: 'U-ROOT',
  categoryId: 'C-EVENT',
  ...overrides,
});
