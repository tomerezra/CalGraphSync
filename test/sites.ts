// Both versions of the site behind one interface, so that the same scenario can run against the
// server (over HTTP) and against the version without a server (in-browser API on a stand-in
// SharePoint library).
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { Backend, type SessionStore } from '../client/src/files/backend.ts';
import { Database } from '../client/src/files/database.ts';
import { ApiError } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';
import { createTestServer, PASSWORD } from './helpers.js';

export { PASSWORD };
export const EDITOR = 'עורך מסגרת';

/** Calls the site's API; resolves with the answer, or rejects with an error that has its status. */
export type Api = ((method: string, url: string, body?: unknown) => Promise<any>) & {
  login: (username: string) => Promise<unknown>;
  /** The same visitor, still logged in, as if the page were opened again (nothing read before is reused). */
  reopen: () => Api;
  /** The SharePoint version only: the in-browser API itself (for Excel, which is not a request). */
  backend?: Backend;
};

export interface Site {
  /** A new visitor, not logged in. */
  visitor(): Api;
  /** The administrator, logged in. */
  admin: Api;
  close(): Promise<void>;
  /** The SharePoint version only: the local folder that holds the library's files. */
  dataDir?: string;
  /** The SharePoint version only: the library's address, for browsers of a test's own making. */
  folderUrl?: string;
}

export async function serverSite(): Promise<Site> {
  // helpers.js (plain JavaScript) adds `client` and `cleanup` to its context after making it.
  const ctx: any = await createTestServer();
  const visitor = (): Api => {
    const client = ctx.client();
    const api = async (method: string, url: string, body?: unknown) => {
      const response = await client(method, url, body);
      const text = await response.text();
      const parsed = text ? JSON.parse(text) : undefined;
      if (!response.ok) throw Object.assign(new Error(parsed?.error ?? text), { status: response.status });
      return parsed;
    };
    const self: Api = Object.assign(api, {
      login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }),
      reopen: () => self,
    });
    return self;
  };
  const admin = visitor();
  await admin.login('admin');
  return { visitor, admin, close: () => ctx.cleanup() };
}

// ---------- the pieces of a browser of the SharePoint version ----------

/**
 * The stand-in SharePoint folder (scripts/fakeSharePoint.js) on a free port, over an empty local
 * folder named `prefix`...; `options` go to the stand-in (say, `delayMs` or `ifMatch: false`).
 * `close` stops it and deletes the local folder.
 */
export async function fakeFolder(prefix = 'calendar-', options: Record<string, unknown> = {}) {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), prefix));
  const server = createFakeSharePoint({ dataDir, options });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  const port: number = (server.address() as any).port;
  const folderUrl = `http://127.0.0.1:${port}${encodeURI(FOLDER)}`;
  return {
    dataDir,
    folderUrl,
    port,
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

/**
 * The stand-in for the browser tab's sessionStorage, where the site keeps who is logged in. Give
 * another browser's `memory` to have it signed in as that one is.
 */
export function memorySession(memory = new Map<string, string>()): SessionStore {
  return {
    getItem: (key: string) => memory.get(key) ?? null,
    setItem: (key: string, value: string) => void memory.set(key, value),
    removeItem: (key: string) => void memory.delete(key),
  };
}

/**
 * Password hashing rounds in tests: 4, the fewest bcrypt allows, so that the many logins of the tests
 * stay fast (the site itself uses HASH_ROUNDS, client/src/files/context.ts).
 */
export const TEST_HASH_ROUNDS = 4;

/**
 * The site's in-browser API on `database`, as the page makes it, with test-speed hashing. Event changes
 * are saved before each call returns (`waitForSaves`), unless false - then in the background, as on the page.
 */
export function testBackend(database: Database, session: SessionStore, waitForSaves = true) {
  return new Backend(database, session, TEST_HASH_ROUNDS, waitForSaves);
}

/**
 * The SharePoint version on the stand-in folder. `wrapFetch`, when given, stands between every
 * browser of the site and the folder (say, to answer one file with a sign-in page).
 */
export async function folderSite(options: { wrapFetch?: (inner: typeof fetch) => typeof fetch } = {}): Promise<Site> {
  const { dataDir, folderUrl, close } = await fakeFolder('calendar-layers-');
  const visitor = (memory = new Map<string, string>()): Api => {
    const session = memorySession(memory);
    const backend = testBackend(new Database(new FolderStorage(folderUrl, options.wrapFetch?.((...args) => fetch(...args)))), session);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    return Object.assign(api, {
      login: (username: string) => api('POST', '/api/auth/login', { username, password: PASSWORD }),
      reopen: () => visitor(memory),
      backend,
    });
  };
  const admin = visitor();
  await admin('POST', '/api/setup', { username: 'admin', fullName: 'מנהל', password: PASSWORD });
  return {
    visitor: () => visitor(),
    admin,
    dataDir,
    folderUrl,
    close,
  };
}

/** An error with this status (an ApiError, a StorageError, or a server's answer) - and, when given, a message that matches `pattern`. */
export const refused = (status: number, pattern?: RegExp) => (error: any) =>
  (error instanceof ApiError || error instanceof StorageError || 'status' in error) && error.status === status && (!pattern || pattern.test(error.message));

/** Both versions, by name, for running one scenario against each. */
export const SITES = [['server', serverSite], ['no server', folderSite]] as const;

