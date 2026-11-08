// Both versions of the site behind one interface, so that the same scenario can run against the
// server (over HTTP) and against the version without a server (in-browser API on a stand-in
// SharePoint library).
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { Backend } from '../client/src/files/backend.ts';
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
  const ctx = await createTestServer();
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

/**
 * The SharePoint version on the stand-in folder. `wrapFetch`, when given, stands between every
 * browser of the site and the folder (say, to answer one file with a sign-in page).
 */
export async function folderSite(options: { wrapFetch?: (inner: typeof fetch) => typeof fetch } = {}): Promise<Site> {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-layers-'));
  const server = createFakeSharePoint({ dataDir });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  const folderUrl = `http://127.0.0.1:${(server.address() as any).port}${encodeURI(FOLDER)}`;
  const visitor = (memory = new Map<string, string>()): Api => {
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const backend = new Backend(new Database(new FolderStorage(folderUrl, options.wrapFetch?.((...args) => fetch(...args)))), session, 4, true);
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
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

export const refused = (status: number) => (error: any) =>
  (error instanceof ApiError || error instanceof StorageError || 'status' in error) && error.status === status;

/** Both versions, by name, for running one scenario against each. */
export const SITES = [['server', serverSite], ['no server', folderSite]] as const;

