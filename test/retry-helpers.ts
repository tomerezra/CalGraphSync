// Shared by the tests of saves made again (retry.test.ts, save-outcome.test.ts): a stand-in
// SharePoint library, browsers on it, and a way to make a save's read-back check miss.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { Backend } from '../client/src/files/backend.ts';
import { Database, SETTINGS_FILE } from '../client/src/files/database.ts';
import { ApiError } from '../client/src/files/rules.ts';
import { FolderStorage, StorageError } from '../client/src/files/storage.ts';
import { createFakeSharePoint, FOLDER } from '../scripts/fakeSharePoint.js';

export const PASSWORD = 'test-password-1';

export async function library() {
  const dataDir = await fs.mkdtemp(path.join(os.tmpdir(), 'calendar-retry-'));
  const server = createFakeSharePoint({ dataDir, options: { delayMs: 5, ifMatch: false } });
  await new Promise((resolve) => server.listen(0, () => resolve(undefined)));
  const folderUrl = `http://127.0.0.1:${(server.address() as any).port}${encodeURI(FOLDER)}`;

  function browser() {
    const memory = new Map<string, string>();
    const session = {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
    const storage = new FolderStorage(folderUrl);
    const backend = new Backend(new Database(storage), session, 4, true);
    const api = (method: string, url: string, body?: unknown) => backend.handle(method, url, body);
    return Object.assign(api, {
      storage,
      login: (username: string, password = PASSWORD) => api('POST', '/api/auth/login', { username, password }),
    });
  }

  return {
    browser,
    folderUrl,
    close: async () => {
      await new Promise((resolve) => server.close(() => resolve(undefined)));
      await fs.rm(dataDir, { recursive: true, force: true });
    },
  };
}

export type Browser = ReturnType<Awaited<ReturnType<typeof library>>['browser']>;

/** How a read of the file answers once the save was written: "not there", or a network failure. */
export type Answer = 'missing' | 'network';

export interface MissOptions {
  /** The file whose read-back is made to miss (the settings file unless said otherwise). */
  file?: (name: string) => boolean;
  /**
   * How the next reads of that file answer after its first successful write, one by one (then as
   * usual): "missing" once by default. 'down' - every read of that file fails, to the end.
   */
  answers?: Answer[] | 'down';
}

/**
 * Runs `action` on `browser` so that its save goes through, but the check that reads it back
 * misses it once: after the first successful write of the settings file (or of `options.file`),
 * the next read of that file answers "not there" (or as `options.answers` say). Resolves with
 * what `action` returned, and asserts that a retry really followed (the folder was looked at
 * again after the missed check).
 */
export async function withMissedCheck<T>(browser: Browser, action: () => Promise<T>, options: MissOptions = {}): Promise<T> {
  const target = options.file ?? ((name: string) => name === SETTINGS_FILE);
  const answers = options.answers ?? ['missing'];
  let given = 0;
  const { read, write, etag } = browser.storage;
  let written = false;
  let missed = false;
  let callsAfterMiss = 0;
  browser.storage.write = async (name: string, text: string, ifMatch?: string | null) => {
    if (missed) callsAfterMiss += 1;
    const result = await write.call(browser.storage, name, text, ifMatch ?? null);
    if (target(name) && result === 'ok') written = true;
    return result;
  };
  browser.storage.read = async (name: string) => {
    if (missed) callsAfterMiss += 1;
    if (target(name) && written && (answers === 'down' || given < answers.length)) {
      missed = true;
      const answer = answers === 'down' ? 'network' : answers[given++];
      if (answer === 'network') throw new StorageError('אין תקשורת עם SharePoint.', 0, true);
      return null;
    }
    return read.call(browser.storage, name);
  };
  browser.storage.etag = async (name: string) => {
    if (missed) callsAfterMiss += 1;
    return etag.call(browser.storage, name);
  };
  try {
    const result = await action();
    assert.ok(missed, 'the read-back check was made to miss the save');
    assert.ok(callsAfterMiss > 0, 'the save was made again after the missed check');
    if (Array.isArray(answers)) assert.equal(given, answers.length, 'every planned answer was given');
    return result;
  } finally {
    browser.storage.read = read;
    browser.storage.write = write;
    browser.storage.etag = etag;
  }
}

export const refused = (expected: number, pattern?: RegExp) => (error: unknown) =>
  (error instanceof ApiError || error instanceof StorageError) && error.status === expected && (!pattern || pattern.test(error.message));

