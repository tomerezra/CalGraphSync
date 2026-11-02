// The file-only version in the browser: one backend for the page, working on the SharePoint folder
// the page was opened from.
import { Backend } from './backend.ts';
import { Database, type SaveState } from './database.ts';
import { FolderStorage } from './storage.ts';

const POLL_MS = 60_000;

// The page's own address, without the file name: that is the folder the data is kept in.
const folderUrl = window.location.origin + window.location.pathname.replace(/\/[^/]*$/, '');
const storage = new FolderStorage(folderUrl);
const database = new Database(storage);

// The login is kept for this browser tab only; where even that is blocked, until the page reloads.
function sessionStore() {
  try {
    window.sessionStorage.getItem('probe');
    return window.sessionStorage;
  } catch {
    const memory = new Map<string, string>();
    return {
      getItem: (key: string) => memory.get(key) ?? null,
      setItem: (key: string, value: string) => void memory.set(key, value),
      removeItem: (key: string) => void memory.delete(key),
    };
  }
}

export const backend = new Backend(database, sessionStore());

// Event changes are saved in the background: closing the page before they reach the folder
// would lose them, so the browser asks first.
window.addEventListener('beforeunload', (event) => {
  if (database.pendingCount > 0) {
    event.preventDefault();
    event.returnValue = '';
  }
});

/** Called when reading the folder starts failing (false) and when it succeeds again (true). */
export function onReadState(listener: (ok: boolean) => void) {
  database.onReadState(listener);
}

/** Called whenever a background save starts or ends, and with the reason when one fails. */
export function onSaveState(listener: (state: SaveState) => void) {
  database.onSaveState(listener);
}

/** Calls `listener` when someone else's save is noticed. The folder is looked at once a minute and whenever the page comes back into view. */
export function onDataChanged(listener: () => void) {
  database.onChange(listener);
  window.setInterval(() => document.visibilityState === 'visible' && database.refresh(), POLL_MS);
  document.addEventListener('visibilitychange', () => document.visibilityState === 'visible' && database.refresh());
}

/** What the site knows about its connection to the folder, for troubleshooting. */
export function diagnostics() {
  return [
    `כתובת התיקייה: ${decodeURIComponent(folderUrl)}`,
    `אופן הגישה: ${storage.describe()}`,
    `דפדפן: ${navigator.userAgent}`,
    '',
    ...storage.log,
  ].join('\n');
}
