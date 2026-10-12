import fs from 'node:fs/promises';
import path from 'node:path';

const DELAY_MS = 2000;
const RETRY_MS = 60_000;
const DATA_FILE = /\.xlsx$/;

/**
 * Keeps the organisation's SharePoint folder up to date with the site's data.
 *
 * The folder is reached as an ordinary path on the server (a synced SharePoint library, or a
 * mapped drive). The site works on its own local copy and, after every save, copies the workbook
 * and the backups to the folder. If the folder cannot be reached the site carries on and tries
 * again, so a SharePoint or network hiccup never fails a user's save.
 */
export function createSharePointFolder({ folder, file, backupDir }) {
  const state = { folder, lastSavedAt: null, error: null };
  const target = path.join(folder, path.basename(file));
  const targetBackups = path.join(folder, path.basename(backupDir));
  let timer = null;
  let running = false;
  let again = false;

  // Copied under a temporary name first, so the folder never holds a half-written workbook.
  async function copy(from, to) {
    const temp = `${to}.tmp`;
    await fs.copyFile(from, temp);
    await fs.rename(temp, to);
  }

  async function sync() {
    await fs.mkdir(targetBackups, { recursive: true });
    await copy(file, target);

    const local = (await fs.readdir(backupDir)).filter((name) => DATA_FILE.test(name));
    const remote = (await fs.readdir(targetBackups)).filter((name) => DATA_FILE.test(name));
    for (const name of local) {
      if (!remote.includes(name)) await copy(path.join(backupDir, name), path.join(targetBackups, name));
    }
    // Backups that were rotated out locally are removed from the folder as well.
    for (const name of remote) {
      if (!local.includes(name)) await fs.unlink(path.join(targetBackups, name));
    }
  }

  async function run() {
    if (running) {
      again = true;
      return;
    }
    running = true;
    try {
      await sync();
      state.lastSavedAt = new Date().toISOString();
      state.error = null;
    } catch (error) {
      state.error = error.message;
      console.error(`השמירה לתיקיית SharePoint נכשלה (${folder}): ${error.message}`);
      schedule(RETRY_MS);
    } finally {
      running = false;
      if (again) {
        again = false;
        schedule();
      }
    }
  }

  function schedule(delay = DELAY_MS) {
    clearTimeout(timer);
    timer = setTimeout(run, delay);
    // A pending copy does not keep the process alive; flush() is called on shutdown.
    timer.unref();
  }

  return {
    /** Call after the data changed. Changes in quick succession are copied once. */
    schedule,
    status: () => ({ ...state }),
    /** Copies now, and waits for it. Used on shutdown. */
    async flush() {
      clearTimeout(timer);
      while (running) await new Promise((resolve) => setTimeout(resolve, 20));
      await run();
    },
  };
}

/**
 * On a server with no data yet (a new or replaced machine), start from what the SharePoint
 * folder holds. Returns true when data was brought in.
 */
export async function restoreFromSharePointFolder({ folder, file, backupDir }) {
  const exists = (target) => fs.access(target).then(() => true, () => false);
  const source = path.join(folder, path.basename(file));
  if ((await exists(file)) || !(await exists(source))) return false;

  await fs.mkdir(backupDir, { recursive: true });
  await fs.copyFile(source, file);
  const sourceBackups = path.join(folder, path.basename(backupDir));
  if (await exists(sourceBackups)) {
    for (const name of (await fs.readdir(sourceBackups)).filter((n) => DATA_FILE.test(n))) {
      await fs.copyFile(path.join(sourceBackups, name), path.join(backupDir, name));
    }
  }
  return true;
}
