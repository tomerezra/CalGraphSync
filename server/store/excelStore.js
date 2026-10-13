import { readFileSync, unlinkSync } from 'node:fs';
import fs from 'node:fs/promises';
import path from 'node:path';
import { Worker } from 'node:worker_threads';
import ExcelJS from 'exceljs';
import { SHEETS, SEED } from './schema.js';
import { formerName, readRows, toIsoDate } from './sheets.js';

const DAILY_BACKUP = /^calendar-\d{4}-\d{2}-\d{2}\.xlsx$/;
const BACKUP_NAME = /^(calendar-\d{4}-\d{2}-\d{2}|pre-restore-[\dT-]+)\.xlsx$/;

const GATHER_MS = 25;

// Lock files of the workbooks this process has open, removed when it exits.
const heldLocks = new Set();
process.once('exit', () => {
  for (const lockFile of heldLocks) {
    try {
      if (readFileSync(lockFile, 'utf8') === String(process.pid)) unlinkSync(lockFile);
    } catch {
      // Already gone.
    }
  }
});
const LARGE = Object.keys(SHEETS).filter((table) => SHEETS[table].large);

/**
 * A working copy of the tables that can be changed freely without touching the original.
 * Small tables are copied in full. For the large ones only the list is copied; their rows are
 * shared and frozen, so a row is changed by replacing it (a change in place throws).
 */
function workingCopy(tables) {
  const copy = {};
  for (const table of Object.keys(SHEETS)) {
    copy[table] = SHEETS[table].large ? tables[table].slice() : structuredClone(tables[table]);
  }
  return copy;
}

function freezeLargeRows(tables) {
  for (const table of LARGE) {
    for (const row of tables[table]) if (!Object.isFrozen(row)) Object.freeze(row);
  }
  return tables;
}

/**
 * The workbook is the database. It is loaded into memory once, reads are served
 * from memory, and every write goes through a single queue that rewrites the
 * file atomically (temp file + rename).
 */
export class ExcelStore {
  #jobs = [];
  #pumping = false;
  #writer = null;
  #writeCount = 0;
  #tables = null;

  /** `onSaved` is called after every successful write of the workbook. */
  constructor({ file, backupDir, maxBackups = 30, onSaved = () => {} }) {
    this.file = file;
    this.backupDir = backupDir;
    this.maxBackups = maxBackups;
    this.onSaved = onSaved;
  }

  async init() {
    await fs.mkdir(path.dirname(this.file), { recursive: true });
    await fs.mkdir(this.backupDir, { recursive: true });
    await this.#lock();
    try {
      await fs.access(this.file);
    } catch {
      await this.#write(structuredClone(SEED));
    }
    this.#tables = freezeLargeRows(await this.#read());
    await this.#backupIfNeeded();
    return this;
  }

  // Two processes writing the same workbook would silently overwrite each other's changes, so a
  // lock file names the process that owns it. A lock left behind by a crashed process is taken over.
  async #lock() {
    const lockFile = `${this.file}.lock`;
    const owner = Number(await fs.readFile(lockFile, 'utf8').catch(() => ''));
    if (owner && owner !== process.pid) {
      let alive = true;
      try {
        process.kill(owner, 0);
      } catch (error) {
        alive = error.code === 'EPERM';
      }
      if (alive) {
        throw new Error(
          `קובץ הנתונים ${this.file} כבר בשימוש על ידי תהליך אחר (${owner}). יש לעצור את השרת לפני הפעלה נוספת.`,
        );
      }
    }
    await fs.writeFile(lockFile, String(process.pid));
    heldLocks.add(lockFile);
  }

  /** Resolves once every change accepted so far is on disk. */
  async flush() {
    while (this.#pumping || this.#jobs.length > 0) {
      await new Promise((resolve) => setTimeout(resolve, 20));
    }
  }

  /** Rows of one table. Treat as read-only; change data through mutate(). */
  table(name) {
    return this.#tables[name];
  }

  /** A private copy of all tables, for working out a change before making it. */
  snapshot() {
    return workingCopy(this.#tables);
  }

  /**
   * Run `fn(draft)` against a working copy of all tables and persist the result.
   * Rows of the large tables (events, change log) are read-only: replace a row, do not edit it.
   * If `fn` throws, or the file cannot be written, nothing changes.
   *
   * Changes that arrive while the file is being written are saved together in the next write
   * (one write for the whole group), so many people saving at once wait for one or two writes
   * rather than for one write each. The promise resolves only once the change is on disk.
   */
  mutate(fn) {
    return new Promise((resolve, reject) => {
      this.#jobs.push({ fn, resolve, reject });
      this.#pump();
    });
  }

  async #pump() {
    if (this.#pumping) return;
    this.#pumping = true;
    try {
      while (this.#jobs.length > 0) {
        // A brief pause, so that saves arriving in the same instant share one write.
        await new Promise((resolve) => setTimeout(resolve, GATHER_MS));
        const group = this.#jobs.splice(0);
        // Each change works on its own copy, built on the changes before it in the group;
        // one that fails is dropped without affecting the others.
        let tables = this.#tables;
        const applied = [];
        for (const job of group) {
          try {
            const draft = workingCopy(tables);
            const result = await job.fn(draft);
            tables = freezeLargeRows(draft);
            applied.push({ job, result });
          } catch (error) {
            job.reject(error);
          }
        }
        if (applied.length === 0) continue;
        try {
          await this.#backupIfNeeded();
          await this.#write(tables);
          this.#tables = tables;
          this.onSaved();
          for (const { job, result } of applied) job.resolve(result);
        } catch (error) {
          for (const { job } of applied) job.reject(error);
        }
      }
    } finally {
      this.#pumping = false;
    }
  }

  async #read(file = this.file) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(file);
    const tables = {};
    for (const [table, sheet] of Object.entries(SHEETS)) {
      const ws = workbook.getWorksheet(sheet.name) ?? workbook.getWorksheet(formerName(sheet.name));
      if (!ws && !sheet.optional) throw new Error(`הגיליון "${sheet.name}" חסר בקובץ ${file}`);
      tables[table] = ws ? readRows(ws, sheet).map(({ record }) => record) : [];
    }
    return tables;
  }

  // Building the file takes seconds for a large workbook. It is done on a separate thread, so the
  // site keeps answering (reads included) while a save is being written.
  #write(tables, file = this.file) {
    if (!this.#writer) {
      this.#writer = new Worker(new URL('./writeWorker.js', import.meta.url));
      // Does not keep the process alive on its own.
      this.#writer.unref();
    }
    return new Promise((resolve, reject) => {
      const id = ++this.#writeCount;
      const done = (message) => {
        if (message.id !== id) return;
        this.#writer.off('message', done);
        this.#writer.off('error', failed);
        if (message.error) reject(new Error(message.error));
        else resolve();
      };
      const failed = (error) => {
        this.#writer.off('message', done);
        this.#writer = null;
        reject(error);
      };
      this.#writer.on('message', done);
      this.#writer.once('error', failed);
      this.#writer.postMessage({ id, file, tables });
    });
  }

  /** The saved copies of the workbook, newest first. */
  async listBackups() {
    const names = (await fs.readdir(this.backupDir)).filter((name) => BACKUP_NAME.test(name));
    const backups = await Promise.all(
      names.map(async (name) => {
        const { size, mtime } = await fs.stat(path.join(this.backupDir, name));
        return { name, size, savedAt: mtime.toISOString(), beforeRestore: name.startsWith('pre-restore-') };
      }),
    );
    return backups.sort((a, b) => b.savedAt.localeCompare(a.savedAt));
  }

  /**
   * Bring back the given tables from a backup; the other tables stay as they are.
   * The current workbook is first saved as a backup of its own, so a restore can be undone.
   */
  restore(name, tableNames) {
    if (!BACKUP_NAME.test(name)) throw new Error('שם הגיבוי אינו תקין');
    return this.mutate(async (draft) => {
      const saved = await this.#read(path.join(this.backupDir, name));
      const stamp = new Date().toISOString().slice(0, 19).replaceAll(':', '-');
      await this.#write(draft, path.join(this.backupDir, `pre-restore-${stamp}.xlsx`));
      for (const table of tableNames) draft[table] = saved[table];
    });
  }

  // One snapshot per day, taken before the first change of that day.
  async #backupIfNeeded() {
    const now = new Date();
    const stamp = toIsoDate(now.getFullYear(), now.getMonth() + 1, now.getDate());
    const target = path.join(this.backupDir, `calendar-${stamp}.xlsx`);
    try {
      await fs.copyFile(this.file, target, fs.constants.COPYFILE_EXCL);
    } catch (error) {
      if (error.code !== 'EEXIST') throw error;
      return;
    }
    const backups = (await fs.readdir(this.backupDir))
      .filter((name) => DAILY_BACKUP.test(name))
      .sort();
    for (const name of backups.slice(0, Math.max(0, backups.length - this.maxBackups))) {
      await fs.unlink(path.join(this.backupDir, name));
    }
  }
}
