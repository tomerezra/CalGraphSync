import fs from 'node:fs/promises';
import path from 'node:path';
import ExcelJS from 'exceljs';
import { SHEETS, SEED } from './schema.js';

const pad = (n) => String(n).padStart(2, '0');
const toIsoDate = (y, m, d) => `${y}-${pad(m)}-${pad(d)}`;

// Cells may hold rich text, hyperlinks or formulas when the file was edited by hand.
function plain(value) {
  if (value == null) return '';
  if (value instanceof Date) return value;
  if (typeof value === 'object') {
    if (Array.isArray(value.richText)) return value.richText.map((part) => part.text).join('');
    if ('result' in value) return plain(value.result);
    if ('text' in value) return plain(value.text);
    return '';
  }
  return value;
}

function readCell(raw, type) {
  const value = plain(raw);
  switch (type) {
    case 'date': {
      // Excel dates carry no timezone; ExcelJS exposes them as UTC midnight.
      if (value instanceof Date) {
        return toIsoDate(value.getUTCFullYear(), value.getUTCMonth() + 1, value.getUTCDate());
      }
      const text = String(value).trim();
      const dmy = text.match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/);
      if (dmy) return toIsoDate(dmy[3], Number(dmy[2]), Number(dmy[1]));
      return text;
    }
    case 'number':
      return value === '' ? null : Number(value);
    case 'bool':
      return value === true || ['כן', 'true', '1'].includes(String(value).trim().toLowerCase());
    default:
      return value instanceof Date ? value.toISOString() : String(value).trim();
  }
}

function writeCell(value, type) {
  if (value == null || value === '') return null;
  switch (type) {
    case 'date': {
      const [y, m, d] = String(value).split('-').map(Number);
      return new Date(Date.UTC(y, m - 1, d));
    }
    case 'bool':
      return value ? 'כן' : 'לא';
    default:
      return value;
  }
}

const DAILY_BACKUP = /^calendar-\d{4}-\d{2}-\d{2}\.xlsx$/;
const BACKUP_NAME = /^(calendar-\d{4}-\d{2}-\d{2}|pre-restore-[\dT-]+)\.xlsx$/;

/**
 * The rows of a worksheet as records, each with the row number it came from.
 * Columns are located by header text, so reordering them in Excel is harmless.
 * `keepRow` decides which rows count; by default, those with a value in the first column.
 */
export function readRows(ws, sheet, keepRow = (record) => record[sheet.columns[0].key] !== '') {
  const position = new Map();
  ws.getRow(1).eachCell((cell, index) => position.set(String(plain(cell.value)).trim(), index));
  for (const column of sheet.columns) {
    if (!position.has(column.header) && !column.whenBlank && !column.optional) {
      throw new Error(`העמודה "${column.header}" חסרה בגיליון "${sheet.name}"`);
    }
  }

  const rows = [];
  ws.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    const record = {};
    const blank = [];
    for (const column of sheet.columns) {
      const index = position.get(column.header);
      const raw = index === undefined ? null : row.getCell(index).value;
      if (column.whenBlank && plain(raw) === '') blank.push(column);
      else record[column.key] = readCell(raw, column.type);
    }
    for (const column of blank) record[column.key] = column.whenBlank(record);
    if (keepRow(record)) rows.push({ record, rowNumber });
  });
  return rows;
}

/** Adds a worksheet laid out like the workbook's own: right-to-left, bold frozen header. */
export function addSheet(workbook, sheet, records) {
  const ws = workbook.addWorksheet(sheet.name, {
    views: [{ rightToLeft: true, state: 'frozen', ySplit: 1 }],
  });
  ws.columns = sheet.columns.map(({ key, header, width, type }) => ({
    key,
    header,
    width,
    style: type === 'date' ? { numFmt: 'dd/mm/yyyy' } : {},
  }));
  ws.getRow(1).font = { bold: true };
  for (const record of records) {
    ws.addRow(Object.fromEntries(sheet.columns.map((c) => [c.key, writeCell(record[c.key], c.type)])));
  }
  return ws;
}

/**
 * The workbook is the database. It is loaded into memory once, reads are served
 * from memory, and every write goes through a single queue that rewrites the
 * file atomically (temp file + rename).
 */
export class ExcelStore {
  #queue = Promise.resolve();
  #tables = null;

  constructor({ file, backupDir, maxBackups = 30 }) {
    this.file = file;
    this.backupDir = backupDir;
    this.maxBackups = maxBackups;
  }

  async init() {
    await fs.mkdir(path.dirname(this.file), { recursive: true });
    await fs.mkdir(this.backupDir, { recursive: true });
    try {
      await fs.access(this.file);
    } catch {
      await this.#write(structuredClone(SEED));
    }
    this.#tables = await this.#read();
    await this.#backupIfNeeded();
    return this;
  }

  /** Rows of one table. Treat as read-only; change data through mutate(). */
  table(name) {
    return this.#tables[name];
  }

  /** A private copy of all tables, for working out a change before making it. */
  snapshot() {
    return structuredClone(this.#tables);
  }

  /**
   * Run `fn(draft)` against a copy of all tables and persist the result.
   * If `fn` throws, or the file cannot be written, nothing changes.
   */
  mutate(fn) {
    const run = this.#queue.then(async () => {
      const draft = structuredClone(this.#tables);
      const result = await fn(draft);
      await this.#backupIfNeeded();
      await this.#write(draft);
      this.#tables = draft;
      return result;
    });
    this.#queue = run.catch(() => {});
    return run;
  }

  async #read(file = this.file) {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(file);
    const tables = {};
    for (const [table, sheet] of Object.entries(SHEETS)) {
      const ws = workbook.getWorksheet(sheet.name);
      if (!ws) throw new Error(`הגיליון "${sheet.name}" חסר בקובץ ${file}`);
      tables[table] = readRows(ws, sheet).map(({ record }) => record);
    }
    return tables;
  }

  async #write(tables) {
    const workbook = new ExcelJS.Workbook();
    for (const [table, sheet] of Object.entries(SHEETS)) addSheet(workbook, sheet, tables[table]);
    const temp = `${this.file}.tmp`;
    await workbook.xlsx.writeFile(temp);
    await fs.rename(temp, this.file);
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
    const run = this.#queue.then(async () => {
      const saved = await this.#read(path.join(this.backupDir, name));
      const stamp = new Date().toISOString().slice(0, 19).replaceAll(':', '-');
      await fs.copyFile(this.file, path.join(this.backupDir, `pre-restore-${stamp}.xlsx`));
      const draft = structuredClone(this.#tables);
      for (const table of tableNames) draft[table] = saved[table];
      await this.#write(draft);
      this.#tables = draft;
    });
    this.#queue = run.catch(() => {});
    return run;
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
