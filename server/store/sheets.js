// Reading and writing worksheets in the workbook's layout. Shared by the store, its writer
// thread, and the import/export routes.
import fs from 'node:fs/promises';
import ExcelJS from 'exceljs';

const pad = (n) => String(n).padStart(2, '0');
export const toIsoDate = (y, m, d) => `${y}-${pad(m)}-${pad(d)}`;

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

/** What a header or sheet name was before "יחידה" was renamed to "מסגרת". */
export const formerName = (name) =>
  name.replace('מסגרות', 'יחידות').replace('מסגרת אב', 'יחידת אב').replace('מסגרת', 'יחידה');

/**
 * The rows of a worksheet as records, each with the row number it came from.
 * Columns are located by header text, so reordering them in Excel is harmless.
 * `keepRow` decides which rows count; by default, those with a value in the first column.
 */
export function readRows(ws, sheet, keepRow = (record) => record[sheet.columns[0].key] !== '') {
  const position = new Map();
  ws.getRow(1).eachCell((cell, index) => position.set(String(plain(cell.value)).trim(), index));
  // Files written when a "מסגרת" was still called "יחידה" are read by their old headers.
  for (const column of sheet.columns) {
    const old = formerName(column.header);
    if (!position.has(column.header) && position.has(old)) position.set(column.header, position.get(old));
  }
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
      // Values that were renamed since the file was written.
      if (column.renamed?.[record[column.key]]) record[column.key] = column.renamed[record[column.key]];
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


/** Writes the given tables as a workbook, replacing `file` in one step (temp file + rename). */
export async function writeWorkbook(file, sheets, tables) {
  const workbook = new ExcelJS.Workbook();
  for (const [table, sheet] of Object.entries(sheets)) addSheet(workbook, sheet, tables[table]);
  const temp = `${file}.tmp`;
  await workbook.xlsx.writeFile(temp);
  await fs.rename(temp, file);
}
