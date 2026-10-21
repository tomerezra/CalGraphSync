import { randomUUID } from 'node:crypto';
import ExcelJS from 'exceljs';
import express, { Router } from 'express';
import { requireAdmin } from '../auth/middleware.js';
import { HttpError } from '../httpError.js';
import { addSheet, readRows } from '../store/sheets.js';
import { defaultShowInGraph, SHEETS, statusesOf } from '../store/schema.js';
import { audit, EDITABLE, filterEvents, resolveBlockedUnits, shapeForLayer, validate } from './events.js';

const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

// The export is the events sheet plus two readable columns. An import reads the same layout back;
// the name columns are only consulted when a row has no usable unit, layer or category id.
const NAME_COLUMNS = [
  { key: 'unitName', header: 'שם מסגרת', type: 'text', width: 24, optional: true },
  { key: 'layerName', header: 'שם שכבה', type: 'text', width: 18, optional: true },
  { key: 'categoryName', header: 'שם קטגוריה', type: 'text', width: 18, optional: true },
];
const EXPORT_SHEET = { name: SHEETS.events.name, columns: [...SHEETS.events.columns, ...NAME_COLUMNS] };

// What an import insists on: the id column and every column a user can edit. A file without one
// of those is refused, so a partial file can never blank out existing details.
const IMPORT_SHEET = {
  name: SHEETS.events.name,
  columns: EXPORT_SHEET.columns.map((column) => {
    // Read as text, to tell an empty cell (use the default) from an explicit "לא".
    if (column.key === 'showInGraph') return { ...column, type: 'text', whenBlank: undefined, optional: true };
    if (column.key === 'blockedUnits') return { ...column, whenBlank: undefined, optional: true };
    // Files exported before events could be locked have no lock column; read as text, like the above.
    if (column.key === 'locked') return { ...column, type: 'text', whenBlank: undefined, optional: true };
    // Whether an event is internal is set on the site; an import leaves it as it is.
    if (column.key === 'internal') return { ...column, type: 'text', whenBlank: undefined, optional: true };
    // Files exported before layers existed have no layer column.
    if (column.key === 'layerId') return { ...column, whenBlank: undefined, optional: true };
    return column.key === 'id' || EDITABLE.includes(column.key) ? column : { ...column, optional: true };
  }),
};
const COMPARED = [...EDITABLE, 'showInGraph', 'blockedUnits', 'locked'];
const YES = ['כן', 'true'];
const NO = ['לא', 'false'];

/** Export for everyone; import and backups for an administrator. */
export function transferRouter(store, sharePoint = null) {
  const router = Router();

  router.get('/export', async (req, res) => {
    const unitNames = new Map(store.table('units').map((unit) => [unit.id, unit.name]));
    const categoryNames = new Map(store.table('categories').map((c) => [c.id, c.name]));
    const layerNames = new Map(store.table('layers').map((layer) => [layer.id, layer.name]));
    const events = filterEvents(store, req.query, req.user).map((event) => ({
      ...event,
      unitName: unitNames.get(event.unitId) ?? '',
      layerName: layerNames.get(event.layerId) ?? '',
      categoryName: categoryNames.get(event.categoryId) ?? '',
    }));

    const workbook = new ExcelJS.Workbook();
    addSheet(workbook, EXPORT_SHEET, events);
    // For reference when reading the ids, and when adding rows by hand.
    addSheet(workbook, SHEETS.units, store.table('units'));
    addSheet(workbook, SHEETS.categories, store.table('categories'));
    addSheet(workbook, SHEETS.layers, store.table('layers'));

    const date = new Date().toISOString().slice(0, 10);
    res.setHeader('Content-Type', XLSX);
    res.setHeader('Content-Disposition', `attachment; filename="calendar-${date}.xlsx"`);
    res.send(Buffer.from(await workbook.xlsx.writeBuffer()));
  });

  /**
   * Works out what an uploaded sheet would do to the events, and - unless `dryRun` - does it to
   * `tables`. Rows are matched to existing events by id. Nothing is ever deleted by an import.
   */
  function importRows(rows, tables, importer, dryRun, hasBlockedColumn, hasLayerColumn, hasLockedColumn) {
    const user = importer.username;
    const report = { added: 0, updated: 0, unchanged: 0, invalid: [] };
    const byId = new Map(tables.events.map((event, index) => [event.id, index]));
    const seen = new Set();
    const now = new Date().toISOString();

    // An id is what counts; a name is accepted when the id is missing and the name is unambiguous.
    const resolve = (id, name, items) => {
      if (items.some((item) => item.id === id)) return id;
      const named = name ? items.filter((item) => item.name === name) : [];
      return named.length === 1 ? named[0].id : id;
    };

    for (const { record, rowNumber } of rows) {
      try {
        const fields = Object.fromEntries(EDITABLE.map((key) => [key, String(record[key] ?? '').trim()]));
        fields.endDate ||= fields.startDate;
        fields.status ||= statusesOf(tables)[0].name;
        // A file without the layer column leaves existing events in their layers.
        const existing = tables.events[byId.get(record.id)];
        fields.layerId = hasLayerColumn
          ? (fields.layerId || record.layerName ? resolve(fields.layerId, record.layerName, tables.layers) : '')
          : (existing?.layerId ?? '');
        fields.unitId = fields.layerId ? '' : resolve(fields.unitId, record.unitName, tables.units);
        fields.categoryId = resolve(fields.categoryId, record.categoryName, tables.categories);
        const graph = String(record.showInGraph ?? '').toLowerCase();
        fields.showInGraph = YES.includes(graph) || (!NO.includes(graph) && defaultShowInGraph(fields));
        shapeForLayer(fields, tables);
        validate(fields, tables);
        // A file without the lock column leaves existing events locked or not, as they are.
        fields.locked = hasLockedColumn ? YES.includes(String(record.locked ?? '').toLowerCase()) : (existing?.locked ?? false);
        fields.internal = existing?.internal ?? false;

        const id = record.id || `E-${randomUUID().slice(0, 8)}`;
        if (seen.has(id)) throw new HttpError(400, 'המזהה מופיע בקובץ יותר מפעם אחת');
        seen.add(id);

        const index = byId.get(id);
        // A file without the column leaves the blocked units of existing events as they are.
        fields.blockedUnits = resolveBlockedUnits(
          importer,
          tables.units,
          hasBlockedColumn ? record.blockedUnits : undefined,
          tables.events[index]?.blockedUnits ?? '',
        );
        if (fields.layerId) fields.blockedUnits = '';
        if (index === undefined) {
          report.added += 1;
          if (dryRun) continue;
          const event = {
            ...fields, id, createdBy: user, createdAt: now, updatedBy: user, updatedAt: now, version: 1,
          };
          tables.events.push(event);
          audit(tables, user, 'יצירה', null, event);
        } else {
          const before = tables.events[index];
          if (COMPARED.every((key) => before[key] === fields[key])) {
            report.unchanged += 1;
            continue;
          }
          report.updated += 1;
          if (dryRun) continue;
          const event = { ...before, ...fields, updatedBy: user, updatedAt: now, version: before.version + 1 };
          tables.events[index] = event;
          audit(tables, user, 'עדכון', before, event);
        }
      } catch (error) {
        if (!(error instanceof HttpError)) throw error;
        report.invalid.push({ row: rowNumber, title: String(record.title ?? ''), error: error.message });
      }
    }
    return report;
  }

  router.post(
    '/import',
    requireAdmin,
    express.raw({ type: () => true, limit: '25mb' }),
    async (req, res) => {
      const workbook = new ExcelJS.Workbook();
      let rows;
      let hasBlockedColumn = false;
      let hasLayerColumn = false;
      let hasLockedColumn = false;
      try {
        await workbook.xlsx.load(req.body);
        const ws = workbook.getWorksheet(IMPORT_SHEET.name);
        if (!ws) throw new Error(`הגיליון "${IMPORT_SHEET.name}" חסר בקובץ`);
        // Rows without an id are new events; rows with nothing in them are skipped.
        hasBlockedColumn = ws.getRow(1).values.some((header) => ['מסגרות חסומות', 'יחידות חסומות'].includes(String(header ?? '').trim()));
        hasLayerColumn = ws.getRow(1).values.some((header) => String(header ?? '').trim() === 'מזהה שכבה');
        hasLockedColumn = ws.getRow(1).values.some((header) => String(header ?? '').trim() === 'נעול');
        rows = readRows(ws, IMPORT_SHEET, (record) => EDITABLE.some((key) => record[key]));
      } catch (error) {
        const reason = /גיליון|עמודה/.test(error.message) ? error.message : 'הקובץ אינו קובץ אקסל תקין';
        throw new HttpError(400, reason);
      }

      const user = req.user;
      const preview = importRows(rows, store.snapshot(), user, true, hasBlockedColumn, hasLayerColumn, hasLockedColumn);
      const changes = preview.added + preview.updated;
      // A dry run reports only. So does a file that changes nothing: the workbook is not rewritten.
      if (req.query.dryRun === '1' || changes === 0) {
        return res.json({ ...preview, applied: false });
      }
      const report = await store.mutate((tables) => importRows(rows, tables, user, false, hasBlockedColumn, hasLayerColumn, hasLockedColumn));
      res.json({ ...report, applied: true });
    },
  );

  // Whether the copy in the SharePoint folder is up to date ({ folder: null } when not configured).
  router.get('/sharepoint', requireAdmin, (req, res) => {
    res.json(sharePoint ? sharePoint.status() : { folder: null });
  });

  router.get('/backups', requireAdmin, async (req, res) => {
    res.json(await store.listBackups());
  });

  // Brings back events, units, categories and layers. Users and the change log stay as they are,
  // so restoring cannot lock the administrator out.
  router.post('/backups/:name/restore', requireAdmin, async (req, res) => {
    const backups = await store.listBackups();
    if (!backups.some((backup) => backup.name === req.params.name)) {
      throw new HttpError(404, 'הגיבוי לא נמצא');
    }
    await store.restore(req.params.name, ['events', 'units', 'categories', 'layers']);
    res.status(204).end();
  });

  return router;
}
