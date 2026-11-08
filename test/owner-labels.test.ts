// SharePoint version only. An event (or a change log entry, a request, a recycle-bin record) whose
// מסגרת or layer was deleted is shown as "מסגרת שנמחקה" / "שכבה שנמחקה" on every screen - never by
// its raw id: search results, recent changes and the recycle bin, requests, the admin bulk delete,
// the Outlook file, the Excel name columns, the blocked מסגרות lists, the print header, the users
// list, the yearly chart. And the change log names a changed מסגרת or layer "מסגרת" / "שכבה" (not
// "מזהה מסגרת" / "מזהה שכבה", which stay the Excel headers); entries saved before are shown so too.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { SETTINGS_FILE } from '../client/src/files/database.ts';
import { readImport } from '../client/src/files/excel.ts';
import { blockerPlace, CHANGE_LABELS, FIELD_LABELS } from '../client/src/files/rules.ts';
import { changedLabels, historyLine } from '../client/src/eventHistory.ts';
import { metaLine } from '../client/src/ics.ts';
import { DELETED_LAYER, DELETED_UNIT, ownerLabel, unitName, withoutMissing } from '../client/src/orphans.ts';
import { describeFilters } from '../client/src/printHeader.ts';
import { searchRows } from '../client/src/searchRows.ts';
import { type CalendarEvent, type Change, type EventFields, LAYER_EVENTS, type Layer, type Unit } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD } from './sites.ts';

const unit = (id: string, parentId = '') => ({ id, parentId, name: `שם ${id}`, color: '#123456' }) as Unit;
const UNITS = new Map([unit('ROOT'), unit('OPS', 'ROOT')].map((one) => [one.id, one]));
const LAYERS = new Map([{ id: 'L-V', name: 'ביקורים', kind: LAYER_EVENTS, color: '#654321' } as Layer].map((one) => [one.id, one]));
const ev = (fields: Partial<CalendarEvent>) =>
  ({ id: 'E', title: 'כנס', unitId: 'OPS', layerId: '', categoryId: '', status: '', description: '', startDate: '2027-03-03', endDate: '2027-03-03', ...fields }) as CalendarEvent;

describe('the owner of an event whose מסגרת or layer is gone (SharePoint version)', () => {
  test('ownerLabel: a path, a name, a layer - or "מסגרת שנמחקה" / "שכבה שנמחקה", never the id', () => {
    assert.equal(ownerLabel({ unitId: 'OPS' }, UNITS, LAYERS), 'שם ROOT › שם OPS');
    assert.equal(ownerLabel({ unitId: 'OPS' }, UNITS, LAYERS, true), 'שם OPS');
    assert.equal(ownerLabel({ unitId: 'U-GONE' }, UNITS, LAYERS), DELETED_UNIT);
    assert.equal(ownerLabel({ unitId: 'U-GONE' }, UNITS, LAYERS, true), DELETED_UNIT);
    assert.equal(ownerLabel({ unitId: '', layerId: 'L-V' }, UNITS, LAYERS), 'ביקורים');
    assert.equal(ownerLabel({ unitId: '', layerId: 'L-GONE' }, UNITS, LAYERS), DELETED_LAYER);
    assert.equal(ownerLabel({ unitId: '', layerId: '' }, UNITS, LAYERS), '');
    assert.equal(unitName(UNITS, 'OPS'), 'שם OPS');
    assert.equal(unitName(UNITS, 'U-GONE'), DELETED_UNIT);
  });

  test('search results', () => {
    const { rows } = searchRows(
      [ev({ id: 'A', unitId: 'U-GONE' }), ev({ id: 'B', unitId: '', layerId: 'L-GONE', startDate: '2027-03-04', endDate: '2027-03-04' }),
        ev({ id: 'C', startDate: '2027-03-05', endDate: '2027-03-05' })],
      '2027-01-01', { units: UNITS, layers: LAYERS },
    );
    assert.deepEqual(rows.map((row) => row.owner), [DELETED_UNIT, DELETED_LAYER, 'שם OPS']);
  });

  test('the Outlook file: the line names it alone, without "מסגרת:" / "שכבה:"', () => {
    const lookups = { units: UNITS, layers: LAYERS, categories: new Map(), statuses: [] };
    assert.equal(metaLine(ev({ unitId: 'U-GONE', status: 'מאושר' }), lookups), 'מסגרת שנמחקה | סטטוס: מאושר');
    assert.equal(metaLine(ev({ unitId: '', layerId: 'L-GONE' }), lookups), 'שכבה שנמחקה');
    assert.equal(metaLine(ev({}), lookups), 'מסגרת: שם OPS');
    assert.equal(metaLine(ev({ unitId: '', layerId: 'L-V' }), lookups), 'שכבה: ביקורים');
  });

  test('the print header names a chosen מסגרת or layer deleted since', () => {
    const filters = { units: ['OPS', 'U-GONE'], hideUnits: [], unitsExact: false, layers: ['L-GONE'], hideLayers: [], categories: [], hideCategories: [], statuses: [], hideStatuses: [], search: '' } as any;
    const phrases = describeFilters(filters, { units: UNITS, layers: LAYERS, categories: new Map() });
    assert.ok(phrases.includes('מסגרות: שם OPS, מסגרת שנמחקה'), phrases.join(' / '));
    assert.ok(phrases.includes('שכבות: שכבה שנמחקה'), phrases.join(' / '));
  });

  test('Excel: the name columns say so, the id columns keep the id; an import does not take the words for a name', async () => {
    const { default: ExcelJS } = await import('exceljs');
    const site = await folderSite();
    try {
      const { admin } = site;
      const gone = await admin('POST', '/api/units', { name: 'תימחק', parentId: 'U-ROOT' });
      const layer = await admin('POST', '/api/layers', { name: 'תימחק גם', color: '', kind: LAYER_EVENTS });
      // Named like the words: an import must not put the rows there.
      await admin('POST', '/api/units', { name: DELETED_UNIT, parentId: 'U-ROOT' });
      await admin('POST', '/api/layers', { name: DELETED_LAYER, color: '', kind: LAYER_EVENTS });
      const day = { startDate: '2027-03-03', endDate: '2027-03-03', categoryId: 'C-EVENT' };
      await admin('POST', '/api/events', { ...day, title: 'במסגרת', unitId: gone.id });
      await admin('POST', '/api/events', { ...day, title: 'בשכבה', unitId: '', layerId: layer.id });
      // Both are gone from the settings file; their events stay.
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.units = settings.units.filter((one: any) => one.id !== gone.id);
      settings.layers = settings.layers.filter((one: any) => one.id !== layer.id);
      await fs.writeFile(file, JSON.stringify(settings));

      const page = site.admin.reopen();
      const exported = await page.backend!.exportFile(new URLSearchParams('internal=1'));
      const rows = await readImport(exported);
      const row = (title: string) => rows.find((one) => one.record.title === title)!.record;
      assert.equal(row('במסגרת').unitId, gone.id);
      assert.equal(row('במסגרת').unitName, DELETED_UNIT);
      assert.equal(row('בשכבה').layerId, layer.id);
      assert.equal(row('בשכבה').layerName, DELETED_LAYER);
      assert.equal(row('בשכבה').unitName, '');

      // The same rows as new events (no id): refused, not put into the מסגרת or layer named so.
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(exported);
      const sheet = workbook.getWorksheet('מופעים')!;
      const headers = sheet.getRow(1).values as string[];
      sheet.eachRow((one, number) => {
        if (number > 1) one.getCell(headers.indexOf('מזהה')).value = '';
      });
      const report = await page.backend!.importFile((await workbook.xlsx.writeBuffer()) as ArrayBuffer, true);
      assert.equal(report.added, 0);
      assert.equal(report.invalid.length, 2);
    } finally {
      await site.close();
    }
  });
});

describe('the change log names a changed מסגרת or layer plainly (SharePoint version)', () => {
  test('the labels: "מסגרת" and "שכבה" in the log; the Excel headers stay', () => {
    assert.equal(CHANGE_LABELS.unitId, 'מסגרת');
    assert.equal(CHANGE_LABELS.layerId, 'שכבה');
    assert.equal(FIELD_LABELS.unitId, 'מזהה מסגרת');
    assert.equal(FIELD_LABELS.layerId, 'מזהה שכבה');
    assert.equal(CHANGE_LABELS.location, FIELD_LABELS.location);
  });

  test('entries saved before are shown with the new words', () => {
    assert.deepEqual(changedLabels(['מזהה מסגרת', 'מיקום', 'מזהה שכבה']), ['מסגרת', 'מיקום', 'שכבה']);
    assert.deepEqual(changedLabels(undefined), []);
    const entry = { time: '2026-11-08T10:00:00Z', user: 'dana', userName: 'דנה', action: 'עדכון', changed: ['מזהה מסגרת'] } as Change;
    assert.equal(historyLine(entry, Date.parse('2026-11-08T12:00:00Z')), '08/11 12:00 – דנה – עדכון – שונו: מסגרת');
  });

  test('moving an event to another מסגרת: the log says "מסגרת"; Excel export and import still go by "מזהה מסגרת"', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT' });
      const day = { startDate: '2027-03-03', endDate: '2027-03-03', categoryId: 'C-EVENT' };
      const event = await admin('POST', '/api/events', { ...day, title: 'עובר', unitId: 'U-ROOT' });
      await admin('PUT', `/api/events/${event.id}`, { unitId: team.id, location: 'אולם', version: event.version });
      const changes = await admin('GET', '/api/changes?internal=1');
      const moved = changes.find((change: any) => change.eventId === event.id && change.action === 'עדכון');
      assert.deepEqual([...moved.changed].sort(), ['מיקום', 'מסגרת'].sort());

      // The Excel file keeps its headers, and an import reads the מסגרת by them.
      const { default: ExcelJS } = await import('exceljs');
      const exported = await admin.backend!.exportFile(new URLSearchParams('internal=1'));
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(exported);
      const sheet = workbook.getWorksheet('מופעים')!;
      const headers = sheet.getRow(1).values as string[];
      assert.ok(headers.includes('מזהה מסגרת') && headers.includes('מזהה שכבה'));
      const row = sheet.addRow([]);
      row.getCell(headers.indexOf('כותרת')).value = 'מאקסל';
      row.getCell(headers.indexOf('תאריך התחלה')).value = '04/03/2027';
      row.getCell(headers.indexOf('מזהה מסגרת')).value = team.id;
      row.getCell(headers.indexOf('קטגוריה')).value = 'C-EVENT';
      const report = await admin.backend!.importFile((await workbook.xlsx.writeBuffer()) as ArrayBuffer, false);
      assert.equal(report.added, 1);
      const imported = (await admin('GET', '/api/events?internal=1')).find((one: any) => one.title === 'מאקסל');
      assert.equal(imported.unitId, team.id);
    } finally {
      await site.close();
    }
  });
});

describe('a deleted מסגרת in an event\'s block (SharePoint version)', () => {
  test('the form opens without it, so it is never shown as set from above', () => {
    const fields = { ...ev({ blockedUnits: 'OPS,U-GONE' }), categoryId: 'C-1', status: 'מתוכנן' } as unknown as EventFields;
    const opened = withoutMissing(fields, UNITS, LAYERS, [{ id: 'C-1' }], [{ name: 'מתוכנן' }]);
    assert.equal(opened.blockedUnits, 'OPS');
    assert.equal(withoutMissing({ ...fields, blockedUnits: 'U-GONE' }, UNITS, LAYERS, [{ id: 'C-1' }], [{ name: 'מתוכנן' }]).blockedUnits, '');
  });

  test('saving leaves it out - for an administrator, a layer editor and an editor - without a refusal', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      // הארגון > אגף > מדור; תימחק beside אגף (beyond the editor of אגף).
      const branch = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const section = await admin('POST', '/api/units', { name: 'מדור', parentId: branch.id });
      const gone = await admin('POST', '/api/units', { name: 'תימחק', parentId: 'U-ROOT' });
      await admin('POST', '/api/users', { username: 'dana', fullName: 'דנה', password: PASSWORD, role: EDITOR, unitId: branch.id });
      const liaison = await admin('POST', '/api/users', { username: 'kesher', fullName: 'קשר', password: PASSWORD, role: EDITOR, unitId: section.id });
      const layer = await admin('POST', '/api/layers', { name: 'ביקורים', color: '', kind: LAYER_EVENTS, editors: liaison.id });
      const day = { startDate: '2027-03-03', endDate: '2027-03-03', categoryId: 'C-EVENT' };
      const inLayer = await admin('POST', '/api/events', { ...day, title: 'בשכבה', unitId: '', layerId: layer.id, blockedUnits: `${gone.id},${section.id}` });
      const inUnit = await admin('POST', '/api/events', { ...day, title: 'באגף', unitId: branch.id, blockedUnits: `${gone.id},${section.id}` });
      const forAdmin = await admin('POST', '/api/events', { ...day, title: 'למנהל', unitId: '', layerId: layer.id, blockedUnits: `${gone.id},${section.id}` });
      const forLiaison = await admin('POST', '/api/events', { ...day, title: 'לקשר', unitId: '', layerId: layer.id, blockedUnits: `${gone.id},${section.id}` });
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.units = settings.units.filter((one: any) => one.id !== gone.id);
      await fs.writeFile(file, JSON.stringify(settings));

      // The administrator removes the rest of the block, or keeps the deleted one in what is sent: no refusal.
      const page = site.admin.reopen();
      const removed = await page('PUT', `/api/events/${inLayer.id}`, { ...inLayer, blockedUnits: '' });
      assert.equal(removed.blockedUnits, '');
      const kept = await page('PUT', `/api/events/${forAdmin.id}`, { ...forAdmin, title: 'למנהל 2' });
      assert.equal(kept.blockedUnits, section.id);
      // A מסגרת that never existed is still refused.
      await assert.rejects(page('PUT', `/api/events/${forAdmin.id}`, { ...kept, blockedUnits: 'U-NEVER' }), (error: any) => error.status === 400);

      // The editor of אגף sends the block as the form shows it (without the deleted one): not "out of your scope".
      const dana = site.visitor();
      await dana.login('dana');
      const edited = await dana('PUT', `/api/events/${inUnit.id}`, { ...inUnit, title: 'באגף 2', blockedUnits: section.id });
      assert.equal(edited.blockedUnits, section.id);

      // A layer editor (not an administrator) does the same in a layer event: not "only an administrator".
      const kesher = site.visitor();
      await kesher.login('kesher');
      const before = await kesher('GET', `/api/events/${forLiaison.id}`);
      assert.equal(before.blockedUnits, `${gone.id},${section.id}`);
      const byLiaison = await kesher('PUT', `/api/events/${forLiaison.id}`, { ...before, title: 'לקשר 2', blockedUnits: section.id });
      assert.equal(byLiaison.title, 'לקשר 2');
      // The deleted מסגרת leaves the block when the form is saved - by a non-administrator too.
      assert.equal(byLiaison.blockedUnits, section.id);
      assert.equal((await page.reopen()('GET', `/api/events/${forLiaison.id}`)).blockedUnits, section.id);
      // Still refused when the layer editor really changes the block.
      await assert.rejects(kesher('PUT', `/api/events/${forLiaison.id}`, { ...byLiaison, blockedUnits: '' }), (error: any) => error.status === 403);
    } finally {
      await site.close();
    }
  });
});

describe('a blocking event whose מסגרת or layer is gone is named so (SharePoint version)', () => {
  test('blockerPlace', () => {
    const data = { units: [...UNITS.values()], layers: [...LAYERS.values()] };
    assert.equal(blockerPlace(data, { unitId: 'OPS', layerId: '' }), 'שם OPS');
    assert.equal(blockerPlace(data, { unitId: '', layerId: 'L-V' }), 'שכבה ביקורים');
    assert.equal(blockerPlace(data, { unitId: 'U-GONE', layerId: '' }), DELETED_UNIT);
    assert.equal(blockerPlace(data, { unitId: '', layerId: 'L-GONE' }), DELETED_LAYER);
  });

  test('the refusal and the request name it, instead of "()" / "(שכבה )"', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: 'U-ROOT' });
      const gone = await admin('POST', '/api/units', { name: 'תימחק', parentId: 'U-ROOT' });
      const layer = await admin('POST', '/api/layers', { name: 'תימחק גם', color: '', kind: LAYER_EVENTS });
      await admin('POST', '/api/users', { username: 'dana', fullName: 'דנה', password: PASSWORD, role: EDITOR, unitId: team.id });
      await admin('POST', '/api/events', { startDate: '2027-04-01', endDate: '2027-04-01', categoryId: 'C-EVENT', title: 'חוסם', unitId: gone.id, blockedUnits: team.id });
      await admin('POST', '/api/events', { startDate: '2027-04-02', endDate: '2027-04-02', unitId: '', layerId: layer.id, categoryId: 'C-EVENT', title: 'חוסם בשכבה', blockedUnits: team.id });
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.units = settings.units.filter((one: any) => one.id !== gone.id);
      settings.layers = settings.layers.filter((one: any) => one.id !== layer.id);
      await fs.writeFile(file, JSON.stringify(settings));

      const dana = site.visitor();
      await dana.login('dana');
      const add = (date: string) => dana('POST', '/api/events', { startDate: date, endDate: date, categoryId: 'C-EVENT', title: 'חדש', unitId: team.id });
      await assert.rejects(add('2027-04-01'), (error: any) => error.status === 403 && error.message === 'התאריכים חסומים להוספת מופעים בגלל "חוסם" (מסגרת שנמחקה).');
      await assert.rejects(add('2027-04-02'), (error: any) => error.status === 403 && error.message === 'התאריכים חסומים להוספת מופעים בגלל "חוסם בשכבה" (שכבה שנמחקה).');
    } finally {
      await site.close();
    }
  });
});
