// SharePoint version only: an event's links - up to 5, each an http/https address with an optional
// name. Checked on saving (file://, \\server, javascript: and anything else refused), compared in
// the change log (an event saved before links existed has none), carried by requests, written to
// Excel (one per line; the column is optional on import) and to the Outlook description.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import {
  BAD_LINK, LINK_NAME_TOO_LONG, LINK_URL_TOO_LONG, LINK_WITHOUT_URL, linkProblem, linksCell, linksOf, linksProblem, linksReadable,
  ONLY_WEB_LINKS, parseLinksCell, TOO_MANY_LINKS,
} from '../client/src/links.ts';
import { differs, FIELD_LABELS, TEXT_FIELDS } from '../client/src/files/rules.ts';
import { icsDescription, type IcsLookups } from '../client/src/ics.ts';
import type { CalendarEvent, Category, Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';

const link = (url: string, name = '') => ({ url, name });

describe('event links: the rules (SharePoint version)', () => {
  test('only http:// and https:// addresses are taken, internal SharePoint addresses included', () => {
    for (const url of [
      'https://example.com',
      'http://intranet/sites/team/Shared Documents/plan.docx',
      'HTTPS://portal.local/דף',
      'https://sp.example.org/sites/x/_layouts/15/Doc.aspx?sourcedoc={1}&action=view',
    ]) {
      assert.equal(linkProblem(link(url)), '', url);
    }
    for (const url of ['file:///C:/docs/a.docx', '\\\\server\\share\\a.docx', 'javascript:alert(1)', 'www.example.com', 'ftp://example.com', 'mailto:a@b.c', 'data:text/html,x']) {
      assert.equal(linkProblem(link(url)), ONLY_WEB_LINKS, url);
    }
    assert.equal(ONLY_WEB_LINKS, 'אפשר להוסיף רק קישורים לאתרים (http\u00a0או\u00a0https)');
    assert.equal(linkProblem(link('https://')), BAD_LINK);
    assert.equal(linkProblem(link('', 'בלי כתובת')), LINK_WITHOUT_URL);
    assert.equal(linkProblem(link('https://a.com', 'א'.repeat(101))), LINK_NAME_TOO_LONG);
    assert.equal(linkProblem(link('https://a.com', 'א'.repeat(100))), '');
    assert.equal(linkProblem(link(`https://a.com/${'x'.repeat(2000)}`)), LINK_URL_TOO_LONG);
  });

  test('up to 5 links', () => {
    const five = Array.from({ length: 5 }, (_, index) => link(`https://a.com/${index}`));
    assert.equal(linksProblem(five), '');
    assert.equal(linksProblem([...five, link('https://a.com/6')]), TOO_MANY_LINKS);
    assert.equal(linksProblem([link('https://a.com'), link('file:///x')]), ONLY_WEB_LINKS);
  });

  test('links are a field of their own: in the change log labels, not a text field (not in the Excel required columns)', () => {
    assert.equal(FIELD_LABELS.links, 'קישורים');
    assert.ok(!TEXT_FIELDS.includes('links'));
  });

  test('differs: no links and an empty list are the same; lists are compared link by link', () => {
    assert.equal(differs('links', undefined, []), false);
    assert.equal(differs('links', [], undefined), false);
    assert.equal(differs('links', [link('https://a.com', 'א')], [link('https://a.com', 'א')]), false);
    assert.equal(differs('links', [link('https://a.com', 'א')], [link('https://a.com', 'ב')]), true);
    assert.equal(differs('links', [link('https://a.com')], [link('https://b.com')]), true);
    assert.equal(differs('links', [link('https://a.com'), link('https://b.com')], [link('https://b.com'), link('https://a.com')]), true);
    assert.equal(differs('links', undefined, [link('https://a.com')]), true);
    // The others as before.
    assert.equal(differs('internal', undefined, false), false);
    assert.equal(differs('title', 'א', 'ב'), true);
  });

  test('old data: an event without links has none, and odd entries read as text', () => {
    assert.deepEqual(linksOf({}), []);
    assert.deepEqual(linksOf(null), []);
    assert.deepEqual(linksOf({ links: [{ url: 'https://a.com' } as any] }), [link('https://a.com')]);
  });

  test('Excel cell: one link per line, "name | address" or the address alone', () => {
    const links = [link('https://a.com/x', 'מסמך'), link('https://b.com')];
    assert.equal(linksCell(links), 'מסמך | https://a.com/x\nhttps://b.com');
    assert.equal(linksCell(undefined), '');
    assert.deepEqual(parseLinksCell(linksCell(links)), links);
    assert.deepEqual(parseLinksCell('\n  https://c.com  \r\n\nשם|https://d.com\nא | ב | https://e.com'), [
      link('https://c.com'), link('https://d.com', 'שם'), link('https://e.com', 'א | ב'),
    ]);
    assert.deepEqual(parseLinksCell(''), []);
  });

  test('a request shows links readably, never [object Object]', () => {
    assert.equal(linksReadable([link('https://a.com', 'מסמך'), link('https://b.com')]), 'מסמך | https://a.com; https://b.com');
    assert.equal(linksReadable([]), '—');
    assert.equal(linksReadable(undefined), '—');
  });

  test('Outlook: the links are written in the description, between the description and the meta line', () => {
    const lookups: IcsLookups = {
      units: new Map([['U-OPS', { id: 'U-OPS', name: 'מבצעים' } as Unit]]),
      layers: new Map(),
      categories: new Map([['C-EVENT', { id: 'C-EVENT', name: 'אירוע' } as Category]]),
      statuses: [],
    };
    const event = {
      id: 'E-1', title: 'תרגיל', startDate: '2026-11-10', endDate: '2026-11-10', startTime: '', endTime: '',
      unitId: 'U-OPS', layerId: '', categoryId: 'C-EVENT', location: '', description: 'פרטים', status: 'מתוכנן',
      showInGraph: false, blockedUnits: '', locked: false, createdBy: 'admin', createdAt: '', updatedBy: 'admin', updatedAt: '', version: 1,
    } as CalendarEvent;
    assert.equal(
      icsDescription({ ...event, links: [link('https://a.com', 'מסמך'), link('https://b.com')] }, lookups),
      'פרטים\n\nקישורים:\nמסמך: https://a.com\nhttps://b.com\n\nמסגרת: מבצעים | קטגוריה: אירוע | סטטוס: מתוכנן',
    );
    // Without links (or saved before they existed): as before.
    assert.equal(icsDescription(event, lookups), 'פרטים\n\nמסגרת: מבצעים | קטגוריה: אירוע | סטטוס: מתוכנן');
    assert.equal(icsDescription({ ...event, links: [] }, lookups), 'פרטים\n\nמסגרת: מבצעים | קטגוריה: אירוע | סטטוס: מתוכנן');
  });
});

const day = { startDate: '2027-03-03', endDate: '2027-03-03', unitId: 'U-ROOT', categoryId: 'C-EVENT' };

describe('event links on the site (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  before(async () => {
    site = await folderSite();
    admin = site.admin;
  });
  after(() => site.close());

  test('saved trimmed, empty rows left out; kept on a drag; changed and written to the change log as "קישורים"', async () => {
    const event = await admin('POST', '/api/events', {
      ...day, title: 'עם קישורים',
      links: [{ url: ' https://a.com/x ', name: ' מסמך ' }, { url: '', name: '' }, { url: 'http://intranet/sites/team' }],
    });
    assert.deepEqual(event.links, [link('https://a.com/x', 'מסמך'), link('http://intranet/sites/team')]);
    assert.deepEqual((await admin('GET', `/api/events/${event.id}`)).links, event.links);

    // A drag to other dates sends no links: they stay.
    const moved = await admin('PUT', `/api/events/${event.id}`, { startDate: '2027-03-04', endDate: '2027-03-04', version: 1 });
    assert.deepEqual(moved.links, event.links);

    const changed = await admin('PUT', `/api/events/${event.id}`, { ...moved, links: [link('https://b.com', 'אחר')], version: 2 });
    assert.deepEqual(changed.links, [link('https://b.com', 'אחר')]);
    const history = await admin('GET', `/api/events/${event.id}/history`);
    assert.deepEqual(history[0].changed, ['קישורים']);
    // Saving the same links again is no change of links.
    const again = await admin('PUT', `/api/events/${event.id}`, { ...changed, location: 'חדר', version: 3 });
    assert.deepEqual((await admin('GET', `/api/events/${event.id}/history`))[0].changed, ['מיקום']);
    assert.deepEqual(again.links, changed.links);

    // A new event without links has none.
    assert.deepEqual((await admin('POST', '/api/events', { ...day, title: 'בלי קישורים' })).links, []);
  });

  test('refused: file://, \\\\server, javascript:, more than 5, a name without an address', async () => {
    for (const url of ['file:///C:/a.docx', '\\\\server\\share', 'javascript:alert(1)']) {
      await assert.rejects(admin('POST', '/api/events', { ...day, title: `רע ${url}`, links: [link(url)] }), (error: any) => {
        assert.ok(refused(400)(error));
        assert.equal(error.message, ONLY_WEB_LINKS);
        return true;
      });
    }
    const six = Array.from({ length: 6 }, (_, index) => link(`https://a.com/${index}`));
    await assert.rejects(admin('POST', '/api/events', { ...day, title: 'שישה', links: six }), { message: TOO_MANY_LINKS });
    await assert.rejects(admin('POST', '/api/events', { ...day, title: 'שם בלבד', links: [link('', 'שם')] }), { message: LINK_WITHOUT_URL });
    await assert.rejects(admin('POST', '/api/events', { ...day, title: 'לא רשימה', links: 'https://a.com' }), refused(400));
    const event = await admin('POST', '/api/events', { ...day, title: 'לעדכון' });
    await assert.rejects(admin('PUT', `/api/events/${event.id}`, { links: [link('file:///x')], version: 1 }), { message: ONLY_WEB_LINKS });
  });

  test('a day of a holidays layer has no links', async () => {
    const layer = await admin('POST', '/api/layers', { name: 'חגים', color: '#8250df', kind: 'חגים' });
    const holiday = await admin('POST', '/api/events', { title: 'חג', startDate: '2027-04-01', endDate: '2027-04-01', layerId: layer.id, links: [link('https://a.com')] });
    assert.deepEqual(holiday.links, []);
  });

  test('an event saved before links existed: shown with none, saved without a change of links', async () => {
    const event = await admin('POST', '/api/events', { ...day, title: 'ישן' });
    // As saved before links existed: no "links" at all.
    for (const name of await fs.readdir(site.dataDir!)) {
      if (!name.startsWith('calendar-events-')) continue;
      const file = JSON.parse(await fs.readFile(path.join(site.dataDir!, name), 'utf8'));
      const found = file.events.find((candidate: any) => candidate.id === event.id);
      if (!found) continue;
      delete found.links;
      await fs.writeFile(path.join(site.dataDir!, name), JSON.stringify(file));
    }
    const fresh = admin.reopen();
    const old = await fresh('GET', `/api/events/${event.id}`);
    assert.equal(old.links, undefined);
    // The form sends an empty list: not a change of links.
    await fresh('PUT', `/api/events/${event.id}`, { ...old, location: 'אולם', links: [], version: old.version });
    assert.deepEqual((await fresh('GET', `/api/events/${event.id}/history`))[0].changed, ['מיקום']);
    // A drag keeps it without links.
    const dragged = await fresh('PUT', `/api/events/${event.id}`, { startDate: '2027-03-05', endDate: '2027-03-05', version: old.version + 1 });
    assert.equal(linksOf(dragged).length, 0);
  });

  test("an editor's request on a locked event carries the links, and approving it saves them", async () => {
    const unit = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
    await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: unit.id });
    const editor = site.visitor();
    await editor.login('ops');
    const event = await admin('POST', '/api/events', { ...day, title: 'נעול', unitId: unit.id, locked: true });
    // Only what changes: here, the links.
    const request = await editor('POST', '/api/requests', {
      targetId: event.id, action: 'עדכון', changes: { ...event, links: [link(' https://a.com ', 'מסמך'), link('', '')] },
    });
    assert.deepEqual(request.changes, { links: [link('https://a.com', 'מסמך')] });
    assert.deepEqual(request.before, { links: [] });
    await assert.rejects(
      editor('POST', '/api/requests', { targetId: event.id, action: 'עדכון', changes: { links: [link('file:///x')] } }),
      { message: ONLY_WEB_LINKS },
    );
    await admin('POST', `/api/requests/${request.id}/approve`);
    assert.deepEqual((await admin('GET', `/api/events/${event.id}`)).links, [link('https://a.com', 'מסמך')]);
    assert.ok((await admin('GET', `/api/events/${event.id}/history`))[0].changed.includes('קישורים'));
  });

  test('Excel: exported one per line; a new row brings its links, a bad link fails its row, a file without the column still imports', async () => {
    const event = await admin('POST', '/api/events', {
      ...day, title: 'לייצוא', startDate: '2027-05-05', endDate: '2027-05-05', links: [link('https://a.com/x', 'מסמך'), link('https://b.com')],
    });
    const exported = await admin.backend!.exportFile(new URLSearchParams());
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(exported);
    const sheet = workbook.getWorksheet('מופעים')!;
    const headers = sheet.getRow(1).values as string[];
    assert.equal(headers[headers.length - 1], 'קישורים', 'the new column is the last one');
    const cell = (row: ExcelJS.Row, header: string) => row.getCell(headers.indexOf(header));
    let exportedRow: ExcelJS.Row | undefined;
    sheet.eachRow((row) => {
      if (cell(row, 'מזהה').value === event.id) exportedRow = row;
    });
    assert.equal(cell(exportedRow!, 'קישורים').value, 'מסמך | https://a.com/x\nhttps://b.com');

    const add = (title: string, links: string) => {
      const row = sheet.addRow([]);
      cell(row, 'כותרת').value = title;
      cell(row, 'תאריך התחלה').value = '06/05/2027';
      cell(row, 'מזהה מסגרת').value = 'U-ROOT';
      cell(row, 'קטגוריה').value = 'C-EVENT';
      cell(row, 'קישורים').value = links;
      return row.number;
    };
    add('מיובא עם קישורים', 'דף | https://c.com\nhttp://intranet/sites/x');
    const bad = add('מיובא עם קישור רע', 'file:///C:/a.docx');
    const report = await admin.backend!.importFile((await workbook.xlsx.writeBuffer()) as ArrayBuffer, false);
    assert.equal(report.added, 1);
    assert.deepEqual(report.invalid.filter((row: any) => row.row === bad), [{ row: bad, title: 'מיובא עם קישור רע', error: ONLY_WEB_LINKS }]);
    const events = await admin.reopen()('GET', '/api/events');
    assert.deepEqual(events.find((candidate: any) => candidate.title === 'מיובא עם קישורים').links, [link('https://c.com', 'דף'), link('http://intranet/sites/x')]);
    assert.deepEqual(events.find((candidate: any) => candidate.id === event.id).links, event.links, 'an existing event is never changed');

    // A file exported before links existed: no such column.
    const old = new ExcelJS.Workbook();
    await old.xlsx.load(exported);
    const oldSheet = old.getWorksheet('מופעים')!;
    oldSheet.spliceColumns(headers.indexOf('קישורים'), 1);
    const oldHeaders = oldSheet.getRow(1).values as string[];
    assert.ok(!oldHeaders.includes('קישורים'));
    const row = oldSheet.addRow([]);
    row.getCell(oldHeaders.indexOf('כותרת')).value = 'מקובץ ישן';
    row.getCell(oldHeaders.indexOf('תאריך התחלה')).value = '07/05/2027';
    row.getCell(oldHeaders.indexOf('מזהה מסגרת')).value = 'U-ROOT';
    row.getCell(oldHeaders.indexOf('קטגוריה')).value = 'C-EVENT';
    const oldReport = await admin.backend!.importFile((await old.xlsx.writeBuffer()) as ArrayBuffer, false);
    assert.equal(oldReport.added, 1);
    const fromOld = (await admin.reopen()('GET', '/api/events')).find((candidate: any) => candidate.title === 'מקובץ ישן');
    assert.deepEqual(fromOld.links, []);
  });
});
