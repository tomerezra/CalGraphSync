// SharePoint version only: a category an administrator gives to one מסגרת - for that מסגרת only, or
// for it and every מסגרת beneath it. Only events there may get it: on saving, in requests and their
// approval, and in an Excel import; an existing event keeps its category; a מסגרת that owns a
// category cannot be deleted; old files without the new fields keep working.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { after, before, describe, test } from 'node:test';
import ExcelJS from 'exceljs';
import { CATEGORY_NOT_ALLOWED, categoryAllowed, categoryChoices, categoryNeedsCheck } from '../client/src/categoryScope.ts';
import type { Unit } from '../client/src/types.ts';
import { type Api, EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';

const refusedWith = (status: number, text: RegExp | string) => (error: any) =>
  error.status === status && (typeof text === 'string' ? error.message === text : text.test(error.message));
const notAllowed = refusedWith(400, CATEGORY_NOT_ALLOWED);

describe('categoryAllowed: whose events may use a category', () => {
  const unit = (id: string, parentId: string) => ({ id, parentId, name: id, color: '', order: 1, icon: '' }) as Unit;
  // ROOT > A > A1 > A1a; ROOT > B
  const units = [unit('ROOT', ''), unit('A', 'ROOT'), unit('A1', 'A'), unit('A1a', 'A1'), unit('B', 'ROOT')];
  const self = { ownerUnit: 'A', ownerScope: 'self' as const };
  const tree = { ownerUnit: 'A', ownerScope: 'tree' as const };

  test('no owner: everyone, layers too', () => {
    for (const id of ['ROOT', 'A', 'A1', 'B', '']) assert.equal(categoryAllowed({}, id, units), true, id);
    assert.equal(categoryAllowed({ ownerUnit: '' }, 'B', units), true);
  });

  test("'self': only the owner - not the מסגרת above, beneath, in another branch, or a layer", () => {
    assert.deepEqual(['A', 'ROOT', 'A1', 'A1a', 'B', ''].map((id) => categoryAllowed(self, id, units)), [true, false, false, false, false, false]);
  });

  test("'tree': the owner and every מסגרת beneath it - not the one above, another branch, or a layer", () => {
    assert.deepEqual(['A', 'A1', 'A1a', 'ROOT', 'B', ''].map((id) => categoryAllowed(tree, id, units)), [true, true, true, false, false, false]);
  });

  test('an owner that no longer exists counts as none', () => {
    assert.equal(categoryAllowed({ ownerUnit: 'GONE', ownerScope: 'self' }, 'B', units), true);
    assert.equal(categoryAllowed({ ownerUnit: 'GONE', ownerScope: 'self' }, '', units), true);
  });

  test('checked on a new event, and on a change only when the category or the owner changed', () => {
    const event = { categoryId: 'C1', unitId: 'A', layerId: '' };
    assert.equal(categoryNeedsCheck(event), true);
    assert.equal(categoryNeedsCheck(event, { ...event }), false);
    assert.equal(categoryNeedsCheck(event, { ...event, categoryId: 'C2' }), true);
    assert.equal(categoryNeedsCheck(event, { ...event, unitId: 'B' }), true);
    assert.equal(categoryNeedsCheck({ ...event, unitId: '', layerId: 'L' }, { ...event, unitId: '', layerId: 'L2' }), true);
  });

  test("the event form offers only the categories of the form's מסגרת, and keeps an existing event's own while it stays", () => {
    const categories = [
      { id: 'FREE', name: 'כללית', color: '', edgesOnly: false, colorsDay: false },
      { id: 'A-ONLY', name: 'של א', color: '', edgesOnly: false, colorsDay: false, ...self },
      { id: 'A-TREE', name: 'של א ומתחת', color: '', edgesOnly: false, colorsDay: false, ...tree },
    ];
    const ids = (list: { id: string }[]) => list.map((category) => category.id);
    const fresh = { categoryId: 'FREE', unitId: 'A' };
    assert.deepEqual(ids(categoryChoices({ unitId: 'A' }, fresh, categories, units)), ['FREE', 'A-ONLY', 'A-TREE']);
    assert.deepEqual(ids(categoryChoices({ unitId: 'A1' }, fresh, categories, units)), ['FREE', 'A-TREE']);
    assert.deepEqual(ids(categoryChoices({ unitId: 'B' }, fresh, categories, units)), ['FREE']);
    assert.deepEqual(ids(categoryChoices({ unitId: '', layerId: 'L' }, fresh, categories, units)), ['FREE']);
    // An existing event of B whose category is A's (given to A after it was saved) keeps it while in B...
    const saved = { id: 'E1', categoryId: 'A-ONLY', unitId: 'B', layerId: '' };
    assert.deepEqual(ids(categoryChoices({ unitId: 'B', layerId: '' }, saved, categories, units)), ['FREE', 'A-ONLY']);
    // ...but not once moved elsewhere.
    assert.deepEqual(ids(categoryChoices({ unitId: 'A1', layerId: '' }, saved, categories, units)), ['FREE', 'A-TREE']);
  });
});

describe('a category of one מסגרת (SharePoint version)', () => {
  let site: Site;
  let admin: Api;
  let editorA: Api;
  let editorA1: Api;
  let A: any, A1: any, A1a: any, B: any;
  let free: any, onlyA: any, treeA: any;
  let n = 0;
  // Each event on its own day, so none is a twin of another.
  const day = () => {
    n += 1;
    const date = `2027-03-${String(n).padStart(2, '0')}`;
    return { startDate: date, endDate: date };
  };
  const event = (unitId: string, categoryId: string, extra: object = {}) => ({ title: `מופע ${n + 1}`, ...day(), unitId, categoryId, ...extra });

  before(async () => {
    site = await folderSite();
    admin = site.admin;
    A = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
    A1 = await admin('POST', '/api/units', { name: 'צוות', parentId: A.id });
    A1a = await admin('POST', '/api/units', { name: 'חוליה', parentId: A1.id });
    B = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
    await admin('POST', '/api/users', { username: 'ed-a', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: A.id });
    await admin('POST', '/api/users', { username: 'ed-a1', fullName: 'עורך צוות', password: PASSWORD, role: EDITOR, unitId: A1.id });
    editorA = site.visitor();
    await editorA.login('ed-a');
    editorA1 = site.visitor();
    await editorA1.login('ed-a1');
    free = await admin('POST', '/api/categories', { name: 'כללית', color: '#0969da' });
    onlyA = await admin('POST', '/api/categories', { name: 'רק מבצעים', color: '#8250df', ownerUnit: A.id, ownerScope: 'self' });
    treeA = await admin('POST', '/api/categories', { name: 'מבצעים ומתחת', color: '#bf3989', ownerUnit: A.id, ownerScope: 'tree' });
  });
  after(() => site.close());

  test('only an administrator gives a category to a מסגרת; the מסגרת must exist and the scope be one of the two', async () => {
    assert.deepEqual([onlyA.ownerUnit, onlyA.ownerScope, treeA.ownerScope], [A.id, 'self', 'tree']);
    assert.equal('ownerUnit' in free, false, 'a category of every מסגרת has no owner fields');
    await assert.rejects(editorA('PUT', `/api/categories/${free.id}`, { ownerUnit: A.id }), refused(403));
    await assert.rejects(admin('POST', '/api/categories', { name: 'שגויה', color: '#000000', ownerUnit: 'U-NONE' }), refused(400));
    await assert.rejects(admin('POST', '/api/categories', { name: 'שגויה', color: '#000000', ownerUnit: A.id, ownerScope: 'all' }), refused(400));
    // Given and taken back: back to every מסגרת, without the fields.
    const given = await admin('PUT', `/api/categories/${free.id}`, { ownerUnit: B.id });
    assert.deepEqual([given.ownerUnit, given.ownerScope], [B.id, 'self']);
    const back = await admin('PUT', `/api/categories/${free.id}`, { ownerUnit: '' });
    assert.equal('ownerUnit' in back, false);
    const listed = (await site.visitor()('GET', '/api/categories')).find((category: any) => category.id === treeA.id);
    assert.deepEqual([listed.ownerUnit, listed.ownerScope], [A.id, 'tree']);
  });

  test("'רק המסגרת': only the owner's events - not the מסגרת above, beneath or in another branch; an administrator too", async () => {
    await editorA('POST', '/api/events', event(A.id, onlyA.id));
    await admin('POST', '/api/events', event(A.id, onlyA.id));
    await assert.rejects(editorA('POST', '/api/events', event(A1.id, onlyA.id)), notAllowed);
    await assert.rejects(admin('POST', '/api/events', event(A1.id, onlyA.id)), notAllowed);
    await assert.rejects(admin('POST', '/api/events', event('U-ROOT', onlyA.id)), notAllowed);
    await assert.rejects(admin('POST', '/api/events', event(B.id, onlyA.id)), notAllowed);
  });

  test("'המסגרת והמסגרות שמתחתיה': the owner and every מסגרת beneath it - not above, not another branch, not a layer", async () => {
    await editorA('POST', '/api/events', event(A.id, treeA.id));
    await editorA1('POST', '/api/events', event(A1.id, treeA.id));
    await editorA1('POST', '/api/events', event(A1a.id, treeA.id));
    await assert.rejects(admin('POST', '/api/events', event('U-ROOT', treeA.id)), notAllowed);
    await assert.rejects(admin('POST', '/api/events', event(B.id, treeA.id)), notAllowed);
    const layer = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
    await assert.rejects(admin('POST', '/api/events', { ...event('', treeA.id), layerId: layer.id }), notAllowed);
    await admin('POST', '/api/events', { ...event('', free.id), layerId: layer.id });
  });

  test('an existing event keeps its category; moving it, or choosing a category of another מסגרת, is checked', async () => {
    const later = await admin('POST', '/api/categories', { name: 'תינתן אחר כך', color: '#1a7f37' });
    const old = await admin('POST', '/api/events', event(B.id, later.id));
    await admin('PUT', `/api/categories/${later.id}`, { ownerUnit: A.id, ownerScope: 'self' });
    // Saved again with no change of category or מסגרת: fine, also by dragging its dates.
    const renamed = await admin('PUT', `/api/events/${old.id}`, { ...old, title: 'שם חדש' });
    const moved = await admin('PUT', `/api/events/${renamed.id}`, { version: renamed.version, ...day() });
    assert.equal(moved.categoryId, later.id);
    // Moved to another מסגרת where the category is not available: refused.
    const ofA = await editorA('POST', '/api/events', event(A.id, onlyA.id));
    await assert.rejects(editorA('PUT', `/api/events/${ofA.id}`, { ...ofA, unitId: A1.id }), notAllowed);
    // A category of another מסגרת chosen: refused.
    const ofA1 = await editorA1('POST', '/api/events', event(A1.id, free.id));
    await assert.rejects(editorA1('PUT', `/api/events/${ofA1.id}`, { ...ofA1, categoryId: onlyA.id }), notAllowed);
    // Moved with a category that is available there: fine.
    const tree = await editorA('POST', '/api/events', event(A.id, treeA.id));
    assert.equal((await editorA('PUT', `/api/events/${tree.id}`, { ...tree, unitId: A1a.id })).unitId, A1a.id);
  });

  test('restoring from the recycle bin brings the event back with its category, even if no longer available there', async () => {
    const category = await admin('POST', '/api/categories', { name: 'לסל', color: '#9a6700' });
    const binned = await editorA1('POST', '/api/events', event(A1.id, category.id));
    await editorA1('DELETE', `/api/events/${binned.id}`);
    await admin('PUT', `/api/categories/${category.id}`, { ownerUnit: B.id });
    await editorA1.reopen()('POST', `/api/deleted/${binned.id}/restore`);
    const back = (await admin.reopen()('GET', '/api/events')).find((candidate: any) => candidate.id === binned.id);
    assert.equal(back.categoryId, category.id);
  });

  test('requests: refused when sent with a category of another מסגרת, and checked again when approved', async () => {
    // A locked event: the editor can only ask.
    const locked = await admin('POST', '/api/events', event(A1.id, free.id, { locked: true }));
    await assert.rejects(
      editorA1('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { categoryId: onlyA.id }, note: '' }),
      notAllowed,
    );
    const category = await admin('POST', '/api/categories', { name: 'תשתנה', color: '#57606a' });
    const asked = await editorA1('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { categoryId: category.id }, note: '' });
    // Blocked dates: an add request is checked the same way.
    const blocked = day();
    await editorA('POST', '/api/events', { title: 'חוסם', ...blocked, unitId: A.id, categoryId: free.id, blockedUnits: [A1.id] });
    const add = { title: 'בדיוק אז', ...blocked, unitId: A1.id };
    await assert.rejects(editorA1.reopen()('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...add, categoryId: onlyA.id }, note: '' }), notAllowed);
    const addAsked = await editorA1.reopen()('POST', '/api/requests', { subject: 'חסימה', action: 'הוספה', changes: { ...add, categoryId: category.id }, note: '' });

    // Meanwhile the category is given to another מסגרת: neither can be approved, one by one or all at once.
    await admin('PUT', `/api/categories/${category.id}`, { ownerUnit: B.id });
    await assert.rejects(admin.reopen()('POST', `/api/requests/${asked.id}/approve`, { reason: '' }), notAllowed);
    await assert.rejects(admin.reopen()('POST', `/api/requests/${addAsked.id}/approve`, { reason: '' }), notAllowed);
    const all = await admin.reopen()('POST', '/api/requests/approve-all', { ids: [asked.id, addAsked.id] });
    assert.deepEqual(all, { approved: 0, left: 2 });
    // Given to the editor's מסגרת and beneath: approved.
    await admin('PUT', `/api/categories/${category.id}`, { ownerUnit: A.id, ownerScope: 'tree' });
    await admin.reopen()('POST', `/api/requests/${asked.id}/approve`, { reason: '' });
    await admin.reopen()('POST', `/api/requests/${addAsked.id}/approve`, { reason: '' });
    const events = await admin.reopen()('GET', '/api/events');
    assert.equal(events.find((candidate: any) => candidate.id === locked.id).categoryId, category.id);
    assert.equal(events.find((candidate: any) => candidate.id === addAsked.targetId).categoryId, category.id);
  });

  test('Excel import: a row whose category is not available in its מסגרת is skipped with the reason', async () => {
    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.load(await admin.backend!.exportFile(new URLSearchParams('categories=none')));
    const sheet = workbook.getWorksheet('מופעים')!;
    const headers = sheet.getRow(1).values as string[];
    const add = (title: string, unitId: string, categoryId: string) => {
      const row = sheet.addRow([]);
      const set = (header: string, value: string) => (row.getCell(headers.indexOf(header)).value = value);
      set('כותרת', title);
      set('תאריך התחלה', '10/05/2027');
      set('מזהה מסגרת', unitId);
      set('קטגוריה', categoryId);
      return row.number;
    };
    const wrong = add('של מסגרת אחרת', B.id, onlyA.id);
    add('במקום', A1.id, treeA.id);
    const file = (await workbook.xlsx.writeBuffer()) as ArrayBuffer;
    const report = await admin.backend!.importFile(file, false);
    assert.equal(report.added, 1);
    assert.deepEqual(report.invalid, [{ row: wrong, title: 'של מסגרת אחרת', error: CATEGORY_NOT_ALLOWED }]);
  });

  test('a מסגרת that owns a category cannot be deleted - directly or by request - until the category is changed', async () => {
    const owner = await admin('POST', '/api/units', { name: 'זמנית', parentId: A1.id });
    const category = await admin('POST', '/api/categories', { name: 'של הזמנית', color: '#953800', ownerUnit: owner.id });
    const message = /^אי אפשר למחוק את המסגרת, כי הקטגוריה "של הזמנית" שייכת לה\./;
    await assert.rejects(admin('DELETE', `/api/units/${owner.id}`), refusedWith(400, message));
    await assert.rejects(admin('DELETE', `/api/units/${owner.id}?withEvents=1`), refusedWith(400, message));
    await assert.rejects(editorA1.reopen()('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: owner.id, note: '' }), refusedWith(400, message));
    // Asked while it owned nothing, approved once it does: refused on approval.
    await admin('PUT', `/api/categories/${category.id}`, { ownerUnit: '' });
    const request = await editorA1.reopen()('POST', '/api/requests', { subject: 'מסגרת', action: 'מחיקה', targetId: owner.id, note: '' });
    await admin('PUT', `/api/categories/${category.id}`, { ownerUnit: owner.id, ownerScope: 'tree' });
    await assert.rejects(admin.reopen()('POST', `/api/requests/${request.id}/approve`, { reason: '' }), refusedWith(400, message));
    // Two categories: both named.
    const second = await admin('POST', '/api/categories', { name: 'עוד אחת', color: '#6639ba', ownerUnit: owner.id });
    await assert.rejects(admin('DELETE', `/api/units/${owner.id}`), refusedWith(400, /הקטגוריות "של הזמנית", "עוד אחת" שייכות לה/));
    await admin('PUT', `/api/categories/${second.id}`, { ownerUnit: '' });
    await admin('PUT', `/api/categories/${category.id}`, { ownerUnit: A1.id });
    await admin.reopen()('POST', `/api/requests/${request.id}/approve`, { reason: '' });
    assert.equal((await admin.reopen()('GET', '/api/units')).some((unit: any) => unit.id === owner.id), false);
  });

  test('old files: categories without the new fields are for everyone; an owner that no longer exists is dropped', async () => {
    const file = path.join(site.dataDir!, 'calendar-settings.txt');
    const settings = JSON.parse(await fs.readFile(file, 'utf8'));
    for (const category of settings.categories) {
      delete category.ownerUnit;
      delete category.ownerScope;
    }
    settings.categories.find((category: any) => category.id === 'C-MEETING').ownerUnit = 'U-GONE';
    settings.categories.find((category: any) => category.id === 'C-MEETING').ownerScope = 'tree';
    await fs.writeFile(file, JSON.stringify(settings));

    const fresh = site.visitor();
    await fresh.login('admin');
    const categories = await fresh('GET', '/api/categories');
    assert.ok(categories.every((category: any) => !('ownerUnit' in category) && !('ownerScope' in category)));
    for (const categoryId of [onlyA.id, 'C-MEETING']) await fresh('POST', '/api/events', event(B.id, categoryId));
    // Saved again with its owner fields only once an administrator sets them.
    await fresh('PUT', `/api/categories/${onlyA.id}`, { ownerUnit: A.id });
    const saved = JSON.parse(await fs.readFile(file, 'utf8')).categories;
    assert.deepEqual(saved.filter((category: any) => 'ownerUnit' in category).map((category: any) => [category.id, category.ownerScope]), [[onlyA.id, 'self']]);
  });

  test('a backup keeps the owner of each category, and restoring it brings the owner back', async () => {
    const fresh = site.visitor();
    await fresh.login('admin');
    // (The test above took the owners out of the file.)
    await fresh('PUT', `/api/categories/${treeA.id}`, { ownerUnit: A.id, ownerScope: 'tree' });
    await fresh('POST', '/api/backups');
    const backup = (await fresh('GET', '/api/backups')).find((candidate: any) => candidate.label === 'גיבוי ידני');
    await fresh('PUT', `/api/categories/${treeA.id}`, { ownerUnit: '' });
    await fresh('POST', `/api/backups/${encodeURIComponent(backup.name)}/restore`);
    const restored = (await site.visitor()('GET', '/api/categories')).find((category: any) => category.id === treeA.id);
    assert.deepEqual([restored.ownerUnit, restored.ownerScope], [A.id, 'tree']);
    await assert.rejects(fresh.reopen()('POST', '/api/events', event(B.id, treeA.id)), notAllowed);
  });
});
