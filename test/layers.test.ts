// Layers - holidays and outside bodies - in both versions of the site. The same scenario runs
// against the server (over HTTP) and against the version without a server (in-browser API on a
// stand-in SharePoint library), so the two keep the same rules.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { holidaysOfYear } from '../client/src/holidays.ts';
import { EDITOR, PASSWORD, refused, SITES } from './sites.ts';

for (const [name, open] of SITES) {
  describe(`layers (${name})`, () => {
    test('layers are managed by an administrator and edited by the users chosen for them', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
        const opsUser = await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
        const liaison = await admin('POST', '/api/users', { username: 'liaison', fullName: 'קישור', password: PASSWORD, role: EDITOR, unitId: hr.id });

        // Only an administrator creates layers, and the name, colour, kind and editors are checked.
        const editor = site.visitor();
        await editor.login('ops');
        await assert.rejects(editor('POST', '/api/layers', { name: 'x', color: '#123456', kind: 'מופעים' }), refused(403));
        await assert.rejects(admin('POST', '/api/layers', { name: 'x', color: '#123456', kind: 'אחר' }), refused(400));
        await assert.rejects(admin('POST', '/api/layers', { name: 'x', color: '#123456', kind: 'מופעים', editors: ['nobody'] }), refused(400));

        const holidays = await admin('POST', '/api/layers', { name: 'חגים ומועדים', color: '#d4a72c', kind: 'חגים' });
        const outside = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים', editors: [liaison.id] });
        assert.equal(outside.editors, liaison.id);
        assert.deepEqual((await site.visitor()('GET', '/api/layers')).map((layer: any) => layer.name), ['חגים ומועדים', 'גורם חיצוני']);

        // The chosen user edits the layer's events; an editor who was not chosen cannot.
        const other = site.visitor();
        await other.login('liaison');
        const visit = await other('POST', '/api/events', {
          title: 'ביקור', startDate: '2026-11-03', endDate: '2026-11-03', layerId: outside.id, unitId: hr.id,
          categoryId: 'C-EVENT',
        });
        // An event of a layer has no unit, and blocks nothing unless an administrator sets a block
        // (the SharePoint version only; see layer-blocking.test.ts).
        assert.equal(visit.unitId, '');
        assert.equal(visit.blockedUnits, '');
        assert.equal(visit.layerId, outside.id);
        await assert.rejects(editor('POST', '/api/events', {
          title: 'לא שלו', startDate: '2026-11-03', endDate: '2026-11-03', layerId: outside.id, categoryId: 'C-EVENT',
        }), refused(403));
        await assert.rejects(editor('PUT', `/api/events/${visit.id}`, { ...visit, title: 'שינוי' }), refused(403));
        const renamed = await other('PUT', `/api/events/${visit.id}`, { ...visit, title: 'ביקור מעודכן' });
        assert.equal(renamed.title, 'ביקור מעודכן');
        // Nor can the chosen user take the event out of the layer into a unit they do not edit.
        await assert.rejects(other('PUT', `/api/events/${visit.id}`, { ...renamed, layerId: '', unitId: ops.id }), refused(403));

        // Blocking is about the organisation's units: an event of a layer is not blocked.
        await admin('POST', '/api/events', {
          title: 'תרגיל', startDate: '2026-11-10', endDate: '2026-11-12', unitId: 'U-ROOT', categoryId: 'C-EVENT', blockedUnits: ['U-ROOT'],
        });
        await assert.rejects(other('POST', '/api/events', {
          title: 'של המסגרת', startDate: '2026-11-11', endDate: '2026-11-11', unitId: hr.id, categoryId: 'C-EVENT',
        }), refused(403));
        await other('POST', '/api/events', {
          title: 'ביקור בזמן התרגיל', startDate: '2026-11-11', endDate: '2026-11-11', layerId: outside.id, categoryId: 'C-EVENT',
        });

        // A layer with events cannot be deleted, nor change its kind; an empty one can be deleted.
        await assert.rejects(admin('DELETE', `/api/layers/${outside.id}`), refused(400));
        await assert.rejects(admin('PUT', `/api/layers/${outside.id}`, { kind: 'חגים' }), refused(400));
        const spare = await admin('POST', '/api/layers', { name: 'זמנית', color: '#000000', kind: 'מופעים' });
        await admin('DELETE', `/api/layers/${spare.id}`);
        assert.equal(opsUser.role, EDITOR);
        assert.ok(holidays.id);
      } finally {
        await site.close();
      }
    });

    test("a year's holidays are added once, as days without category or status", async () => {
      const site = await open();
      try {
        const { admin } = site;
        const layer = await admin('POST', '/api/layers', { name: 'חגים', color: '#d4a72c', kind: 'חגים' });
        const year = holidaysOfYear(2026);
        const first = await admin('POST', `/api/layers/${layer.id}/holidays`, { holidays: year });
        assert.deepEqual(first, { added: year.length, skipped: 0 });
        // Adding the same year again changes nothing.
        assert.deepEqual(await admin('POST', `/api/layers/${layer.id}/holidays`, { holidays: year }), { added: 0, skipped: year.length });

        const events = await site.visitor()('GET', '/api/events?from=2026-01-01&to=2026-12-31');
        assert.equal(events.length, year.length);
        const pesach = events.find((event: any) => event.title === 'פסח');
        assert.equal(pesach.startDate, '2026-04-02');
        assert.deepEqual([pesach.categoryId, pesach.status, pesach.unitId, pesach.showInGraph], ['', '', '', false]);
        // Not written to the recent changes.
        assert.deepEqual(await admin('GET', '/api/changes'), []);

        // Only into a holidays layer, and only by its editors.
        const outside = await admin('POST', '/api/layers', { name: 'חיצוני', color: '#8250df', kind: 'מופעים' });
        await assert.rejects(admin('POST', `/api/layers/${outside.id}/holidays`, { holidays: year }), refused(400));
        await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
        const editor = site.visitor();
        await editor.login('ops');
        await assert.rejects(editor('POST', `/api/layers/${layer.id}/holidays`, { holidays: year }), refused(403));
      } finally {
        await site.close();
      }
    });

    test('filters: units are about the organisation, layers about the layers, and holidays always show', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const holidays = await admin('POST', '/api/layers', { name: 'חגים', color: '#d4a72c', kind: 'חגים' });
        const outside = await admin('POST', '/api/layers', { name: 'חיצוני', color: '#8250df', kind: 'מופעים' });
        await admin('POST', `/api/layers/${holidays.id}/holidays`, { holidays: [{ title: 'חג', startDate: '2026-11-02', endDate: '2026-11-02' }] });
        const day = { startDate: '2026-11-03', endDate: '2026-11-03' };
        await admin('POST', '/api/events', { ...day, title: 'של הארגון', unitId: 'U-ROOT', categoryId: 'C-EVENT' });
        await admin('POST', '/api/events', { ...day, title: 'של מבצעים', unitId: ops.id, categoryId: 'C-MEETING' });
        await admin('POST', '/api/events', { ...day, title: 'חיצוני', layerId: outside.id, categoryId: 'C-EVENT', showInGraph: true });

        const titles = async (query: string) =>
          (await admin('GET', `/api/events?from=2026-11-01&to=2026-11-30&${query}`)).map((event: any) => event.title).sort();
        assert.deepEqual(await titles(''), ['חג', 'חיצוני', 'של הארגון', 'של מבצעים']);
        // Choosing a unit leaves the layers in view.
        assert.deepEqual(await titles(`units=${ops.id}`), ['חג', 'חיצוני', 'של מבצעים']);
        // Choosing layers leaves the units in view.
        assert.deepEqual(await titles(`layers=${outside.id}`), ['חיצוני', 'של הארגון', 'של מבצעים']);
        // A holiday has no category or status, so those filters do not hide it.
        assert.deepEqual(await titles('categories=C-MEETING'), ['חג', 'של מבצעים']);
        // The graph shows the holidays (as shaded days) and what is marked for it.
        assert.deepEqual(await titles('graph=1'), ['חג', 'חיצוני']);
      } finally {
        await site.close();
      }
    });
  });
}
