// Deleting many events at once, and a unit or layer together with its events - an administrator's
// tools, in both versions of the site.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { eventsToDelete, NO_CRITERIA } from '../client/src/bulkDelete.ts';
import { EDITOR, PASSWORD, refused, SITES } from './sites.ts';

for (const [name, open] of SITES) {
  describe(`deletion (${name})`, () => {
    test('an administrator deletes chosen events at once, locked ones too, each in the change log', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: ops.id });
        const day = { startDate: '2026-11-03', endDate: '2026-11-03', unitId: ops.id, categoryId: 'C-EVENT' };
        const first = await admin('POST', '/api/events', { ...day, title: 'ראשון' });
        const locked = await admin('POST', '/api/events', { ...day, title: 'נעול', locked: true });
        const kept = await admin('POST', '/api/events', { ...day, title: 'נשאר' });

        const editor = site.visitor();
        await editor.login('ops');
        await assert.rejects(editor('POST', '/api/events/delete-many', { ids: [first.id] }), refused(403));

        assert.deepEqual(await admin('POST', '/api/events/delete-many', { ids: [first.id, locked.id] }), { deleted: 2 });
        // Asked again (or gone meanwhile): nothing more is deleted.
        assert.deepEqual(await admin('POST', '/api/events/delete-many', { ids: [first.id] }), { deleted: 0 });
        const left = await site.visitor()('GET', '/api/events');
        assert.deepEqual(left.map((event: any) => event.id), [kept.id]);
        const deletions = (await site.visitor()('GET', '/api/changes')).filter((change: any) => change.action === 'מחיקה');
        assert.deepEqual(deletions.map((change: any) => change.title).sort(), ['נעול', 'ראשון']);
      } finally {
        await site.close();
      }
    });

    test('a unit or a layer is deleted together with its events when asked; sub-units and users still stop it', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
        const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
        const day = { startDate: '2026-11-03', endDate: '2026-11-03', categoryId: 'C-EVENT' };
        await admin('POST', '/api/events', { ...day, title: 'של הצוות', unitId: team.id });
        await admin('POST', '/api/events', { ...day, title: 'של המבצעים', unitId: ops.id });
        await admin('POST', '/api/events', { ...day, title: 'של משאבי אנוש', unitId: hr.id });

        // Without asking, a unit with events is not deleted.
        await assert.rejects(admin('DELETE', `/api/units/${team.id}`), refused(400));
        // With its events: a unit with sub-units is still not deleted.
        await assert.rejects(admin('DELETE', `/api/units/${ops.id}?withEvents=1`), refused(400));
        await admin('DELETE', `/api/units/${team.id}?withEvents=1`);
        // Nor one that users belong to.
        await admin('POST', '/api/users', { username: 'hr-editor', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: hr.id });
        await assert.rejects(admin('DELETE', `/api/units/${hr.id}?withEvents=1`), refused(400));
        await admin('DELETE', `/api/units/${ops.id}?withEvents=1`);

        const outside = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
        await admin('POST', '/api/events', { ...day, title: 'ביקור', layerId: outside.id });
        await assert.rejects(admin('DELETE', `/api/layers/${outside.id}`), refused(400));
        await admin('DELETE', `/api/layers/${outside.id}?withEvents=1`);

        const visitor = site.visitor();
        assert.deepEqual((await visitor('GET', '/api/events')).map((event: any) => event.title), ['של משאבי אנוש']);
        assert.deepEqual((await visitor('GET', '/api/units')).map((unit: any) => unit.name).sort(), ['הארגון', 'משאבי אנוש'].sort());
        assert.deepEqual(await visitor('GET', '/api/layers'), []);
        const deleted = (await visitor('GET', '/api/changes')).filter((change: any) => change.action === 'מחיקה');
        assert.deepEqual(deleted.map((change: any) => change.title).sort(), ['ביקור', 'של המבצעים', 'של הצוות'].sort());
      } finally {
        await site.close();
      }
    });
  });
}

describe('choosing events to delete', () => {
  const units = [
    { id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#000000', order: 1, icon: '' },
    { id: 'U-OPS', name: 'מבצעים', parentId: 'U-ROOT', color: '#000000', order: 1, icon: '' },
    { id: 'U-TEAM', name: 'צוות', parentId: 'U-OPS', color: '#000000', order: 1, icon: '' },
  ];
  const event = (id: string, fields: Record<string, unknown>) =>
    ({ id, title: id, startDate: '2026-11-03', endDate: '2026-11-03', unitId: '', layerId: '', categoryId: 'C-EVENT', status: 'מתוכנן', ...fields }) as any;
  const events = [
    event('ops', { unitId: 'U-OPS' }),
    event('team', { unitId: 'U-TEAM', categoryId: 'C-TRAINING' }),
    event('long', { unitId: 'U-ROOT', startDate: '2026-10-30', endDate: '2026-11-05', status: 'בוטל' }),
    event('holiday', { layerId: 'L-HOL', categoryId: '', status: '' }),
  ];
  const ids = (criteria: object) => eventsToDelete(events, units as any, { ...NO_CRITERIA, ...criteria }).map((e) => e.id);

  test('by unit (with or without the units beneath), layer, category, status and dates', () => {
    assert.deepEqual(ids({}), []);
    assert.deepEqual(ids({ where: 'unit:U-OPS' }), ['ops', 'team']);
    assert.deepEqual(ids({ where: 'unit:U-OPS', beneath: false }), ['ops']);
    assert.deepEqual(ids({ where: 'layer:L-HOL' }), ['holiday']);
    assert.deepEqual(ids({ categoryId: 'C-TRAINING' }), ['team']);
    assert.deepEqual(ids({ status: 'בוטל' }), ['long']);
    // Only events entirely inside the dates.
    assert.deepEqual(ids({ from: '2026-11-01', to: '2026-11-30' }), ['ops', 'team', 'holiday']);
    assert.deepEqual(ids({ where: 'unit:U-ROOT', from: '2026-11-01' }), ['ops', 'team']);
  });
});
