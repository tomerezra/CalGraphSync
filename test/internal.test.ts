// Internal events, and full names in the change log - in both versions of the site.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { EDITOR, PASSWORD, refused, SITES } from './sites.ts';

for (const [name, open] of SITES) {
  describe(`internal events and full names (${name})`, () => {
    test('an internal event is shown to its own units, and to anyone who asks for internal events', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
        const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
        await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
        await admin('POST', '/api/users', { username: 'team', fullName: 'עורך צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
        await admin('POST', '/api/users', { username: 'hr-editor', fullName: 'עורכת משאבי אנוש', password: PASSWORD, role: EDITOR, unitId: hr.id });
        const opsEditor = site.visitor();
        await opsEditor.login('ops');
        const day = { startDate: '2026-11-03', endDate: '2026-11-03', categoryId: 'C-EVENT' };
        const secret = await opsEditor('POST', '/api/events', { ...day, title: 'פנימי', unitId: ops.id, internal: true });
        await opsEditor('POST', '/api/events', { ...day, title: 'רגיל', unitId: ops.id });
        assert.equal(secret.internal, true);
        // An event of a layer is never internal.
        const layer = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
        assert.equal((await admin('POST', '/api/events', { ...day, title: 'ביקור', layerId: layer.id, internal: true })).internal, false);

        const titles = async (api: any, query = '') =>
          (await api('GET', `/api/events?from=2026-11-01&to=2026-11-30${query}`)).map((event: any) => event.title).sort();
        const login = async (username: string) => {
          const visitor = site.visitor();
          await visitor.login(username);
          return visitor;
        };

        // Its own unit and the units beneath see it.
        assert.deepEqual(await titles(opsEditor.reopen()), ['ביקור', 'פנימי', 'רגיל']);
        assert.deepEqual(await titles(await login('team')), ['ביקור', 'פנימי', 'רגיל']);
        // Anyone else - another unit, a visitor, an administrator - only when asking for it.
        const hrEditor = await login('hr-editor');
        assert.deepEqual(await titles(hrEditor), ['ביקור', 'רגיל']);
        assert.deepEqual(await titles(site.visitor()), ['ביקור', 'רגיל']);
        assert.deepEqual(await titles(admin), ['ביקור', 'רגיל']);
        assert.deepEqual(await titles(site.visitor(), '&internal=1'), ['ביקור', 'פנימי', 'רגיל']);

        // Recent changes follow the same rule.
        const changed = async (api: any, query = '') =>
          (await api('GET', `/api/changes${query}`)).map((change: any) => change.title).sort();
        assert.ok(!(await changed(site.visitor())).includes('פנימי'));
        assert.ok((await changed(site.visitor(), '?internal=1')).includes('פנימי'));
        assert.ok((await changed(await login('team'))).includes('פנימי'));

        // Turned off again: everyone sees it.
        await opsEditor('PUT', `/api/events/${secret.id}`, { ...secret, internal: false });
        assert.deepEqual(await titles(site.visitor()), ['ביקור', 'פנימי', 'רגיל']);
      } finally {
        await site.close();
      }
    });

    test('the change log keeps full names; full names are not repeated and follow a rename', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const user = await admin('POST', '/api/users', { username: 'ops', fullName: 'דנה כהן', password: PASSWORD, role: EDITOR, unitId: ops.id });
        await assert.rejects(
          admin('POST', '/api/users', { username: 'ops2', fullName: ' דנה כהן ', password: PASSWORD, role: EDITOR, unitId: ops.id }),
          refused(400),
        );
        const editor = site.visitor();
        await editor.login('ops');
        await editor('POST', '/api/events', {
          title: 'תרגיל', startDate: '2026-11-03', endDate: '2026-11-03', unitId: ops.id, categoryId: 'C-EVENT',
        });
        const nameIn = async () => (await site.visitor()('GET', '/api/changes')).find((change: any) => change.title === 'תרגיל').userName;
        assert.equal(await nameIn(), 'דנה כהן');

        await admin('PUT', `/api/users/${user.id}`, { fullName: 'דנה לוי' });
        assert.equal(await nameIn(), 'דנה לוי');
        // Deleted, the full name stays.
        await admin('DELETE', `/api/users/${user.id}`);
        assert.equal(await nameIn(), 'דנה לוי');
      } finally {
        await site.close();
      }
    });
  });
}

describe('internal by default', () => {
  test('a new event of a unit on the third level or deeper starts out internal', async () => {
    const { internalByDefault } = await import('../client/src/units.ts');
    const unit = (id: string, parentId: string) => [id, { id, name: id, parentId, color: '#000000', order: 1, icon: '' }] as const;
    const units = new Map([unit('root', ''), unit('wing', 'root'), unit('region', 'wing'), unit('team', 'region')]);
    assert.deepEqual(['root', 'wing', 'region', 'team'].map((id) => internalByDefault(units as any, id)), [false, false, true, true]);
  });
});
