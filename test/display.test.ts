// The site's name and logo, set by an administrator, in both versions of the site.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { EDITOR, PASSWORD, refused, SITES } from './sites.ts';

const LOGO = `data:image/png;base64,${Buffer.from('shaped like a picture').toString('base64')}`;

for (const [name, open] of SITES) {
  describe(`site name and logo (${name})`, () => {
    test('an administrator names the site and gives it a logo; everyone sees them', async () => {
      const site = await open();
      try {
        const { admin } = site;
        // A new visitor each time: in the version without a server a browser reuses what it read for a few seconds.
        // The server version still answers its own `pinTopUnits` (no longer used by the page); left aside here.
        const settings = async () => {
          const { pinTopUnits: _retired, ...rest } = await site.visitor()('GET', '/api/settings');
          return rest;
        };
        assert.deepEqual(await settings(), { siteName: '', siteLogo: '' });

        await admin('PUT', '/api/settings', { siteName: '  לוח המטה  ', siteLogo: LOGO });
        assert.deepEqual(await settings(), { siteName: 'לוח המטה', siteLogo: LOGO });
        // Changing one setting leaves the others.
        await admin('PUT', '/api/settings', { siteLogo: '' });
        assert.equal((await settings()).siteName, 'לוח המטה');
        await admin('PUT', '/api/settings', { siteLogo: LOGO });
        assert.equal((await settings()).siteName, 'לוח המטה');

        await assert.rejects(admin('PUT', '/api/settings', { siteName: 'א'.repeat(61) }), refused(400));
        await assert.rejects(admin('PUT', '/api/settings', { siteLogo: 'http://example.com/a.png' }), refused(400));
        await admin('PUT', '/api/settings', { siteName: '', siteLogo: '' });
        assert.deepEqual(await settings(), { siteName: '', siteLogo: '' });

        await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', password: PASSWORD, role: EDITOR, unitId: 'U-ROOT' });
        const editor = site.visitor();
        await editor.login('ops');
        await assert.rejects(editor('PUT', '/api/settings', { siteName: 'שלי' }), refused(403));
      } finally {
        await site.close();
      }
    });
  });
}
