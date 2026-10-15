// The filters start with everything ticked: what is unticked is hidden. Both versions of the site.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { SITES } from './sites.ts';

for (const [name, open] of SITES) {
  describe(`filters (${name})`, () => {
    test('unticked units, categories, statuses and layers are hidden; links that choose still work', async () => {
      const site = await open();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
        const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
        const outside = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
        const day = { startDate: '2026-11-03', endDate: '2026-11-03' };
        await admin('POST', '/api/events', { ...day, title: 'של המבצעים', unitId: ops.id, categoryId: 'C-EVENT' });
        await admin('POST', '/api/events', { ...day, title: 'של הצוות', unitId: team.id, categoryId: 'C-TRAINING' });
        await admin('POST', '/api/events', { ...day, title: 'של משאבי אנוש', unitId: hr.id, categoryId: 'C-EVENT', status: 'בוטל' });
        await admin('POST', '/api/events', { ...day, title: 'ביקור', layerId: outside.id, categoryId: 'C-EVENT' });

        const titles = async (query: string) =>
          (await site.visitor()('GET', `/api/events?from=2026-11-01&to=2026-11-30&${query}`)).map((event: any) => event.title).sort();
        const shows = async (query: string, expected: string[]) => assert.deepEqual(await titles(query), [...expected].sort());

        await shows('', ['ביקור', 'של הצוות', 'של המבצעים', 'של משאבי אנוש']);
        // A hidden unit takes what is beneath it along, unless the filter is exact.
        await shows(`hideUnits=${ops.id}`, ['ביקור', 'של משאבי אנוש']);
        await shows(`hideUnits=${ops.id}&exact=1`, ['ביקור', 'של הצוות', 'של משאבי אנוש']);
        await shows('hideCategories=C-TRAINING', ['ביקור', 'של המבצעים', 'של משאבי אנוש']);
        await shows(`hideStatuses=${encodeURIComponent('בוטל')}`, ['ביקור', 'של הצוות', 'של המבצעים']);
        await shows(`hideLayers=${outside.id}`, ['של הצוות', 'של המבצעים', 'של משאבי אנוש']);
        // Everything unticked: nothing is shown.
        await shows(`hideUnits=U-ROOT&hideLayers=${outside.id}`, []);
        // A link from before still chooses what to show.
        await shows(`units=${ops.id}`, ['ביקור', 'של הצוות', 'של המבצעים']);
      } finally {
        await site.close();
      }
    });
  });
}
