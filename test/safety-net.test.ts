// A safety net for code cleanup, against the SharePoint version only (the folder site of
// sites.ts). It locks today's behaviour: the routes of Backend.handle() that no other test calls,
// and the exact text of the files a few sample actions save. Ids are made predictable and times,
// save marks and password hashes are blanked, so that only real changes to the saved text fail.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { afterEach, beforeEach, describe, mock, test } from 'node:test';
import { VERSION } from '../client/src/version.ts';
import { EDITOR, folderSite, PASSWORD, refused, type Site } from './sites.ts';

// Ids come from crypto.randomUUID; here they count up instead: 00000000-0000-4000-8000-000000000001...
beforeEach(() => {
  let counter = 0;
  mock.method(crypto, 'randomUUID', () => `00000000-0000-4000-8000-${String(++counter).padStart(12, '0')}`);
});
afterEach(() => mock.restoreAll());

/** Every file in the library folder, by name, with what changes from run to run blanked. */
async function savedFiles(site: Site) {
  const files: Record<string, string> = {};
  for (const name of (await fs.readdir(site.dataDir!)).sort()) {
    const text = await fs.readFile(path.join(site.dataDir!, name), 'utf8');
    files[name.replace(/^calendar-backup-\d{4}-\d{2}-\d{2}\.txt$/, 'calendar-backup-<date>.txt')] = text
      .replace(/\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}Z/g, '<time>')
      .replace(/\$2[aby]\$\d{2}\$[./A-Za-z0-9]{53}/g, '<hash>')
      .replace(/"writes":\[[^\]]*\]/g, (writes) => writes.replace(/"[0-9a-z]+-[0-9a-z]+"/g, '"<mark>"'));
  }
  return files;
}

const id = (prefix: string, n: number) => `${prefix}-00000000-0000-4000-8000-${String(n).padStart(12, '0')}`;

describe('safety net (no server)', () => {
  describe('routes no other test calls', () => {
    test('GET /api/sharepoint says there is no folder panel', async () => {
      const site = await folderSite();
      try {
        assert.deepEqual(await site.visitor()('GET', '/api/sharepoint'), { folder: null });
        assert.deepEqual(await site.admin('GET', '/api/sharepoint'), { folder: null });
      } finally {
        await site.close();
      }
    });

    test('PUT /api/layers/:id saves a layer and answers with it', async () => {
      const site = await folderSite();
      try {
        // Colours of the fixed list (see palette.ts).
        const layer = await site.admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#46b6e3', kind: 'מופעים' });
        const saved = await site.admin('PUT', `/api/layers/${layer.id}`, { name: 'גורם אחר', color: '#7b8a3e' });
        assert.deepEqual(Object.keys(saved).sort(), ['color', 'editors', 'icon', 'id', 'kind', 'name', 'order']);
        assert.deepEqual(saved, { ...layer, name: 'גורם אחר', color: '#7b8a3e' });
        assert.deepEqual(await site.visitor()('GET', '/api/layers'), [saved]);
        // A layer that is not there, and a visitor who is not an administrator.
        await assert.rejects(site.admin('PUT', '/api/layers/L-none', { name: 'x' }), refused(404));
        await assert.rejects(site.visitor()('PUT', `/api/layers/${layer.id}`, { name: 'x' }), refused(401));
      } finally {
        await site.close();
      }
    });

    test('an address that is not a route is answered 404', async () => {
      const site = await folderSite();
      try {
        await assert.rejects(site.admin('GET', '/api/nothing-here'), refused(404));
        await assert.rejects(site.admin('PATCH', '/api/events'), refused(404));
      } finally {
        await site.close();
      }
    });
  });

  describe('saved file text', () => {
    test('first run: setup alone', async () => {
      const site = await folderSite();
      try {
        assert.deepEqual(await savedFiles(site), {
          'calendar-probe.txt': 'second',
          'calendar-settings.txt': `{"users":[{"id":"${id('USR', 1)}","username":"admin","fullName":"מנהל","passwordHash":"<hash>","role":"מנהל מערכת","unitId":"","active":true}],"units":[{"id":"U-ROOT","name":"הארגון","parentId":"","color":"#7a38bf","order":1,"icon":"","internalDefault":false}],"categories":[{"id":"C-EVENT","name":"אירוע","color":"#1f6feb","edgesOnly":false,"colorsDay":false},{"id":"C-TRAINING","name":"הכשרה","color":"#2da44e","edgesOnly":true,"colorsDay":false},{"id":"C-MEETING","name":"ישיבה","color":"#bf8700","edgesOnly":false,"colorsDay":false},{"id":"C-HOLIDAY","name":"חג/מועד","color":"#d4a72c","edgesOnly":false,"colorsDay":true}],"statuses":[{"id":"S-PLANNED","name":"מתוכנן","strike":false,"order":1},{"id":"S-APPROVED","name":"מאושר","strike":false,"order":2},{"id":"S-DONE","name":"בוצע","strike":false,"order":3},{"id":"S-CANCELLED","name":"בוטל","strike":true,"order":4}],"layers":[],"settings":{"pinTopUnits":false,"siteName":"","siteLogo":""},"backups":[],"eventFiles":["calendar-events-U-ROOT.txt","calendar-layers.txt"],"format":2,"siteVersion":"${VERSION}","revision":1,"writes":["<mark>"]}`,
        });
      } finally {
        await site.close();
      }
    });

    test('units, users, categories, statuses, layers, settings and events', async () => {
      const site = await folderSite();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#2da44e' });
        await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
        const category = await admin('POST', '/api/categories', { name: 'סדנה', color: '#8250df' });
        await admin('POST', '/api/statuses', { name: 'נדחה', strike: true });
        const layer = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
        await admin('PUT', '/api/settings', { siteName: 'לוח המטה', pinTopUnits: true });
        await admin('POST', '/api/events', {
          title: 'תרגיל', startDate: '2027-01-10', endDate: '2027-01-12', unitId: team.id, categoryId: category.id,
          location: 'בסיס', description: 'תיאור', blockedUnits: [team.id],
        });
        await admin('POST', '/api/events', { title: 'כנס', startDate: '2027-02-01', endDate: '2027-02-01', unitId: 'U-ROOT', categoryId: 'C-MEETING', startTime: '09:00', endTime: '10:00' });
        await admin('POST', '/api/events', { title: 'ביקור', startDate: '2027-03-05', endDate: '2027-03-05', layerId: layer.id, categoryId: 'C-EVENT' });
        const files = await savedFiles(site);
        assert.deepEqual(Object.keys(files), [
          'calendar-backup-<date>.txt', `calendar-events-${ops.id}.txt`, 'calendar-events-U-ROOT.txt', 'calendar-layers.txt', 'calendar-probe.txt', 'calendar-settings.txt',
        ]);
        assert.deepEqual(files, EXPECTED_FULL());
      } finally {
        await site.close();
      }
    });

    test('an update, a deletion and an editor request', async () => {
      const site = await folderSite();
      try {
        const { admin } = site;
        const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
        await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
        const first = await admin('POST', '/api/events', { title: 'תרגיל', startDate: '2027-01-10', endDate: '2027-01-12', unitId: ops.id, categoryId: 'C-EVENT' });
        const second = await admin('POST', '/api/events', { title: 'כנס', startDate: '2027-02-01', endDate: '2027-02-01', unitId: ops.id, categoryId: 'C-EVENT' });
        const locked = await admin('POST', '/api/events', { title: 'נעול', startDate: '2027-04-01', endDate: '2027-04-01', unitId: ops.id, categoryId: 'C-EVENT', locked: true });
        await admin('PUT', `/api/events/${first.id}`, { ...first, title: 'תרגיל גדול', startDate: '2027-01-11', endDate: '2027-01-13' });
        await admin('DELETE', `/api/events/${second.id}`);
        const editor = site.visitor();
        await editor.login('ops');
        await editor('POST', '/api/requests', { targetId: locked.id, action: 'עדכון', changes: { title: 'נעול אחר' } });
        assert.deepEqual(await savedFiles(site), EXPECTED_CHANGES());
      } finally {
        await site.close();
      }
    });
  });
});

// The expected texts, as the files are saved today.
const EXPECTED_FULL = (): Record<string, string> => ({
  'calendar-backup-<date>.txt': `{"format":2,"revision":1,"writes":["<mark>"],"events":[],"units":[{"id":"U-ROOT","name":"הארגון","parentId":"","color":"#7a38bf","order":1,"icon":"","internalDefault":false}],"categories":[{"id":"C-EVENT","name":"אירוע","color":"#1f6feb","edgesOnly":false,"colorsDay":false},{"id":"C-TRAINING","name":"הכשרה","color":"#2da44e","edgesOnly":true,"colorsDay":false},{"id":"C-MEETING","name":"ישיבה","color":"#bf8700","edgesOnly":false,"colorsDay":false},{"id":"C-HOLIDAY","name":"חג/מועד","color":"#d4a72c","edgesOnly":false,"colorsDay":true}],"users":[{"id":"${id('USR', 1)}","username":"admin","fullName":"מנהל","passwordHash":"<hash>","role":"מנהל מערכת","unitId":"","active":true}],"changes":[],"backups":[],"settings":{"pinTopUnits":false,"siteName":"","siteLogo":""},"statuses":[{"id":"S-PLANNED","name":"מתוכנן","strike":false,"order":1},{"id":"S-APPROVED","name":"מאושר","strike":false,"order":2},{"id":"S-DONE","name":"בוצע","strike":false,"order":3},{"id":"S-CANCELLED","name":"בוטל","strike":true,"order":4}],"layers":[],"requests":[],"deleted":[]}`,
  [`calendar-events-${id('U', 2)}.txt`]: `{"events":[{"startTime":"","endTime":"","location":"בסיס","description":"תיאור","layerId":"","status":"מתוכנן","title":"תרגיל","startDate":"2027-01-10","endDate":"2027-01-12","unitId":"${id('U', 3)}","categoryId":"${id('C', 5)}","id":"${id('E', 8)}","createdBy":"admin","createdAt":"<time>","updatedBy":"admin","updatedAt":"<time>","version":1,"showInGraph":true,"locked":false,"internal":false,"links":[],"blockedUnits":"${id('U', 3)}"}],"changes":[{"time":"<time>","user":"admin","userName":"מנהל","action":"יצירה","eventId":"${id('E', 8)}","title":"תרגיל","unitId":"${id('U', 3)}","layerId":"","startDate":"2027-01-10","endDate":"2027-01-12","changed":[],"previousDates":null,"internal":false,"exists":true}],"requests":[],"deleted":[],"format":2,"siteVersion":"${VERSION}","revision":1,"writes":["<mark>"]}`,
  'calendar-events-U-ROOT.txt': `{"events":[{"startTime":"09:00","endTime":"10:00","location":"","description":"","layerId":"","status":"מתוכנן","title":"כנס","startDate":"2027-02-01","endDate":"2027-02-01","unitId":"U-ROOT","categoryId":"C-MEETING","id":"${id('E', 9)}","createdBy":"admin","createdAt":"<time>","updatedBy":"admin","updatedAt":"<time>","version":1,"showInGraph":false,"locked":false,"internal":false,"links":[],"blockedUnits":""}],"changes":[{"time":"<time>","user":"admin","userName":"מנהל","action":"יצירה","eventId":"${id('E', 9)}","title":"כנס","unitId":"U-ROOT","layerId":"","startDate":"2027-02-01","endDate":"2027-02-01","changed":[],"previousDates":null,"internal":false,"exists":true}],"requests":[],"deleted":[],"format":2,"siteVersion":"${VERSION}","revision":1,"writes":["<mark>"]}`,
  'calendar-layers.txt': `{"events":[{"startTime":"","endTime":"","location":"","description":"","layerId":"${id('L', 7)}","status":"מתוכנן","title":"ביקור","startDate":"2027-03-05","endDate":"2027-03-05","categoryId":"C-EVENT","id":"${id('E', 10)}","createdBy":"admin","createdAt":"<time>","updatedBy":"admin","updatedAt":"<time>","version":1,"showInGraph":false,"locked":false,"internal":false,"links":[],"blockedUnits":"","unitId":""}],"changes":[{"time":"<time>","user":"admin","userName":"מנהל","action":"יצירה","eventId":"${id('E', 10)}","title":"ביקור","unitId":"","layerId":"${id('L', 7)}","startDate":"2027-03-05","endDate":"2027-03-05","changed":[],"previousDates":null,"internal":false,"exists":true}],"requests":[],"deleted":[],"format":2,"siteVersion":"${VERSION}","revision":1,"writes":["<mark>"]}`,
  'calendar-probe.txt': `second`,
  'calendar-settings.txt': `{"users":[{"id":"${id('USR', 1)}","username":"admin","fullName":"מנהל","passwordHash":"<hash>","role":"מנהל מערכת","unitId":"","active":true},{"id":"${id('USR', 4)}","username":"ops","fullName":"עורך מבצעים","passwordHash":"<hash>","role":"עורך מסגרת","unitId":"${id('U', 2)}","active":true,"mustChangePassword":false}],"units":[{"id":"U-ROOT","name":"הארגון","parentId":"","color":"#7a38bf","order":1,"icon":"","internalDefault":false},{"id":"${id('U', 2)}","name":"מבצעים","parentId":"U-ROOT","color":"#d1ccf0","order":1,"icon":"","internalDefault":true,"shade":0},{"id":"${id('U', 3)}","name":"צוות","parentId":"${id('U', 2)}","color":"#d1ccf0","order":1,"icon":"","internalDefault":true}],"categories":[{"id":"C-EVENT","name":"אירוע","color":"#1f6feb","edgesOnly":false,"colorsDay":false},{"id":"C-TRAINING","name":"הכשרה","color":"#2da44e","edgesOnly":true,"colorsDay":false},{"id":"C-MEETING","name":"ישיבה","color":"#bf8700","edgesOnly":false,"colorsDay":false},{"id":"C-HOLIDAY","name":"חג/מועד","color":"#d4a72c","edgesOnly":false,"colorsDay":true},{"id":"${id('C', 5)}","name":"סדנה","color":"#8250df","edgesOnly":false,"colorsDay":false}],"statuses":[{"id":"S-PLANNED","name":"מתוכנן","strike":false,"order":1},{"id":"S-APPROVED","name":"מאושר","strike":false,"order":2},{"id":"S-DONE","name":"בוצע","strike":false,"order":3},{"id":"S-CANCELLED","name":"בוטל","strike":true,"order":4},{"id":"${id('S', 6)}","name":"נדחה","strike":true,"order":5}],"layers":[{"id":"${id('L', 7)}","name":"גורם חיצוני","color":"#b51c79","kind":"מופעים","editors":"","order":1,"icon":""}],"settings":{"pinTopUnits":true,"siteName":"לוח המטה","siteLogo":""},"backups":[],"eventFiles":["calendar-events-${id('U', 2)}.txt","calendar-events-U-ROOT.txt","calendar-layers.txt"],"format":2,"siteVersion":"${VERSION}","revision":8,"writes":["<mark>","<mark>","<mark>","<mark>","<mark>","<mark>","<mark>","<mark>"]}`,
});

const EXPECTED_CHANGES = (): Record<string, string> => ({
  'calendar-backup-<date>.txt': `{"format":2,"revision":1,"writes":["<mark>"],"events":[],"units":[{"id":"U-ROOT","name":"הארגון","parentId":"","color":"#7a38bf","order":1,"icon":"","internalDefault":false}],"categories":[{"id":"C-EVENT","name":"אירוע","color":"#1f6feb","edgesOnly":false,"colorsDay":false},{"id":"C-TRAINING","name":"הכשרה","color":"#2da44e","edgesOnly":true,"colorsDay":false},{"id":"C-MEETING","name":"ישיבה","color":"#bf8700","edgesOnly":false,"colorsDay":false},{"id":"C-HOLIDAY","name":"חג/מועד","color":"#d4a72c","edgesOnly":false,"colorsDay":true}],"users":[{"id":"${id('USR', 1)}","username":"admin","fullName":"מנהל","passwordHash":"<hash>","role":"מנהל מערכת","unitId":"","active":true}],"changes":[],"backups":[],"settings":{"pinTopUnits":false,"siteName":"","siteLogo":""},"statuses":[{"id":"S-PLANNED","name":"מתוכנן","strike":false,"order":1},{"id":"S-APPROVED","name":"מאושר","strike":false,"order":2},{"id":"S-DONE","name":"בוצע","strike":false,"order":3},{"id":"S-CANCELLED","name":"בוטל","strike":true,"order":4}],"layers":[],"requests":[],"deleted":[]}`,
  'calendar-events-U-ROOT.txt': `{"events":[{"startTime":"","endTime":"","location":"","description":"","layerId":"","status":"מתוכנן","title":"תרגיל גדול","startDate":"2027-01-11","endDate":"2027-01-13","unitId":"${id('U', 2)}","categoryId":"C-EVENT","id":"${id('E', 4)}","createdBy":"admin","createdAt":"<time>","updatedBy":"admin","updatedAt":"<time>","version":2,"showInGraph":true,"locked":false,"internal":false,"links":[],"blockedUnits":""},{"startTime":"","endTime":"","location":"","description":"","layerId":"","status":"מתוכנן","title":"נעול","startDate":"2027-04-01","endDate":"2027-04-01","unitId":"${id('U', 2)}","categoryId":"C-EVENT","id":"${id('E', 6)}","createdBy":"admin","createdAt":"<time>","updatedBy":"admin","updatedAt":"<time>","version":1,"showInGraph":false,"locked":true,"internal":false,"links":[],"blockedUnits":""}],"changes":[{"time":"<time>","user":"admin","userName":"מנהל","action":"יצירה","eventId":"${id('E', 4)}","title":"תרגיל","unitId":"${id('U', 2)}","layerId":"","startDate":"2027-01-10","endDate":"2027-01-12","changed":[],"previousDates":null,"internal":false,"exists":true},{"time":"<time>","user":"admin","userName":"מנהל","action":"יצירה","eventId":"${id('E', 5)}","title":"כנס","unitId":"${id('U', 2)}","layerId":"","startDate":"2027-02-01","endDate":"2027-02-01","changed":[],"previousDates":null,"internal":false,"exists":true},{"time":"<time>","user":"admin","userName":"מנהל","action":"יצירה","eventId":"${id('E', 6)}","title":"נעול","unitId":"${id('U', 2)}","layerId":"","startDate":"2027-04-01","endDate":"2027-04-01","changed":[],"previousDates":null,"internal":false,"exists":true},{"time":"<time>","user":"admin","userName":"מנהל","action":"עדכון","eventId":"${id('E', 4)}","title":"תרגיל גדול","unitId":"${id('U', 2)}","layerId":"","startDate":"2027-01-11","endDate":"2027-01-13","changed":["כותרת","תאריך התחלה","תאריך סיום"],"previousDates":{"startDate":"2027-01-10","endDate":"2027-01-12"},"internal":false,"exists":true},{"time":"<time>","user":"admin","userName":"מנהל","action":"מחיקה","eventId":"${id('E', 5)}","title":"כנס","unitId":"${id('U', 2)}","layerId":"","startDate":"2027-02-01","endDate":"2027-02-01","changed":[],"previousDates":null,"internal":false,"exists":true}],"requests":[{"id":"${id('R', 7)}","subject":"מופע","toUnit":"","blockers":"","blockedBy":"","targetId":"${id('E', 6)}","action":"עדכון","changes":{"title":"נעול אחר"},"before":{"title":"נעול"},"baseVersion":1,"title":"נעול","unitId":"${id('U', 2)}","layerId":"","startDate":"2027-04-01","endDate":"2027-04-01","note":"","user":"ops","userName":"עורך מבצעים","time":"<time>","status":"ממתינה","decidedBy":"","decidedAt":"","reason":""}],"deleted":[{"event":{"startTime":"","endTime":"","location":"","description":"","layerId":"","status":"מתוכנן","title":"כנס","startDate":"2027-02-01","endDate":"2027-02-01","unitId":"${id('U', 2)}","categoryId":"C-EVENT","id":"${id('E', 5)}","createdBy":"admin","createdAt":"<time>","updatedBy":"admin","updatedAt":"<time>","version":1,"showInGraph":false,"locked":false,"internal":false,"links":[],"blockedUnits":""},"deletedBy":"admin","deletedAt":"<time>"}],"format":2,"siteVersion":"${VERSION}","revision":6,"writes":["<mark>","<mark>","<mark>","<mark>","<mark>","<mark>"]}`,
  'calendar-probe.txt': `second`,
  'calendar-settings.txt': `{"users":[{"id":"${id('USR', 1)}","username":"admin","fullName":"מנהל","passwordHash":"<hash>","role":"מנהל מערכת","unitId":"","active":true},{"id":"${id('USR', 3)}","username":"ops","fullName":"עורך מבצעים","passwordHash":"<hash>","role":"עורך מסגרת","unitId":"${id('U', 2)}","active":true,"mustChangePassword":false,"lastLoginAt":"<time>"}],"units":[{"id":"U-ROOT","name":"הארגון","parentId":"","color":"#7a38bf","order":1,"icon":"","internalDefault":false},{"id":"${id('U', 2)}","name":"מבצעים","parentId":"U-ROOT","color":"#d1ccf0","order":1,"icon":"","internalDefault":true,"shade":0}],"categories":[{"id":"C-EVENT","name":"אירוע","color":"#1f6feb","edgesOnly":false,"colorsDay":false},{"id":"C-TRAINING","name":"הכשרה","color":"#2da44e","edgesOnly":true,"colorsDay":false},{"id":"C-MEETING","name":"ישיבה","color":"#bf8700","edgesOnly":false,"colorsDay":false},{"id":"C-HOLIDAY","name":"חג/מועד","color":"#d4a72c","edgesOnly":false,"colorsDay":true}],"statuses":[{"id":"S-PLANNED","name":"מתוכנן","strike":false,"order":1},{"id":"S-APPROVED","name":"מאושר","strike":false,"order":2},{"id":"S-DONE","name":"בוצע","strike":false,"order":3},{"id":"S-CANCELLED","name":"בוטל","strike":true,"order":4}],"layers":[],"settings":{"pinTopUnits":false,"siteName":"","siteLogo":""},"backups":[],"eventFiles":["calendar-events-U-ROOT.txt","calendar-layers.txt"],"format":2,"siteVersion":"${VERSION}","revision":4,"writes":["<mark>","<mark>","<mark>","<mark>"]}`,
});
