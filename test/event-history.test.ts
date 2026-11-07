// SharePoint version only: an event's history in its details window ("היסטוריה") - the change log
// entries of the event (GET /api/events/:id/history), newest first, of the last 90 days, shown to
// whoever sees the event (the internal rule of recent changes), and the lines that show them
// (client/src/eventHistory.ts).
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { LEGACY_FILE, SETTINGS_FILE } from '../client/src/files/database.ts';
import { historyLine, historyMoved, historyStamp } from '../client/src/eventHistory.ts';
import type { Change } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD } from './sites.ts';

const DAY = 24 * 60 * 60 * 1000;
const ago = (days: number) => new Date(Date.now() - days * DAY).toISOString();
const day = { startDate: '2026-11-10', endDate: '2026-11-10', categoryId: 'C-EVENT' };

/** The events file in the folder that holds the event's change log entries. */
async function fileWith(dataDir: string, eventId: string) {
  for (const name of await fs.readdir(dataDir)) {
    if (!name.startsWith('calendar-events-')) continue;
    const content = JSON.parse(await fs.readFile(path.join(dataDir, name), 'utf8'));
    if (content.changes?.some((change: Change) => change.eventId === eventId)) return { name, content };
  }
  throw new Error(`no file holds ${eventId}`);
}

function entry(fields: Partial<Change>): Change {
  return {
    time: ago(1), user: 'ops', userName: 'עורך מבצעים', action: 'עדכון', eventId: '', title: '', unitId: '', layerId: '',
    startDate: '2026-11-10', endDate: '2026-11-10', changed: [], previousDates: null, internal: false, exists: true,
    ...fields,
  };
}

describe('event history - the route', () => {
  test('only the event\'s own entries, newest first; a deleted and restored event shows both; moves and fields kept', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
      const editor = site.visitor();
      await editor.login('ops');
      const event = await editor('POST', '/api/events', { ...day, title: 'תרגיל', unitId: ops.id });
      await editor('POST', '/api/events', { ...day, title: 'אחר', unitId: ops.id });
      const moved = await editor('PUT', `/api/events/${event.id}`, { ...event, location: 'חדר 3', startDate: '2026-11-12', endDate: '2026-11-13' });
      await editor('DELETE', `/api/events/${event.id}`);
      await editor('POST', `/api/deleted/${event.id}/restore`);
      assert.equal(moved.version, 2);

      const history = await site.visitor()('GET', `/api/events/${event.id}/history`);
      assert.deepEqual(history.map((change: Change) => change.action), ['שחזור', 'מחיקה', 'עדכון', 'יצירה']);
      assert.ok(history.every((change: Change) => change.eventId === event.id && change.userName === 'עורך מבצעים'));
      const update = history[2];
      assert.ok(update.changed.includes('מיקום'));
      assert.deepEqual(update.previousDates, { startDate: '2026-11-10', endDate: '2026-11-10' });
      assert.ok(history.every((change: Change, i: number) => i === 0 || history[i - 1].time >= change.time));
      // An id nobody has: nothing.
      assert.deepEqual(await site.visitor()('GET', '/api/events/E-NONE/history'), []);
    } finally {
      await site.close();
    }
  });

  test('90 days back, even when older entries are still in the file (trimmed only on a save); old approvals split, names filled', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
      const event = await admin('POST', '/api/events', { ...day, title: 'תרגיל', unitId: ops.id });
      const { name, content } = await fileWith(site.dataDir!, event.id);
      const about = { eventId: event.id, title: 'תרגיל', unitId: ops.id };
      content.changes.unshift(
        entry({ ...about, time: ago(100), changed: ['כותרת'] }),
        entry({ ...about, time: ago(80), changed: ['מיקום'] }),
        // Written before the approver and who asked were kept apart, and before full names were kept.
        entry({ ...about, time: ago(10), user: 'admin (אישור בקשה של ops)', userName: '', changed: ['סטטוס'] }),
      );
      await fs.writeFile(path.join(site.dataDir!, name), JSON.stringify(content));

      const history = await site.visitor()('GET', `/api/events/${event.id}/history`);
      assert.deepEqual(history.map((change: Change) => change.changed[0] ?? change.action), ['יצירה', 'סטטוס', 'מיקום']);
      const approval = history[1];
      assert.equal(approval.user, 'admin');
      assert.equal(approval.userName, 'מנהל');
      assert.equal(approval.approvedFor, 'ops');
      assert.equal(approval.approvedForName, 'עורך מבצעים');
    } finally {
      await site.close();
    }
  });

  test('an approved request shows the approver and who asked', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך מבצעים', password: PASSWORD, role: EDITOR, unitId: ops.id });
      const event = await admin('POST', '/api/events', { ...day, title: 'נעול', unitId: ops.id, locked: true });
      const editor = site.visitor();
      await editor.login('ops');
      const request = await editor('POST', '/api/requests', { subject: 'מופע', action: 'עדכון', targetId: event.id, changes: { ...event, location: 'אולם' }, note: '' });
      await admin('POST', `/api/requests/${request.id}/approve`);
      const [latest] = await site.visitor()('GET', `/api/events/${event.id}/history`);
      assert.equal(latest.action, 'עדכון');
      assert.equal(latest.user, 'admin');
      assert.equal(latest.approvedFor, 'ops');
      assert.equal(latest.approvedForName, 'עורך מבצעים');
      assert.match(historyLine(latest), /^\d\d\/\d\d \d\d:\d\d – מנהל \(אישור בקשה של עורך מבצעים\) – עדכון – שונו: מיקום$/);
    } finally {
      await site.close();
    }
  });

  test('an internal event\'s history is shown as the event is: its unit and beneath, or whoever asks for internal events', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      const users = [['ops', ops.id], ['team', team.id], ['hr-editor', hr.id], ['top', 'U-ROOT']];
      for (const [username, unitId] of users) {
        await admin('POST', '/api/users', { username, fullName: `משתמש ${username}`, password: PASSWORD, role: EDITOR, unitId });
      }
      const login = async (username: string) => {
        const visitor = site.visitor();
        await visitor.login(username);
        return visitor;
      };
      const opsEditor = await login('ops');
      const secret = await opsEditor('POST', '/api/events', { ...day, title: 'פנימי', unitId: ops.id, internal: true });
      const open = await opsEditor('POST', '/api/events', { ...day, title: 'רגיל', unitId: ops.id });
      const count = async (api: any, id: string, query = '') => (await api('GET', `/api/events/${id}/history${query}`)).length;

      // Its own unit, and the unit beneath.
      assert.equal(await count(opsEditor.reopen(), secret.id), 1);
      assert.equal(await count(await login('team'), secret.id), 1);
      // A unit above, a unit in another branch, an administrator, a visitor not logged in: only when asking for internal events.
      for (const api of [await login('top'), await login('hr-editor'), admin.reopen(), site.visitor()]) {
        assert.equal(await count(api, secret.id), 0);
        assert.equal(await count(api, secret.id, '?internal=1'), 1);
        assert.equal(await count(api, open.id), 1);
      }
      // Turned off: everyone sees it, its earlier entries too (as the event is now).
      await opsEditor('PUT', `/api/events/${secret.id}`, { ...secret, internal: false });
      assert.equal(await count(site.visitor(), secret.id), 2);
    } finally {
      await site.close();
    }
  });

  test('a folder still in the single data file of an earlier version shows the history too', async () => {
    const site = await folderSite();
    try {
      const dir = site.dataDir!;
      const settings = JSON.parse(await fs.readFile(path.join(dir, SETTINGS_FILE), 'utf8'));
      for (const name of await fs.readdir(dir)) await fs.rm(path.join(dir, name));
      const about = { eventId: 'E-OLD', title: 'ישן', unitId: 'U-ROOT' };
      await fs.writeFile(path.join(dir, LEGACY_FILE), JSON.stringify({
        format: 1, revision: 3, writes: [], users: settings.users, units: settings.units, categories: settings.categories,
        events: [{ id: 'E-OLD', title: 'ישן', ...day, startTime: '', endTime: '', unitId: 'U-ROOT', layerId: '', location: '', description: '', status: 'מתוכנן', showInGraph: false, version: 2 }],
        changes: [
          entry({ ...about, time: ago(120), action: 'יצירה' }),
          entry({ ...about, time: ago(3), user: 'admin', userName: 'מנהל', changed: ['מיקום'] }),
        ],
        backups: [], settings: {},
      }));
      const history = await site.visitor()('GET', '/api/events/E-OLD/history');
      assert.deepEqual(history.map((change: Change) => change.action), ['עדכון']);
    } finally {
      await site.close();
    }
  });
});

describe('event history - the lines', () => {
  const now = Date.parse('2026-11-12T12:00:00Z');
  test('when, who, the action and the fields; the year only when not this year; Israel time', () => {
    const update = entry({ time: '2026-11-12T12:30:00Z', userName: 'דנה כהן', changed: ['מיקום', 'שעת התחלה'] });
    assert.equal(historyLine(update, now), '12/11 14:30 – דנה כהן – עדכון – שונו: מיקום, שעת התחלה');
    assert.equal(historyStamp('2025-12-31T22:30:00Z', now), '01/01 00:30');
    assert.equal(historyStamp('2025-12-31T21:30:00Z', now), '31/12/2025 23:30');
  });

  test('an edit with no listed fields is just "עדכון"; no full name falls back to the username', () => {
    assert.equal(historyLine(entry({ time: '2026-11-12T08:05:00Z', userName: '', user: 'dana' }), now), '12/11 10:05 – dana – עדכון');
  });

  test('a move gets its own line with the dates before; otherwise none', () => {
    assert.equal(historyMoved(entry({ previousDates: { startDate: '2026-11-10', endDate: '2026-11-12' } })), 'התאריך הקודם: 10/11/2026 – 12/11/2026');
    assert.equal(historyMoved(entry({ previousDates: { startDate: '2026-11-10', endDate: '2026-11-10' } })), 'התאריך הקודם: 10/11/2026');
    assert.equal(historyMoved(entry({})), '');
  });
});
