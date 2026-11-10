// "Internal by default" as a unit's own setting (SharePoint version only): an administrator ticks
// it per unit; a unit without it (old data, an old backup) reads by the level rule - the second
// level or deeper yes, a top unit no - and is written so by the next save. Editors' requests never
// carry it. A new event's form starts out internal by the unit's setting.
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { decode, emptyData, SETTINGS_FILE } from '../client/src/files/database.ts';
import { internalByDefault, internalByLevel } from '../client/src/units.ts';
import type { Unit } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD, refused } from './sites.ts';

const setting = async (api: any, id: string) => (await api('GET', '/api/units')).find((unit: any) => unit.id === id).internalDefault;

describe('internal by default, per unit (no server)', () => {
  test('a new unit starts by the level rule; the administrator chooses, a save without it keeps it', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      assert.equal(await setting(admin, 'U-ROOT'), false);
      // Not sent: by the level rule where it is placed.
      const top = await admin('POST', '/api/units', { name: 'עליונה', parentId: '' });
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: wing.id });
      assert.deepEqual([top.internalDefault, wing.internalDefault, team.internalDefault], [false, true, true]);
      // Chosen otherwise when created.
      const open = await admin('POST', '/api/units', { name: 'פתוחה', parentId: wing.id, internalDefault: false });
      const closedTop = await admin('POST', '/api/units', { name: 'סגורה', parentId: '', internalDefault: true });
      assert.deepEqual([open.internalDefault, closedTop.internalDefault], [false, true]);

      // A save without the field keeps it; with it, changes it.
      assert.equal((await admin('PUT', `/api/units/${open.id}`, { name: 'פתוחה 2' })).internalDefault, false);
      assert.equal((await admin('PUT', `/api/units/${wing.id}`, { internalDefault: false })).internalDefault, false);
      assert.equal(await setting(admin.reopen(), wing.id), false);
      assert.equal(await setting(site.visitor(), wing.id), false);

      // True or false only.
      for (const value of ['yes', 1, null, '']) {
        await assert.rejects(admin('PUT', `/api/units/${team.id}`, { internalDefault: value }), refused(400));
      }
      await assert.rejects(admin('POST', '/api/units', { name: 'שגויה', parentId: 'U-ROOT', internalDefault: 'true' }), refused(400));
      assert.equal(await setting(admin.reopen(), team.id), true);
    } finally {
      await site.close();
    }
  });

  test('a unit that moves to another level keeps its setting', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const top = await admin('POST', '/api/units', { name: 'עליונה', parentId: '' });
      // Down from the top: stays unticked; up to the top: stays ticked.
      assert.equal((await admin('PUT', `/api/units/${top.id}`, { parentId: wing.id })).internalDefault, false);
      assert.equal((await admin('PUT', `/api/units/${wing.id}`, { parentId: '' })).internalDefault, true);
      assert.deepEqual([await setting(admin.reopen(), top.id), await setting(admin.reopen(), wing.id)], [false, true]);
    } finally {
      await site.close();
    }
  });

  test("an editor's requests never carry or change it", async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT', internalDefault: false });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: wing.id, internalDefault: false });
      await admin('POST', '/api/users', { username: 'chief', fullName: 'ראש אגף', password: PASSWORD, role: EDITOR, unitId: wing.id });
      const chief = site.visitor();
      await chief.login('chief');
      const ask = (body: object) => chief('POST', '/api/requests', { subject: 'מסגרת', note: '', ...body });

      // Directly: refused, as any change of units by an editor.
      await assert.rejects(chief('PUT', `/api/units/${team.id}`, { internalDefault: true }), refused(403));
      // Only the setting: nothing to ask for.
      await assert.rejects(ask({ action: 'עדכון', targetId: team.id, changes: { internalDefault: true } }), refused(400));
      // With a rename: the rename is asked for, the setting is not.
      const rename = await ask({ action: 'עדכון', targetId: team.id, changes: { name: 'צוות 2', internalDefault: true } });
      assert.deepEqual(rename.changes, { name: 'צוות 2' });
      await admin('POST', `/api/requests/${rename.id}/approve`);
      assert.equal(await setting(admin.reopen(), team.id), false);
      // Their own unit: only the icon can be asked for.
      await assert.rejects(ask({ action: 'עדכון', targetId: wing.id, changes: { internalDefault: true } }), refused(400));
      assert.equal(await setting(admin.reopen(), wing.id), false);

      // A new unit asked for: the level rule where it is placed, whatever was sent.
      const adding = await ask({ action: 'הוספה', changes: { name: 'חדשה', parentId: wing.id, internalDefault: false } });
      assert.equal('internalDefault' in adding.changes, false);
      await admin('POST', `/api/requests/${adding.id}/approve`);
      const added = (await admin.reopen()('GET', '/api/units')).find((unit: any) => unit.name === 'חדשה');
      assert.equal(added.internalDefault, true);
    } finally {
      await site.close();
    }
  });

  test('an old settings file reads by the level rule, and is written so by the next save', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: wing.id });
      const top = await admin('POST', '/api/units', { name: 'עליונה', parentId: '' });
      // The settings file as an earlier version wrote it: no field on any unit.
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.units = settings.units.map(({ internalDefault, ...rest }: any) => rest);
      const oldText = JSON.stringify(settings);
      await fs.writeFile(file, oldText);

      const fresh = admin.reopen();
      const read = new Map((await fresh('GET', '/api/units')).map((unit: any) => [unit.id, unit.internalDefault]));
      assert.deepEqual(['U-ROOT', wing.id, team.id, top.id].map((id) => read.get(id)), [false, true, true, false]);
      // Reading writes nothing.
      assert.equal(await fs.readFile(file, 'utf8'), oldText);
      // The next save writes it for every unit.
      await fresh('PUT', `/api/units/${top.id}`, { name: 'עליונה 2' });
      const saved = JSON.parse(await fs.readFile(file, 'utf8')).units;
      assert.deepEqual(
        ['U-ROOT', wing.id, team.id, top.id].map((id) => saved.find((unit: any) => unit.id === id).internalDefault),
        [false, true, true, false],
      );
    } finally {
      await site.close();
    }
  });

  test("an editor's event saved on an old settings file leaves that file exactly as it was", async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: wing.id });
      await admin('POST', '/api/users', { username: 'team', fullName: 'עורך צוות', password: PASSWORD, role: EDITOR, unitId: team.id });
      // Logged in first: a login saves its time in the settings file (see recordLogin in auth.ts).
      const loggedIn = site.visitor();
      await loggedIn.login('team');
      // The settings file as an earlier version wrote it: no setting, no shade, free colours.
      const file = path.join(site.dataDir!, SETTINGS_FILE);
      const settings = JSON.parse(await fs.readFile(file, 'utf8'));
      settings.units = settings.units.map(({ internalDefault, shade, ...rest }: any) => (rest.parentId ? { ...rest, color: '#123456' } : rest));
      const oldText = JSON.stringify(settings);
      await fs.writeFile(file, oldText);

      // The page opened again, still logged in, reads the file afresh.
      const editor = loggedIn.reopen();
      const event = await editor('POST', '/api/events', {
        title: 'תרגיל', startDate: '2026-11-03', endDate: '2026-11-03', unitId: team.id, categoryId: 'C-EVENT', internal: true,
      });
      assert.equal(event.internal, true);
      assert.equal(await fs.readFile(file, 'utf8'), oldText);
    } finally {
      await site.close();
    }
  });

  test('an old backup reads by the level rule, and on restore', async () => {
    const backup = {
      ...emptyData(),
      units: [
        { id: 'U-ROOT', name: 'הארגון', parentId: '', color: '#7a38bf', order: 1, icon: '' },
        { id: 'U-WING', name: 'אגף', parentId: 'U-ROOT', color: '#7a38bf', order: 1, icon: '' },
        { id: 'U-KEPT', name: 'נבחרה', parentId: 'U-ROOT', color: '#7a38bf', order: 2, icon: '', internalDefault: false },
      ],
    };
    assert.deepEqual(decode(JSON.stringify(backup)).units.map((unit) => unit.internalDefault), [false, true, false]);

    const site = await folderSite();
    try {
      const name = 'calendar-backup-2026-01-01.txt';
      await fs.writeFile(path.join(site.dataDir!, name), JSON.stringify(backup));
      await site.admin('POST', `/api/backups/${encodeURIComponent(name)}/restore`);
      const units = await site.admin.reopen()('GET', '/api/units');
      assert.deepEqual(units.map((unit: any) => [unit.id, unit.internalDefault]).sort(), [['U-KEPT', false], ['U-ROOT', false], ['U-WING', true]]);
    } finally {
      await site.close();
    }
  });

  test('the Excel units sheet has a yes/no column for it', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const { default: ExcelJS } = await import('exceljs');
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(await admin.backend!.exportFile(new URLSearchParams()));
      const sheet = workbook.getWorksheet('מסגרות')!;
      const headers = sheet.getRow(1).values as string[];
      const column = headers.indexOf('מקומי/משותף כברירת מחדל');
      // Added last at the time; "דורשת אישור" (package B) came after it.
      assert.equal(column, headers.length - 2);
      assert.equal(headers.indexOf('דורשת אישור'), headers.length - 1);
      const rows = new Map<string, unknown>();
      sheet.eachRow((row, number) => {
        if (number > 1) rows.set(String(row.getCell(headers.indexOf('מזהה')).value), row.getCell(column).value);
      });
      assert.deepEqual([rows.get('U-ROOT'), rows.get(wing.id)], ['לא', 'כן']);
    } finally {
      await site.close();
    }
  });
});

describe("a new event's form follows the unit's setting", () => {
  const unit = (id: string, parentId: string, internalDefault?: boolean): [string, Unit] =>
    [id, { id, name: id, parentId, color: '#000000', order: 1, icon: '', ...(internalDefault === undefined ? {} : { internalDefault }) }];

  test("the unit's own setting wins over its level", () => {
    const units = new Map([unit('root', '', true), unit('wing', 'root', false), unit('team', 'wing', true)]);
    assert.deepEqual(['root', 'wing', 'team'].map((id) => internalByDefault(units, id)), [true, false, true]);
  });

  test('without a setting (the server version), the level rule', () => {
    const units = new Map([unit('root', ''), unit('wing', 'root'), unit('team', 'wing')]);
    assert.deepEqual(['root', 'wing', 'team'].map((id) => internalByDefault(units, id)), [false, true, true]);
    // A new unit's box: by the unit it is placed under.
    assert.deepEqual(['', 'root', 'wing'].map((parentId) => internalByLevel(units, parentId)), [false, true, true]);
  });
});
