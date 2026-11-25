// "Internal by default" as a unit's own setting (SharePoint version only): an administrator ticks
// it per unit; a unit without it (old data, an old backup) reads by the level rule - the second
// level or deeper yes, a top unit no - and is written so by the next save. Editors' requests never
// carry it. A new event's form starts out internal by the unit's setting.
// Since 17.11 a three-way choice, "מופע חדש מתחיל כ:": `audienceDefault: 'parent'` ("משותף" of a
// unit with a unit above) next to `internalDefault`; a top unit has "משותף" (internal) and "ציבורי".
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import { describe, test } from 'node:test';
import { decode, emptyData, SETTINGS_FILE } from '../client/src/files/database.ts';
import { audienceByDefault, internalByDefault, internalByLevel, newEventChoiceOf, newEventSetting, shownNewEventChoice } from '../client/src/units.ts';
import { NeedsApprovalError } from '../client/src/files/approval.ts';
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

describe('"מופע חדש מתחיל כ:" - three choices per unit (17.11, no server)', () => {
  const both = async (api: any, id: string) => {
    const unit = (await api('GET', '/api/units')).find((candidate: any) => candidate.id === id);
    return [unit.internalDefault, unit.audienceDefault];
  };

  test('the administrator sets "משותף" on a unit with a unit above; kept, cleared, refused where it cannot be', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: wing.id, internalDefault: false, audienceDefault: 'parent' });
      assert.deepEqual([team.internalDefault, team.audienceDefault], [false, 'parent']);
      assert.deepEqual(await both(admin.reopen(), team.id), [false, 'parent']);
      assert.deepEqual(await both(site.visitor(), team.id), [false, 'parent']);
      // A save without it keeps it, a move within the lower levels too.
      assert.equal((await admin('PUT', `/api/units/${team.id}`, { name: 'צוות 2' })).audienceDefault, 'parent');
      // "מקומי" instead: internal, without "משותף"; then "ציבורי (כולם)": '' clears it.
      assert.deepEqual(await both(admin.reopen(), (await admin.reopen()('PUT', `/api/units/${team.id}`, { internalDefault: true })).id), [true, undefined]);
      await admin.reopen()('PUT', `/api/units/${team.id}`, { internalDefault: false, audienceDefault: 'parent' });
      await admin.reopen()('PUT', `/api/units/${team.id}`, { internalDefault: false, audienceDefault: '' });
      assert.deepEqual(await both(admin.reopen(), team.id), [false, undefined]);
      // Refused: another value, with "internal", or on a top unit (its "משותף" is internal).
      await assert.rejects(admin.reopen()('PUT', `/api/units/${team.id}`, { audienceDefault: 'all' }), refused(400));
      await assert.rejects(admin.reopen()('PUT', `/api/units/${team.id}`, { internalDefault: true, audienceDefault: 'parent' }), refused(400));
      await assert.rejects(admin.reopen()('PUT', `/api/units/U-ROOT`, { internalDefault: false, audienceDefault: 'parent' }), refused(400));
      await assert.rejects(admin.reopen()('POST', '/api/units', { name: 'עליונה', parentId: '', internalDefault: false, audienceDefault: 'parent' }), refused(400));
      await assert.rejects(admin.reopen()('PUT', `/api/units/${team.id}`, { parentId: '', internalDefault: false, audienceDefault: 'parent' }), refused(400));
      assert.deepEqual(await both(admin.reopen(), team.id), [false, undefined]);
      assert.deepEqual(await both(admin.reopen(), 'U-ROOT'), [false, undefined]);
    } finally {
      await site.close();
    }
  });

  test('moves: "משותף" moved to the top stays "משותף" (the top one), and otherwise as before', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const other = await admin('POST', '/api/units', { name: 'אגף אחר', parentId: 'U-ROOT' });
      const shared = await admin('POST', '/api/units', { name: 'משותפת', parentId: wing.id, internalDefault: false, audienceDefault: 'parent' });
      const open = await admin('POST', '/api/units', { name: 'ציבורית', parentId: wing.id, internalDefault: false });
      // Into another branch, lower: kept.
      await admin('PUT', `/api/units/${shared.id}`, { parentId: other.id });
      assert.deepEqual(await both(admin.reopen(), shared.id), [false, 'parent']);
      // Up to the top: the top unit's "משותף".
      await admin.reopen()('PUT', `/api/units/${shared.id}`, { parentId: '' });
      assert.deepEqual(await both(admin.reopen(), shared.id), [true, undefined]);
      // Back down: "מקומי", as a top unit's "משותף" always did.
      await admin.reopen()('PUT', `/api/units/${shared.id}`, { parentId: wing.id });
      assert.deepEqual(await both(admin.reopen(), shared.id), [true, undefined]);
      // "ציבורי (כולם)" stays so, up and down.
      await admin.reopen()('PUT', `/api/units/${open.id}`, { parentId: '' });
      assert.deepEqual(await both(admin.reopen(), open.id), [false, undefined]);
      await admin.reopen()('PUT', `/api/units/${open.id}`, { parentId: other.id });
      assert.deepEqual(await both(admin.reopen(), open.id), [false, undefined]);
      // Moved up with "ציבורי" chosen in the same save: "ציבורי".
      const again = await admin.reopen()('POST', '/api/units', { name: 'שוב', parentId: wing.id, internalDefault: false, audienceDefault: 'parent' });
      await admin.reopen()('PUT', `/api/units/${again.id}`, { parentId: '', internalDefault: false });
      assert.deepEqual(await both(admin.reopen(), again.id), [false, undefined]);
    } finally {
      await site.close();
    }
  });

  test("an editor's requests never carry it; an editor's move keeps it", async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const left = await admin('POST', '/api/units', { name: 'מחלקה א', parentId: wing.id });
      const right = await admin('POST', '/api/units', { name: 'מחלקה ב', parentId: wing.id });
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: left.id, internalDefault: false, audienceDefault: 'parent' });
      await admin('POST', '/api/users', { username: 'chief', fullName: 'ראש אגף', password: PASSWORD, role: EDITOR, unitId: wing.id });
      const chief = site.visitor();
      await chief.login('chief');
      const ask = (body: object) => chief.reopen()('POST', '/api/requests', { subject: 'מסגרת', note: '', ...body });
      await assert.rejects(ask({ action: 'עדכון', targetId: team.id, changes: { internalDefault: false, audienceDefault: '' } }), refused(400));
      const moved = await ask({ action: 'עדכון', targetId: team.id, changes: { parentId: right.id, audienceDefault: '' } });
      assert.deepEqual(moved.changes, { parentId: right.id });
      await admin.reopen()('POST', `/api/requests/${moved.id}/approve`);
      assert.deepEqual(await both(admin.reopen(), team.id), [false, 'parent']);
      const adding = await ask({ action: 'הוספה', changes: { name: 'חדשה', parentId: wing.id, internalDefault: false, audienceDefault: 'parent' } });
      assert.equal('audienceDefault' in adding.changes, false);
      await admin.reopen()('POST', `/api/requests/${adding.id}/approve`);
      const added = (await admin.reopen()('GET', '/api/units')).find((unit: any) => unit.name === 'חדשה');
      assert.deepEqual([added.internalDefault, added.audienceDefault], [true, undefined]);
    } finally {
      await site.close();
    }
  });

  test('read from a file: kept only as "parent" on a lower unit without "internal"; old files as they were', () => {
    const unit = (id: string, parentId: string, extra: object = {}) => ({ id, name: id, parentId, color: '#7a38bf', order: 1, icon: '', ...extra });
    const backup = {
      ...emptyData(),
      units: [
        unit('U-ROOT', ''),
        unit('U-SHARED', 'U-ROOT', { internalDefault: false, audienceDefault: 'parent' }),
        unit('U-BOTH', 'U-ROOT', { internalDefault: true, audienceDefault: 'parent' }),
        unit('U-BAD', 'U-ROOT', { internalDefault: false, audienceDefault: 'all' }),
        unit('U-OLD', 'U-ROOT'),
        unit('U-TOP', '', { internalDefault: false, audienceDefault: 'parent' }),
      ],
    };
    assert.deepEqual(
      decode(JSON.stringify(backup)).units.map((read) => [read.id, read.internalDefault, read.audienceDefault]),
      [['U-ROOT', false, undefined], ['U-SHARED', false, 'parent'], ['U-BOTH', true, undefined], ['U-BAD', false, undefined],
        ['U-OLD', true, undefined], ['U-TOP', true, undefined]],
    );
  });

  test("a new event starts by it (the form, a copy, an Excel row with no type), and so does its approval", async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const wing = await admin('POST', '/api/units', { name: 'אגף', parentId: 'U-ROOT' });
      const shared = await admin('POST', '/api/units', { name: 'משותפת', parentId: wing.id, internalDefault: false, audienceDefault: 'parent' });
      const local = await admin('POST', '/api/units', { name: 'מקומית', parentId: wing.id });
      const open = await admin('POST', '/api/units', { name: 'ציבורית', parentId: wing.id, internalDefault: false });
      const top = await admin('POST', '/api/units', { name: 'עליונה', parentId: '', internalDefault: true });
      const other = await admin('POST', '/api/units', { name: 'אגף אחר', parentId: 'U-ROOT' });
      const units = new Map<string, Unit>((await admin('GET', '/api/units')).map((unit: Unit) => [unit.id, unit]));
      assert.deepEqual(
        [shared.id, local.id, open.id, top.id].map((id) => audienceByDefault(units, id)),
        [{ internal: false, audience: 'parent' }, { internal: true, audience: '' }, { internal: false, audience: '' }, { internal: true, audience: '' }],
      );

      // Approval in a marked מסגרת, for the editor of that מסגרת: "מקומי" and a top "משותף" save at
      // once; the new "משותף" and "ציבורי" wait (only internal before and after is exempt).
      const editorOf = async (username: string, unitId: string) => {
        await admin.reopen()('POST', '/api/users', { username, fullName: `עורך ${username}`, password: PASSWORD, role: EDITOR, unitId });
        const api = site.visitor();
        await api.login(username);
        return api;
      };
      const needsApproval = (error: any) => error instanceof NeedsApprovalError && error.status === 403;
      let day = 0;
      const newEvent = (unitId: string) => {
        day += 1;
        const date = `2033-04-${String(day).padStart(2, '0')}`;
        return { title: `חדש ${day}`, startDate: date, endDate: date, unitId, categoryId: 'C-EVENT', ...audienceByDefault(units, unitId) };
      };
      for (const unit of [shared, local, open, top]) await admin.reopen()('PUT', `/api/units/${unit.id}/approval`, { needsApproval: true });
      await assert.rejects((await editorOf('sss', shared.id))('POST', '/api/events', newEvent(shared.id)), needsApproval);
      await assert.rejects((await editorOf('ooo', open.id))('POST', '/api/events', newEvent(open.id)), needsApproval);
      assert.equal((await (await editorOf('lll', local.id))('POST', '/api/events', newEvent(local.id))).internal, true);
      assert.equal((await (await editorOf('ttt', top.id))('POST', '/api/events', newEvent(top.id))).internal, true);
      for (const unit of [shared, local, open, top]) await admin.reopen()('PUT', `/api/units/${unit.id}/approval`, { needsApproval: false });

      // An Excel row with no type: by the setting; a row with a type: by the type.
      const { default: ExcelJS } = await import('exceljs');
      const workbook = new ExcelJS.Workbook();
      await workbook.xlsx.load(await admin.reopen().backend!.exportFile({ from: '2033-01-01', to: '2033-01-31', units: [shared.id], layers: [] }));
      const sheet = workbook.getWorksheet('מופעים')!;
      sheet.addRow(['בלי סוג', '10/06/2033', '', '', '', 'הארגון / אגף / משותפת', 'אירוע', '']);
      sheet.addRow(['עם סוג', '11/06/2033', '', '', '', 'הארגון / אגף / משותפת', 'אירוע', 'ציבורי (כולם)']);
      sheet.addRow(['מקומית בלי סוג', '12/06/2033', '', '', '', 'הארגון / אגף / מקומית', 'אירוע', '']);
      const report = await admin.reopen().backend!.importFile((await workbook.xlsx.writeBuffer()) as ArrayBuffer, false);
      assert.equal(report.added, 3);
      const all = await admin.reopen()('GET', '/api/events?internal=1');
      const byTitle = (title: string) => all.find((event: any) => event.title === title);
      assert.deepEqual([byTitle('בלי סוג').internal, byTitle('בלי סוג').audience], [false, 'parent']);
      assert.deepEqual([byTitle('עם סוג').internal, byTitle('עם סוג').audience ?? ''], [false, '']);
      assert.equal(byTitle('מקומית בלי סוג').internal, true);

      // Who sees the imported "משותף": the whole group of its top unit (user, 25.11) - the unit
      // above, a sibling, another branch under the same top; not another top unit's group nor a
      // visitor who is not logged in.
      const sees = async (api: any) =>
        (await api('GET', '/api/events?from=2033-06-01&to=2033-06-30')).some((event: any) => event.title === 'בלי סוג');
      assert.equal(await sees(await editorOf('www', wing.id)), true, 'the unit above');
      assert.equal(await sees(await editorOf('sib', local.id)), true, 'a sibling beneath the unit above');
      assert.equal(await sees((await editorOf('sss2', shared.id)).reopen()), true, 'its own unit');
      assert.equal(await sees(await editorOf('xxx', other.id)), true, 'another branch under the same top');
      assert.equal(await sees(await editorOf('tt2', top.id)), false, "another top unit's group");
      assert.equal(await sees(site.visitor()), false, 'a visitor who is not logged in');
    } finally {
      await site.close();
    }
  });
});

describe('"מופע חדש מתחיל כ:" in the unit window', () => {
  test('the choice from the setting and back, at the top and below', () => {
    assert.equal(newEventChoiceOf({ internalDefault: true }, false), 'local');
    assert.equal(newEventChoiceOf({ internalDefault: true }, true), 'shared');
    assert.equal(newEventChoiceOf({ internalDefault: false, audienceDefault: 'parent' }, false), 'shared');
    assert.equal(newEventChoiceOf({ internalDefault: false }, false), 'all');
    assert.equal(newEventChoiceOf({ internalDefault: false }, true), 'all');
    assert.deepEqual(newEventSetting('local', false), { internalDefault: true, audienceDefault: '' });
    assert.deepEqual(newEventSetting('shared', false), { internalDefault: false, audienceDefault: 'parent' });
    assert.deepEqual(newEventSetting('shared', true), { internalDefault: true, audienceDefault: '' });
    assert.deepEqual(newEventSetting('all', true), { internalDefault: false, audienceDefault: '' });
  });

  test("a new unit not chosen for (an editor's request, read only) shows the choice of its place, as its parent changes", () => {
    const tree = new Map<string, Unit>([
      ['root', { id: 'root', name: 'root', parentId: '', color: '#000000', order: 1, icon: '', internalDefault: false }],
      ['wing', { id: 'wing', name: 'wing', parentId: 'root', color: '#000000', order: 1, icon: '', internalDefault: false, audienceDefault: 'parent' }],
    ]);
    // Under a parent: "מקומי", whatever the parent's own setting; at the top: "ציבורי (כולם)".
    assert.equal(shownNewEventChoice(tree, { parentId: 'root' }, false), 'local');
    assert.equal(shownNewEventChoice(tree, { parentId: 'wing' }, false), 'local');
    assert.equal(shownNewEventChoice(tree, { parentId: '' }, true), 'all');
    // An existing unit (or one chosen for): its setting.
    assert.equal(shownNewEventChoice(tree, { parentId: 'root', internalDefault: false, audienceDefault: 'parent' }, false), 'shared');
    assert.equal(shownNewEventChoice(tree, { parentId: 'root', internalDefault: false, audienceDefault: '' }, false), 'all');
  });

  test('without a unit above, "משותף" left on a unit starts internal', () => {
    const units = new Map<string, Unit>([['lone', { id: 'lone', name: 'x', parentId: '', color: '#000000', order: 1, icon: '', internalDefault: false, audienceDefault: 'parent' }]]);
    assert.deepEqual(audienceByDefault(units, 'lone'), { internal: true, audience: '' });
  });
});
