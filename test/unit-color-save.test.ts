// Saving a unit's colour on its own (SharePoint version only, user, 18.11 and 22.11; PUT
// /api/units/:id/color): a system administrator colours top units only; an editor chooses the
// colours of the units beneath their own, saved at once as their unit's choice; an administrator's
// new colour resets the choices under a top unit, and a colour an editor chose that a layer or top
// unit now takes goes back to "כמו המסגרת שמעל".
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { COLOR_NOT_OFFERED, COLOR_TABLE, COLOR_TAKEN } from '../client/src/palette.ts';
import { CHOICE_BLOCKED, ONLY_BENEATH_COLORS, ONLY_TOP_COLORS } from '../client/src/files/units.ts';
import { EDITOR, folderSite, PASSWORD, type Site } from './sites.ts';
import { colorColumn, colorsForViewer, SAME_AS_ABOVE_CHOICE, validChoices } from '../client/src/unitColors.ts';

const byName = (name: string) => COLOR_TABLE.find((entry) => entry.name === name)!.color;
const RED = byName('אדום');
const ORANGE = byName('כתום');
const BLUE = byName('כחול');
const GREEN = byName('ירוק');
const PINK = byName("ורוד-מג'נטה");
const AMBER = byName('ענבר');
const GREY = byName('אפור-כחלחל');
const PURPLE = byName('סגול');

/** Refused with this status (and this message, when given). */
const refusedWith = (status: number, message?: string) => (error: any) => {
  assert.equal(error.status, status);
  if (message) assert.equal(error.message, message);
  return true;
};

/**
 * North (red) > ops > team; north > hr; south (orange) > south-a; a layer (amber). Editors of
 * north, ops and south, logged in.
 */
async function setUp(site: Site) {
  const { admin } = site;
  const north = await admin('POST', '/api/units', { name: 'צפון', parentId: '', color: RED });
  const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: north.id, order: 1 });
  const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id });
  const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: north.id, order: 2 });
  const south = await admin('POST', '/api/units', { name: 'דרום', parentId: '', color: ORANGE });
  const southA = await admin('POST', '/api/units', { name: 'דרום א', parentId: south.id });
  const layer = await admin('POST', '/api/layers', { name: 'חגים', color: AMBER, kind: 'חגים' });
  const editor = async (username: string, unitId: string) => {
    await admin('POST', '/api/users', { username, fullName: username, password: PASSWORD, role: EDITOR, unitId });
    const api = site.visitor();
    await api.login(username);
    return api;
  };
  return {
    north, ops, team, hr, south, southA, layer,
    chief: await editor('chief', north.id), opsEditor: await editor('ops', ops.id), southEditor: await editor('south', south.id),
  };
}

const choicesOf = async (site: Site) => (await site.admin.reopen()('GET', '/api/settings')).unitColorChoices ?? {};
const unitColor = async (site: Site, id: string) => (await site.admin.reopen()('GET', '/api/units')).find((u: any) => u.id === id).color;
const setColor = (api: any, id: string, color: string | null) => api('PUT', `/api/units/${id}/color`, { color });

describe('saving a unit colour (no server)', () => {
  test('an editor chooses for the units beneath their own - not their own, not above, not another branch', async () => {
    const site = await folderSite();
    try {
      const { north, ops, team, hr, south, southA, chief, opsEditor, southEditor } = await setUp(site);
      // Beneath: saved at once as their unit's choice; the units themselves keep the top colour.
      const saved = await setColor(chief, ops.id, BLUE);
      assert.deepEqual(saved.choices, { [north.id]: { [ops.id]: BLUE } });
      await setColor(opsEditor, team.id, PINK);
      assert.deepEqual(await choicesOf(site), { [north.id]: { [ops.id]: BLUE }, [ops.id]: { [team.id]: PINK } });
      assert.equal(await unitColor(site, ops.id), RED);
      // Deeper than one level: the top unit's editors may choose for team too.
      await setColor(chief, team.id, GREEN);
      // Their own unit, a unit above, another branch: refused.
      await assert.rejects(setColor(chief, north.id, BLUE), refusedWith(403, ONLY_BENEATH_COLORS));
      await assert.rejects(setColor(opsEditor, ops.id, GREY), refusedWith(403, ONLY_BENEATH_COLORS));
      await assert.rejects(setColor(opsEditor, north.id, GREY), refusedWith(403, ONLY_BENEATH_COLORS));
      await assert.rejects(setColor(opsEditor, hr.id, GREY), refusedWith(403, ONLY_BENEATH_COLORS));
      await assert.rejects(setColor(southEditor, ops.id, GREY), refusedWith(403, ONLY_BENEATH_COLORS));
      assert.ok(await setColor(southEditor, southA.id, GREY));
      // Not logged in: refused.
      await assert.rejects(setColor(site.visitor(), ops.id, GREY), refusedWith(401));
      // An administrator: top units only.
      await assert.rejects(setColor(site.admin, ops.id, GREY), refusedWith(403, ONLY_TOP_COLORS));
      // Not a colour of the table, or nothing at all.
      await assert.rejects(setColor(chief, ops.id, '#123456'), refusedWith(400, COLOR_NOT_OFFERED));
      await assert.rejects(chief('PUT', `/api/units/${ops.id}/color`, {}), refusedWith(400, COLOR_NOT_OFFERED));
      assert.equal(await unitColor(site, south.id), ORANGE);
    } finally {
      await site.close();
    }
  });

  test("an editor's blocked colours: layers, top units, the units beside; the colour above or none takes the choice away", async () => {
    const site = await folderSite();
    try {
      const { north, ops, hr, chief } = await setUp(site);
      await setColor(chief, hr.id, GREEN);
      for (const color of [AMBER, ORANGE, GREEN]) {
        await assert.rejects(setColor(chief, ops.id, color), refusedWith(400, CHOICE_BLOCKED), color);
      }
      await setColor(chief, ops.id, BLUE);
      // The top unit's own colour - the colour above - is "כמו המסגרת שמעל": no choice is kept.
      await setColor(chief, ops.id, RED);
      assert.deepEqual(await choicesOf(site), { [north.id]: { [hr.id]: GREEN } });
      await setColor(chief, ops.id, BLUE);
      await setColor(chief, ops.id, null);
      assert.deepEqual(await choicesOf(site), { [north.id]: { [hr.id]: GREEN } });
      // The same again: still nothing (a save made again comes out the same).
      await setColor(chief, ops.id, null);
      await setColor(chief, hr.id, GREEN);
      assert.deepEqual(await choicesOf(site), { [north.id]: { [hr.id]: GREEN } });
    } finally {
      await site.close();
    }
  });

  test("an administrator colours a top unit: a free colour of the table; another colour resets the choices under it only", async () => {
    const site = await folderSite();
    try {
      const { north, ops, team, south, southA, layer, chief, opsEditor, southEditor } = await setUp(site);
      await setColor(chief, ops.id, BLUE);
      await setColor(opsEditor, team.id, PINK);
      await setColor(southEditor, southA.id, GREY);
      await assert.rejects(setColor(site.admin, north.id, ORANGE), refusedWith(400, COLOR_TAKEN));
      await assert.rejects(setColor(site.admin, north.id, AMBER), refusedWith(400, COLOR_TAKEN));
      await assert.rejects(setColor(site.admin, north.id, null), refusedWith(400, COLOR_NOT_OFFERED));
      // The same colour: nothing is reset.
      await setColor(site.admin, north.id, RED);
      assert.equal(Object.keys(await choicesOf(site)).length, 3);
      // Another: the units beneath follow, every choice under north goes, south's stay.
      const saved = await setColor(site.admin, north.id, PURPLE);
      assert.equal(saved.unit.color, PURPLE);
      assert.equal(await unitColor(site, team.id), PURPLE);
      assert.deepEqual(await choicesOf(site), { [south.id]: { [southA.id]: GREY } });
      assert.equal(layer.color, AMBER);
    } finally {
      await site.close();
    }
  });

  test('a layer or top unit given a colour an editor chose: that choice goes back to "כמו המסגרת שמעל"', async () => {
    const site = await folderSite();
    try {
      const { north, ops, hr, south, southA, layer, chief, southEditor } = await setUp(site);
      await setColor(chief, ops.id, BLUE);
      await setColor(chief, hr.id, GREEN);
      await setColor(southEditor, southA.id, PINK);
      // A layer changed to blue - its colour alone, as the layers' "צבע" column saves it: the rest stays.
      const blue = await site.admin('PUT', `/api/layers/${layer.id}`, { color: BLUE });
      assert.deepEqual(blue, { ...layer, color: BLUE });
      assert.deepEqual(await choicesOf(site), { [north.id]: { [hr.id]: GREEN }, [south.id]: { [southA.id]: PINK } });
      // Another top unit (south) changed to green: north's choice of green goes, south's own branch is reset.
      await setColor(site.admin, south.id, GREEN);
      assert.deepEqual(await choicesOf(site), {});
      // A new layer or top unit without a colour takes one no editor chose, while there is one.
      await setColor(chief, ops.id, byName('אדום עמוק'));
      const first = await site.admin('POST', '/api/layers', { name: 'חדשה', kind: 'מופעים' });
      assert.notEqual(first.color, byName('אדום עמוק'));
      const top = await site.admin('POST', '/api/units', { name: 'מרכז', parentId: '' });
      assert.notEqual(top.color, byName('אדום עמוק'));
      assert.deepEqual(await choicesOf(site), { [north.id]: { [ops.id]: byName('אדום עמוק') } });
      // A new top unit given a chosen colour clears it too.
      await site.admin('POST', '/api/units', { name: 'מערב', parentId: '', color: byName('אדום עמוק') });
      assert.deepEqual(await choicesOf(site), {});
    } finally {
      await site.close();
    }
  });

  test('a unit moved loses the choices made for it (its own editors\' stay); a unit deleted takes its choices with it', async () => {
    const site = await folderSite();
    try {
      const { north, ops, team, hr, chief, opsEditor } = await setUp(site);
      await setColor(chief, ops.id, BLUE);
      await setColor(chief, hr.id, GREEN);
      await setColor(opsEditor, team.id, PINK);
      // Moved under hr (still under north): north's choice for it goes; ops's own choice for team stays.
      await site.admin('PUT', `/api/units/${ops.id}`, { parentId: hr.id });
      assert.deepEqual(await choicesOf(site), { [north.id]: { [hr.id]: GREEN }, [ops.id]: { [team.id]: PINK } });
      // Deleted (with what is beneath it): its choices, and the choices for it, go.
      await site.admin('DELETE', `/api/users/${(await site.admin('GET', '/api/users')).find((u: any) => u.username === 'ops').id}`);
      await site.admin('DELETE', `/api/units/${team.id}`);
      assert.deepEqual(await choicesOf(site), { [north.id]: { [hr.id]: GREEN } });
    } finally {
      await site.close();
    }
  });

  test('"כמו המסגרת שמעל" always means the colour above as the editor sees it, over a choice made higher up', async () => {
    const site = await folderSite();
    try {
      const { north, ops, team, chief, opsEditor } = await setUp(site);
      const opsSees = async () => {
        const settings = await site.admin.reopen()('GET', '/api/settings');
        const units = await site.admin.reopen()('GET', '/api/units');
        return colorsForViewer(units, validChoices(units, [], settings.unitColorChoices), ops.id);
      };
      // North's editors made ops blue and team grey; ops's editor made team pink.
      await setColor(chief, ops.id, BLUE);
      await setColor(chief, team.id, GREY);
      await setColor(opsEditor, team.id, PINK);
      assert.equal((await opsSees()).get(team.id), PINK);
      // Back to "כמו המסגרת שמעל": ops's blue, not north's grey - kept on purpose.
      await setColor(opsEditor, team.id, null);
      assert.equal((await choicesOf(site))[ops.id][team.id], SAME_AS_ABOVE_CHOICE);
      assert.equal((await opsSees()).get(team.id), BLUE);
      // North's editors change their colour for team later: ops still sees team as ops.
      await setColor(chief, team.id, GREEN);
      assert.equal((await opsSees()).get(team.id), BLUE);
      // North's editors themselves still see their own choice.
      const settings = await site.admin.reopen()('GET', '/api/settings');
      const units = await site.admin.reopen()('GET', '/api/units');
      assert.equal(colorsForViewer(units, validChoices(units, [], settings.unitColorChoices), north.id).get(team.id), GREEN);
      // The column: "כמו המסגרת שמעל", nothing of their own (the picker's button selected).
      const column = colorColumn({ role: EDITOR, unitId: ops.id }, false, units, [], settings.unitColorChoices, team.id);
      assert.ok(column.kind === 'active' && column.value === null && column.caption === 'כמו המסגרת שמעל' && column.color === BLUE);

      // The other order: pink, then the colour above picked in the table - the same marker.
      await setColor(opsEditor, team.id, PINK);
      await setColor(opsEditor, team.id, BLUE);
      assert.equal((await choicesOf(site))[ops.id][team.id], SAME_AS_ABOVE_CHOICE);
      assert.equal((await opsSees()).get(team.id), BLUE);
      // With no choice above it for team, "כמו המסגרת שמעל" is no choice at all.
      await setColor(chief, team.id, null);
      await setColor(opsEditor, team.id, PINK);
      await setColor(opsEditor, team.id, null);
      assert.equal((await choicesOf(site))[ops.id], undefined);
      assert.equal((await opsSees()).get(team.id), BLUE);
    } finally {
      await site.close();
    }
  });
});
