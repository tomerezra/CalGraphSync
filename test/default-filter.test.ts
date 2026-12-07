// A saved default filter per signed-in user (SharePoint version only): saved with the user in
// calendar-settings.txt, sent back only to the user themselves, applied at sign-in unless the screen
// already filters, and renamed along with a status.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { cleanDefaultFilter, filtersAtSignIn, toDefaultFilter, type FilterChoices } from '../client/src/defaultFilter.ts';
import type { Filters } from '../client/src/filters.ts';
import type { DefaultFilter, Unit } from '../client/src/types.ts';
import { EDITOR, folderSite, PASSWORD, refused } from './sites.ts';

const NONE: Filters = {
  units: [], hideUnits: [], hideOwn: [], unitsExact: false, categories: [], hideCategories: [],
  statuses: [], hideStatuses: [], layers: [], hideLayers: [], local: false, shared: false, hideSeniors: false, hidePublic: false, q: '',
};
const SAVED: DefaultFilter = { hideUnits: ['U-OPS'], hideOwn: [], hideLayers: ['L-1'], hideCategories: ['C-EVENT'], hideStatuses: ['בוטל'] };
const unit = (id: string, parentId = ''): Unit => ({ id, name: id, parentId, color: '#cf222e', order: 0 }) as Unit;
const CHOICES: FilterChoices = {
  units: [unit('U-ROOT'), unit('U-OPS', 'U-ROOT'), unit('U-TEAM', 'U-OPS'), unit('U-HR', 'U-ROOT')],
  layerIds: ['L-1', 'L-2'],
  categoryIds: ['C-EVENT', 'C-TRAINING'],
  statusNames: ['מתוכנן', 'בוטל'],
};

/** The query the screen sends for these filters (as filterParams in filters.ts). */
function query(filters: Filters) {
  const params = new URLSearchParams({ from: '2026-11-01', to: '2026-11-30' });
  for (const key of ['hideUnits', 'hideOwn', 'hideLayers', 'hideCategories', 'hideStatuses'] as const) {
    if (filters[key].length) params.set(key, filters[key].join(','));
  }
  return `/api/events?${params}`;
}

async function withEditor(run: (site: Awaited<ReturnType<typeof folderSite>>, editor: any, ops: any) => Promise<void>) {
  const site = await folderSite();
  try {
    const ops = await site.admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
    await site.admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', role: EDITOR, unitId: ops.id, password: PASSWORD });
    const editor = site.visitor();
    await editor.login('ops');
    await run(site, editor, ops);
  } finally {
    await site.close();
  }
}

describe('saved default filter (no server)', () => {
  test('saved, sent back at sign-in and with "me", replaced by a new save and deleted', () =>
    withEditor(async (site, editor, ops) => {
      const first = { hideUnits: [ops.id], hideOwn: [], hideLayers: [], hideCategories: ['C-EVENT'], hideStatuses: [] };
      const saved = await editor('PUT', '/api/auth/default-filter', { defaultFilter: first });
      assert.deepEqual(saved.user.defaultFilter, first);
      assert.equal(saved.user.passwordHash, undefined);
      assert.deepEqual((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter, first);
      // Personal, from any computer: a new sign-in gets it.
      assert.deepEqual((await site.visitor().login('ops') as any).user.defaultFilter, first);

      // Not in the users list, nor in what an administrator's edit answers.
      const listed = (await site.admin('GET', '/api/users')).find((user: any) => user.username === 'ops');
      assert.equal('defaultFilter' in listed, false);
      const edited = await site.admin('PUT', `/api/users/${listed.id}`, { fullName: 'עורך המבצעים' });
      assert.equal('defaultFilter' in edited, false);
      // ... which keeps it.
      assert.deepEqual((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter, first);

      // Saving again replaces it; the same save made twice comes to the same.
      const second = { hideUnits: [], hideOwn: [], hideLayers: [], hideCategories: [], hideStatuses: ['בוטל'] };
      await editor('PUT', '/api/auth/default-filter', { defaultFilter: second });
      await editor('PUT', '/api/auth/default-filter', { defaultFilter: second });
      assert.deepEqual((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter, second);
      // The administrator's own is apart from the editor's.
      assert.equal((await site.admin('GET', '/api/auth/me')).user.defaultFilter, undefined);

      // Deleted: with null, or with nothing hidden.
      assert.equal('defaultFilter' in (await editor('PUT', '/api/auth/default-filter', { defaultFilter: null })).user, false);
      assert.equal((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter, undefined);
      await editor('PUT', '/api/auth/default-filter', { defaultFilter: first });
      await editor('PUT', '/api/auth/default-filter', { defaultFilter: { ...first, hideUnits: [], hideCategories: [] } });
      assert.equal((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter, undefined);
      // Deleting with none saved is fine.
      await editor('PUT', '/api/auth/default-filter', {});
    }));

  test('a system administrator saves one too', async () => {
    const site = await folderSite();
    try {
      await site.admin('PUT', '/api/auth/default-filter', { defaultFilter: { hideCategories: ['C-EVENT'] } });
      assert.deepEqual((await site.admin.reopen()('GET', '/api/auth/me')).user.defaultFilter.hideCategories, ['C-EVENT']);
    } finally {
      await site.close();
    }
  });

  test('only what belongs to a filter is kept', () =>
    withEditor(async (_site, editor) => {
      const sent = {
        hideUnits: [' U-A ', 'U-A', 7, null, ''], unitsExact: 'yes', hideLayers: 'L-1', hideCategories: ['C-EVENT'],
        hideStatuses: ['בוטל'], q: 'חיפוש', local: true, shared: true, hideSeniors: 'yes', hidePublic: 1, view: 'year', units: ['U-B'],
      };
      const { user } = await editor('PUT', '/api/auth/default-filter', { defaultFilter: sent });
      // The ticks of "סיווג" are kept only as `true` (since 7.12).
      assert.deepEqual(user.defaultFilter, {
        hideUnits: ['U-A'], hideOwn: [], hideLayers: [], hideCategories: ['C-EVENT'], hideStatuses: ['בוטל'], local: true, shared: true,
      });
      for (const bad of ['U-A', 5, ['U-A'], true]) {
        await assert.rejects(editor('PUT', '/api/auth/default-filter', { defaultFilter: bad }), refused(400));
      }
      assert.deepEqual((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter, user.defaultFilter);
      // One saved with "exact" (before the "(עצמה)" rows) hid the units' own events only.
      const old = cleanDefaultFilter({ hideUnits: ['U-A'], unitsExact: true });
      assert.deepEqual([old?.hideUnits, old?.hideOwn, old && 'unitsExact' in old], [[], ['U-A'], false]);
      assert.equal(cleanDefaultFilter(undefined), null);
    }));

  test('not without signing in, nor on the initial password', async () => {
    const site = await folderSite();
    try {
      const filter = { defaultFilter: { hideCategories: ['C-EVENT'] } };
      await assert.rejects(site.visitor()('PUT', '/api/auth/default-filter', filter), refused(401));
      await site.admin('POST', '/api/users', { username: 'newbie', fullName: 'חדש', role: EDITOR, unitId: 'U-ROOT' });
      const newbie = site.visitor();
      await newbie('POST', '/api/auth/login', { username: 'newbie', password: '12345678' });
      await assert.rejects(newbie('PUT', '/api/auth/default-filter', filter), refused(403));
      assert.equal((await newbie.reopen()('GET', '/api/auth/me')).user.defaultFilter, undefined);
      // Signed out: refused again.
      await site.admin('POST', '/api/auth/logout');
      await assert.rejects(site.admin('PUT', '/api/auth/default-filter', filter), refused(401));
    } finally {
      await site.close();
    }
  });

  test('a renamed status is renamed in the saved defaults', () =>
    withEditor(async (site, editor) => {
      await editor('PUT', '/api/auth/default-filter', { defaultFilter: { hideStatuses: ['בוטל', 'מתוכנן'] } });
      await site.admin('PUT', '/api/auth/default-filter', { defaultFilter: { hideStatuses: ['בוצע'] } });
      await site.admin('PUT', '/api/statuses/S-CANCELLED', { name: 'בוטל סופית' });
      assert.deepEqual((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter.hideStatuses, ['בוטל סופית', 'מתוכנן']);
      assert.deepEqual((await site.admin.reopen()('GET', '/api/auth/me')).user.defaultFilter.hideStatuses, ['בוצע']);
      // Onto a name already hidden: listed once.
      await site.admin('PUT', '/api/statuses/S-PLANNED', { name: 'תכנון' });
      await site.admin('PUT', '/api/statuses/S-CANCELLED', { name: 'תכנון2' });
      assert.deepEqual((await editor.reopen()('GET', '/api/auth/me')).user.defaultFilter.hideStatuses, ['תכנון2', 'תכנון']);
    }));

  test('units, layers and categories added after saving are shown, except beneath a hidden unit', () =>
    withEditor(async (site, editor, ops) => {
      const { admin } = site;
      const team = await admin('POST', '/api/units', { name: 'צוות', parentId: ops.id, color: '#cf222e' });
      const layer = await admin('POST', '/api/layers', { name: 'גורם חיצוני', color: '#8250df', kind: 'מופעים' });
      await editor('PUT', '/api/auth/default-filter', {
        defaultFilter: { hideUnits: [team.id], unitsExact: false, hideLayers: [layer.id], hideCategories: ['C-TRAINING'], hideStatuses: [] },
      });
      // Added afterwards.
      const squad = await admin('POST', '/api/units', { name: 'חוליה', parentId: team.id, color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      const other = await admin('POST', '/api/layers', { name: 'גורם נוסף', color: '#bf3989', kind: 'מופעים' });
      const category = await admin('POST', '/api/categories', { name: 'כנס', color: '#0969da' });
      const day = { startDate: '2026-11-03', endDate: '2026-11-03', categoryId: 'C-EVENT' };
      await admin('POST', '/api/events', { ...day, title: 'צוות', unitId: team.id });
      await admin('POST', '/api/events', { ...day, title: 'חוליה', unitId: squad.id });
      await admin('POST', '/api/events', { ...day, title: 'מבצעים', unitId: ops.id });
      await admin('POST', '/api/events', { ...day, title: 'משאבי אנוש', unitId: hr.id });
      await admin('POST', '/api/events', { ...day, title: 'שכבה מוסתרת', layerId: layer.id });
      await admin('POST', '/api/events', { ...day, title: 'שכבה חדשה', layerId: other.id });
      await admin('POST', '/api/events', { ...day, title: 'קטגוריה חדשה', unitId: hr.id, categoryId: category.id });
      await admin('POST', '/api/events', { ...day, title: 'הדרכה', unitId: hr.id, categoryId: 'C-TRAINING' });

      const signedIn = await site.visitor().login('ops') as any;
      const choices: FilterChoices = {
        units: await admin('GET', '/api/units'),
        layerIds: (await admin('GET', '/api/layers')).map((item: any) => item.id),
        categoryIds: (await admin('GET', '/api/categories')).map((item: any) => item.id),
        statusNames: (await admin('GET', '/api/statuses')).map((item: any) => item.name),
      };
      const filters = filtersAtSignIn(NONE, signedIn.user.defaultFilter, choices);
      const titles = (await editor.reopen()('GET', query(filters))).map((event: any) => event.title).sort();
      assert.deepEqual(titles, ['מבצעים', 'משאבי אנוש', 'קטגוריה חדשה', 'שכבה חדשה'].sort());

      // One saved with "exact" (from before the "(עצמה)" rows) hid the unit's own events only: a unit
      // added beneath it is shown.
      const exact = filtersAtSignIn(NONE, { ...signedIn.user.defaultFilter, unitsExact: true }, choices);
      assert.ok((await editor.reopen()('GET', query(exact))).some((event: any) => event.title === 'חוליה'));
    }));
});

describe('default filter on screen (pure)', () => {
  test('a screen from an old link that chooses is saved as what it leaves out', () => {
    const fromLink: Filters = { ...NONE, units: ['U-OPS'], layers: ['L-2'], categories: ['C-EVENT'], statuses: ['מתוכנן'], q: 'x', local: true, shared: true };
    // The units above the chosen one are left out, but not what is beneath them: their own events only.
    assert.deepEqual(toDefaultFilter(fromLink, CHOICES), {
      hideUnits: ['U-HR'], hideOwn: ['U-ROOT'], hideLayers: ['L-1'], hideCategories: ['C-TRAINING'], hideStatuses: ['בוטל'], local: true, shared: true,
    });
    // Whole branches left out: hidden with what is beneath them (units added there later too).
    assert.deepEqual(toDefaultFilter({ ...NONE, units: ['U-ROOT'], hideUnits: ['U-OPS'] }, CHOICES).hideUnits, ['U-OPS']);
    assert.deepEqual(toDefaultFilter({ ...NONE, units: ['U-ROOT'], hideUnits: ['U-OPS'] }, CHOICES).hideOwn, []);
    // Exact: only the chosen unit itself is shown.
    assert.deepEqual(toDefaultFilter({ ...NONE, units: ['U-OPS'], unitsExact: true }, CHOICES), {
      hideUnits: ['U-HR', 'U-TEAM'], hideOwn: ['U-ROOT'], hideLayers: [], hideCategories: [], hideStatuses: [],
    });
    // The usual screen: its hide lists as they are; nothing filtered, nothing to save.
    const usual: Filters = { ...NONE, hideUnits: ['U-OPS'], hideStatuses: ['בוטל'], q: 'x' };
    assert.deepEqual(toDefaultFilter(usual, CHOICES), { hideUnits: ['U-OPS'], hideOwn: [], hideLayers: [], hideCategories: [], hideStatuses: ['בוטל'] });
    assert.equal(cleanDefaultFilter(toDefaultFilter({ ...NONE, q: 'x' }, CHOICES)), null);
    // "סיווג" not as at the start is a default of its own (since 7.12).
    assert.deepEqual(cleanDefaultFilter(toDefaultFilter({ ...NONE, q: 'x', local: true, shared: true }, CHOICES)), {
      hideUnits: [], hideOwn: [], hideLayers: [], hideCategories: [], hideStatuses: [], local: true, shared: true,
    });
  });

  test('applied at every sign-in, over whatever the screen filters; the search stays', () => {
    // "סיווג" goes with the default: one saved before it (SAVED) has the ticks of the start.
    const plain: Filters = { ...NONE, q: 'תרגיל', local: true, shared: true, hidePublic: true, unitsExact: true };
    assert.deepEqual(filtersAtSignIn(plain, SAVED, CHOICES), { ...NONE, ...SAVED, q: 'תרגיל' });
    // Already filtered (a link, the address of last time, or chosen before signing in): the default wins (user, 7.12).
    for (const filtered of [{ hideCategories: ['C-TRAINING'] }, { units: ['U-HR'] }, { layers: ['L-2'] }, { hideStatuses: ['מתוכנן'] },
      { hideSeniors: true }, { local: true }]) {
      const screen = { ...NONE, ...filtered };
      assert.deepEqual(filtersAtSignIn(screen, SAVED, CHOICES), { ...NONE, ...SAVED });
    }
    // A default with its own "סיווג".
    const onlySeniors = { ...SAVED, hidePublic: true as const, local: true as const };
    assert.deepEqual(filtersAtSignIn({ ...NONE, hideSeniors: true, shared: true }, onlySeniors, CHOICES), { ...NONE, ...onlySeniors });
    // No default saved: the screen stays as it is.
    assert.equal(filtersAtSignIn(plain, undefined, CHOICES), plain);
    // Items deleted since the save are left out; with nothing loaded yet, all are kept.
    const stale = { ...SAVED, hideUnits: ['U-GONE', 'U-OPS'], hideLayers: ['L-GONE'], hideStatuses: ['ישן'] };
    const applied = filtersAtSignIn(NONE, stale, CHOICES);
    assert.deepEqual([applied.hideUnits, applied.hideLayers, applied.hideStatuses], [['U-OPS'], [], []]);
    assert.deepEqual(filtersAtSignIn(NONE, stale, null).hideUnits, ['U-GONE', 'U-OPS']);
  });
});
