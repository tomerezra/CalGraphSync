// SharePoint version only (user, 7.12, "1"): the saved default filter on every fresh opening of the
// site - a new tab, or Chrome opened again with its tabs while the tab's login is still kept - also
// when already signed in; not on a refresh (F5) in the middle of work, where the filters stay. And
// one wording for the two public kinds everywhere: "ציבורי רגיל" / "ציבורי בכירים" (user, 7.12, "1").
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { describe, test } from 'node:test';
import { filtersAtSignIn, type FilterChoices, navigationType, openedFresh, toDefaultFilter } from '../client/src/defaultFilter.ts';
import { filterParams, type Filters, NO_FILTERS, readUrl } from '../client/src/filters.ts';
import { audienceChoices, audienceName, PUBLIC_NAME, SENIORS_NAME, termName } from '../client/src/audience.ts';
import { newEventChoices } from '../client/src/units.ts';
import { CLASS_ITEMS } from '../client/src/filterLists.ts';
import { ADMIN } from '../client/src/types.ts';
import { requestLevel } from '../client/src/requestsList.ts';
import { LOCAL_IN_TOP } from '../client/src/files/excel.ts';
import { type Api, EDITOR, folderSite, PASSWORD } from './sites.ts';
import { flat, readSource, SRC } from './source.ts';

/** The filters the address `search` describes, as the page reads them on opening. */
function fromAddress(search: string): Filters {
  const global = globalThis as any;
  const before = global.window;
  global.window = { location: { search } };
  try {
    return readUrl(true).filters;
  } finally {
    global.window = before;
  }
}

/** `run` with the browser's `performance` replaced by `stand`. */
function withPerformance<T>(stand: unknown, run: () => T): T {
  const before = Object.getOwnPropertyDescriptor(globalThis, 'performance')!;
  Object.defineProperty(globalThis, 'performance', { value: stand, configurable: true, writable: true });
  try {
    return run();
  } finally {
    Object.defineProperty(globalThis, 'performance', before);
  }
}

/**
 * What the page shows on opening (as App.tsx): the filters of the address, and - opened afresh
 * with a login still kept for the tab - the user's saved default over them.
 */
async function opened(tab: Api, address: Filters, type: string | undefined, choices: FilterChoices) {
  const { user } = await tab('GET', '/api/auth/me');
  return openedFresh(type) && user ? filtersAtSignIn(address, user.defaultFilter, choices) : address;
}

describe('the saved default on a fresh opening (SharePoint version)', () => {
  test('how the page was opened: a refresh keeps the filters, a new opening or a restored tab applies the default', () => {
    assert.equal(openedFresh('reload'), false, 'F5 / Ctrl+F5 / the site reloading itself');
    assert.equal(openedFresh('navigate'), true, 'an address opened, a tab opened from a link');
    assert.equal(openedFresh('back_forward'), true, 'Chrome reports a tab it restores so');
    // Unknown: the careful side, nothing changes.
    for (const type of [undefined, '', 'prerender']) assert.equal(openedFresh(type), false, String(type));

    const entries = (type: string) => ({ getEntriesByType: (kind: string) => (kind === 'navigation' ? [{ type }] : []) });
    for (const type of ['navigate', 'reload', 'back_forward']) assert.equal(withPerformance(entries(type), navigationType), type);
    // The older interface, when there is no entry.
    const old = (type: number) => ({ getEntriesByType: () => [], navigation: { type } });
    assert.deepEqual([0, 1, 2, 7].map((type) => withPerformance(old(type), navigationType)), ['navigate', 'reload', 'back_forward', undefined]);
    assert.equal(withPerformance({ getEntriesByType: () => { throw new Error('no'); } }, navigationType), undefined);
    assert.equal(withPerformance(undefined, navigationType), undefined);
  });

  test('the page: the user found signed in on a fresh opening gets the default once, when the lists are known; a sign-in ends the wait', () => {
    const app = flat(readSource('App.tsx'));
    assert.ok(app.includes('const fresh = FILE_ONLY && openedFresh(navigationType());'));
    assert.ok(app.includes('setUser(found); if (fresh && found) setSignedInOnOpen(found);'));
    assert.ok(app.includes(
      'if (!signedInOnOpen || !filterChoices) return; setSignedInOnOpen(null); '
      + 'setFilters((current) => filtersAtSignIn(current, signedInOnOpen.defaultFilter, filterChoices));',
    ));
    // Signing in applies it itself (and the opening's wait is dropped, so it is not applied twice).
    const login = app.slice(app.indexOf('onLogin={(loggedIn) => {'));
    assert.ok(login.indexOf('setSignedInOnOpen(null);') < login.indexOf('filtersAtSignIn(current, loggedIn.defaultFilter, filterChoices)'));
    // Only the first look at the login on opening sets it (not the one after a password change).
    assert.equal(app.split('setSignedInOnOpen(found)').length, 2);
    // Signing out before the lists are known drops the wait first, so the former user's default never
    // reaches the visitor's screen.
    const signOut = app.slice(app.indexOf('async function signOut() {'));
    assert.ok(signOut.indexOf('setSignedInOnOpen(null);') < signOut.indexOf('await logout()'));
    // The message after saving a default says it applies on every sign-in and every fresh opening.
    assert.ok(app.includes("'הסינון נשמר כברירת המחדל שלך ויוחל בכל התחברות ובכל פתיחה חדשה של האתר.'"));
  });

  test('restored tab, F5, a sign-in, no default, a visitor - editor and administrator', async () => {
    const site = await folderSite();
    try {
      const { admin } = site;
      const ops = await admin('POST', '/api/units', { name: 'מבצעים', parentId: 'U-ROOT', color: '#cf222e' });
      const hr = await admin('POST', '/api/units', { name: 'משאבי אנוש', parentId: 'U-ROOT', color: '#2da44e' });
      await admin('POST', '/api/users', { username: 'ops', fullName: 'עורך', role: EDITOR, unitId: ops.id, password: PASSWORD });
      await admin('POST', '/api/users', { username: 'plain', fullName: 'בלי ברירת מחדל', role: EDITOR, unitId: hr.id, password: PASSWORD });
      await admin('POST', '/api/users', { username: 'boss', fullName: 'מנהלת', role: ADMIN, unitId: '', password: PASSWORD });
      const day = { startDate: '2033-12-04', endDate: '2033-12-04', categoryId: 'C-EVENT' };
      await admin('POST', '/api/events', { ...day, title: 'בכירים', unitId: hr.id, audience: 'seniors' });
      await admin('POST', '/api/events', { ...day, title: 'רגיל', unitId: hr.id });
      const choices: FilterChoices = {
        units: await admin('GET', '/api/units'),
        layerIds: [],
        categoryIds: (await admin('GET', '/api/categories')).map((item: any) => item.id),
        statusNames: (await admin('GET', '/api/statuses')).map((item: any) => item.name),
      };
      const onlySeniors = toDefaultFilter({ ...NO_FILTERS, hidePublic: true }, choices);
      const DEFAULT = { ...NO_FILTERS, hidePublic: true };

      // The editor saves "only בכירים" as the default, then changes the filters on screen.
      const editor = site.visitor();
      await editor.login('ops');
      await editor('PUT', '/api/auth/default-filter', { defaultFilter: onlySeniors });
      const changed = fromAddress('?hideSeniors=1&local=1&q=ישיבה');

      // F5 in the middle of work: the same tab, its login kept - the filters on screen stay.
      assert.equal(await opened(editor.reopen(), changed, 'reload', choices), changed);
      // Chrome opened again with the tab (its login kept): the default, the search as it was.
      const restored = await opened(editor.reopen(), changed, 'back_forward', choices);
      assert.deepEqual(restored, { ...DEFAULT, q: 'ישיבה' });
      const titles = async (tab: Api, filters: Filters) =>
        (await tab('GET', `/api/events?${filterParams(filters)}&from=2033-12-01&to=2033-12-31`)).map((event: any) => event.title).sort();
      assert.deepEqual(await titles(editor.reopen(), { ...restored, q: '' }), ['בכירים']);
      // A new tab opened from a link (the login copied into it): the default too.
      assert.deepEqual(await opened(editor.reopen(), changed, 'navigate', choices), { ...DEFAULT, q: 'ישיבה' });
      // A new tab with no login: nothing until the sign-in, which applies it (as before).
      const fresh = site.visitor();
      assert.equal(await opened(fresh, changed, 'navigate', choices), changed);
      const signedIn = (await fresh.login('ops')) as any;
      assert.deepEqual(filtersAtSignIn(changed, signedIn.user.defaultFilter, choices), { ...DEFAULT, q: 'ישיבה' });

      // A user with no default: unchanged on every opening.
      const plain = site.visitor();
      await plain.login('plain');
      for (const type of ['navigate', 'back_forward', 'reload']) assert.equal(await opened(plain.reopen(), changed, type, choices), changed);

      // An administrator: the same rule.
      const boss = site.visitor();
      await boss.login('boss');
      await boss('PUT', '/api/auth/default-filter', { defaultFilter: onlySeniors });
      assert.deepEqual(await opened(boss.reopen(), changed, 'back_forward', choices), { ...DEFAULT, q: 'ישיבה' });
      assert.equal(await opened(boss.reopen(), changed, 'reload', choices), changed);

      // A visitor (not signed in): the address as it is.
      assert.equal(await opened(site.visitor(), changed, 'back_forward', choices), changed);
      // After signing out in the tab: no login kept, nothing applied.
      await editor.reopen()('POST', '/api/auth/logout');
      assert.equal(await opened(editor.reopen(), changed, 'back_forward', choices), changed);
    } finally {
      await site.close();
    }
  });
});

describe('"ציבורי רגיל" and "ציבורי בכירים", the same words everywhere (SharePoint version)', () => {
  test('the words, in the form, the filter, the requests window, the details and Excel', () => {
    assert.deepEqual([PUBLIC_NAME, SENIORS_NAME, termName('all')], ['ציבורי רגיל', 'ציבורי בכירים', 'ציבורי רגיל']);
    // The filter "סיווג".
    const names = new Map(CLASS_ITEMS.map((item) => [item.id, item.name]));
    assert.deepEqual([names.get('seniors'), names.get('public')], [SENIORS_NAME, PUBLIC_NAME]);
    // The form's sub-choice.
    const form = flat(readSource('EventForm.tsx'));
    assert.ok(form.includes(PUBLIC_NAME) && form.includes(SENIORS_NAME));
    // The requests window and the event's details.
    const units = [{ id: 'TOP', name: 'פיקוד', parentId: '', color: '#000000', order: 1 } as any];
    assert.deepEqual([audienceName({ unitId: 'TOP' }, units), audienceName({ unitId: 'TOP', audience: 'seniors' }, units)], [PUBLIC_NAME, SENIORS_NAME]);
    const request = { unitId: 'TOP', changes: { audience: 'seniors' }, before: {} };
    assert.deepEqual([requestLevel(request, 'before', units), requestLevel(request, 'after', units)], [PUBLIC_NAME, SENIORS_NAME]);
    assert.ok(flat(readSource('EventDetails.tsx')).includes('מופע {SENIORS_NAME}'));
    // Excel's refusal names the words of the dropdown.
    assert.equal(LOCAL_IN_TOP, 'במסגרת עליונה אין מופע "מקומי". יש לבחור "משותף", "ציבורי רגיל" או "ציבורי בכירים"');
  });

  test('no screen or guide text says the older words (comments, the Excel list of older words and the guide\'s import sentence aside)', () => {
    const files = fs.readdirSync(SRC, { recursive: true, encoding: 'utf8' })
      .filter((file) => /\.(ts|tsx)$/.test(file));
    const found: string[] = [];
    for (const file of files) {
      const code = readSource(file)
        .replace(/\/\*[\s\S]*?\*\//g, ' ')
        .split('\n')
        .map((line) => line.replace(/^\s*\/\/.*$/, '').replace(/\{\/\*.*?\*\/\}/g, ''))
        .join(' ');
      // Excel still reads the older words (excel.ts, PUBLIC_KEYS), and the guide says so in its import sentence.
      const shown = flat(code)
        .replace("[PUBLIC_NAME, 'ציבורי (כולם)', 'ציבורי']", '')
        .replace('מגרסאות קודמות: "ציבורי (כולם)" או "ציבורי" נקלטים כ"ציבורי רגיל", ו"ציבורי – בכירים" (עם כל סוג של מקף)', '');
      for (const old of ['ציבורי (כולם)', 'ציבורי – בכירים', 'ציבורי - בכירים', 'ציבורי – רגיל']) if (shown.includes(old)) found.push(`${file}: ${old}`);
    }
    assert.deepEqual(found, []);
  });

  test('the form\'s top public choice reads "ציבורי (כולם)"; the מסגרת window\'s "מופע חדש מתחיל כ:" reads "ציבורי רגיל (כולם)"', () => {
    // The form's level of "למי מוצג" (user 7.12, "2" then "1"): "ציבורי (כולם)" as before, so it
    // does not repeat the sub-row "ציבורי רגיל" / "ציבורי בכירים" beneath it.
    const units = [
      { id: 'TOP', name: 'פיקוד', parentId: '', color: '#000000', order: 1 },
      { id: 'MID', name: 'חטיבה', parentId: 'TOP', color: '#000000', order: 1 },
    ] as any[];
    for (const unitId of ['TOP', 'MID', '']) {
      const all = audienceChoices(units, unitId).find((choice) => choice.level === 'all')!;
      assert.equal(`${all.term} (${all.name})`, 'ציבורי (כולם)');
    }
    // The מסגרת window names every choice by termName: "ציבורי רגיל (כולם)".
    assert.deepEqual([true, false].map((isTop) => newEventChoices(isTop).map(termName)), [['משותף', PUBLIC_NAME], ['מקומי', 'משותף', PUBLIC_NAME]]);
    assert.equal(`${termName('all')} (כולם)`, 'ציבורי רגיל (כולם)');
    const window = flat(readSource('UnitsTab.tsx'));
    assert.ok(window.includes("{termName(choice)}{' '} <span className=\"audience-of\">({newEventShownTo(choice)})</span>"));
    assert.ok(!/'ציבורי'/.test(window));
  });
});
