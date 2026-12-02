// The site's version number and the form users see (the version without a server only).
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { describe, test } from 'node:test';
import { DISPLAY_VERSION, displayVersion, NOTES_VERSION, RELEASE_NOTE_GROUPS, RELEASE_NOTES, VERSION } from '../client/src/version.ts';
import { isNewerVersion } from '../client/src/files/dataModel.ts';
import { SEEN_KEY, whatsNewPending, writeWhatsNewSeen } from '../client/src/whatsNewSeen.ts';

/** A browser storage of its own; `broken` makes every call throw (storage blocked). */
function memory(broken = false) {
  const items = new Map<string, string>();
  const storage = {
    items,
    getItem: (key: string) => {
      if (broken) throw new Error('blocked');
      return items.get(key) ?? null;
    },
    setItem: (key: string, value: string) => {
      if (broken) throw new Error('blocked');
      items.set(key, String(value));
    },
  };
  return storage;
}

describe('site version', () => {
  test('equals the version in package.json', () => {
    const pkg = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8'));
    assert.equal(VERSION, pkg.version);
  });

  test('users see it without a zero patch, so the "what\'s new" choice stored as 1.1 still holds', () => {
    assert.equal(displayVersion('1.1.0'), '1.1');
    assert.equal(displayVersion('1.1.1'), '1.1.1');
    assert.equal(displayVersion('2.0.0'), '2.0');
    assert.equal(displayVersion('1.10.0'), '1.10');
    // The version of this build (package.json, above), as users see it - read, not typed again for each version.
    assert.match(VERSION, /^\d+\.\d+\.\d+$/);
    assert.equal(DISPLAY_VERSION, displayVersion(VERSION));
  });

  test('the "what\'s new" notes are grouped under "ממשק משתמש" then "מערכת", each with a title and text', () => {
    assert.deepEqual([...RELEASE_NOTE_GROUPS], ['ממשק משתמש', 'מערכת']);
    assert.ok(RELEASE_NOTES.length > 0);
    for (const note of RELEASE_NOTES) {
      assert.ok(RELEASE_NOTE_GROUPS.includes(note.group), `unknown group: ${note.group}`);
      assert.ok(note.title.trim() && note.text.trim());
    }
    // Every group is listed, so none of the notes is left out of the window.
    for (const group of RELEASE_NOTE_GROUPS) assert.ok(RELEASE_NOTES.some((note) => note.group === group));
    assert.equal(new Set(RELEASE_NOTES.map((note) => note.title)).size, RELEASE_NOTES.length, 'titles are keys, so unique');
  });

  test('the "what\'s new" window is keyed to the notes version: choices stored under an earlier version no longer hide it', () => {
    // The notes version is a version users see, and not later than the site's (a version without new
    // notes, such as 1.6.1, keeps the one before it).
    assert.match(NOTES_VERSION, /^\d+\.\d+(\.\d+)?$/);
    assert.equal(displayVersion(NOTES_VERSION), NOTES_VERSION);
    assert.ok(!isNewerVersion(NOTES_VERSION, VERSION), `${NOTES_VERSION} is not after ${VERSION}`);
    // Seen or hidden under the notes version: not shown again.
    const local = memory();
    local.items.set(SEEN_KEY, NOTES_VERSION);
    assert.equal(whatsNewPending(() => local, () => memory()), false);
    const session = memory();
    session.items.set(SEEN_KEY, NOTES_VERSION);
    assert.equal(whatsNewPending(() => memory(), () => session), false);
    // Never seen: shown, also when storage is blocked.
    assert.equal(whatsNewPending(() => memory(), () => memory()), true);
    assert.equal(whatsNewPending(() => memory(true), () => memory(true)), true);
    // An older notes version, or the site version itself (with its zero patch), does not count.
    const [major, minor] = NOTES_VERSION.split('.').map(Number);
    const earlier = minor > 0 ? [`${major}.${minor - 1}`, `${major}.${minor - 1}.1`] : [`${major - 1}.9`];
    const old = memory();
    for (const stored of [...earlier, '1.5', `${NOTES_VERSION}.0`]) {
      old.items.set(SEEN_KEY, stored);
      assert.equal(whatsNewPending(() => old, () => memory()), true, `stored ${stored}`);
      assert.equal(whatsNewPending(() => memory(), () => old), true, `stored ${stored} (session)`);
    }
    // Closing stores the notes version, not the site version.
    const closed = memory();
    writeWhatsNewSeen(() => closed);
    assert.equal(closed.items.get(SEEN_KEY), NOTES_VERSION);
    assert.equal(whatsNewPending(() => memory(), () => closed), false);
    assert.doesNotThrow(() => writeWhatsNewSeen(() => memory(true)));
  });
});
