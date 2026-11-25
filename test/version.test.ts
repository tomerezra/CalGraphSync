// The site's version number and the form users see (the version without a server only).
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { describe, test } from 'node:test';
import { DISPLAY_VERSION, displayVersion, NOTES_VERSION, RELEASE_NOTE_GROUPS, RELEASE_NOTES, VERSION } from '../client/src/version.ts';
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
    assert.equal(VERSION, '1.6.1');
    assert.equal(DISPLAY_VERSION, '1.6.1');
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

  test('the "what\'s new" window is keyed to the notes version: 1.6.1 keeps the 1.6 notes and choices', () => {
    assert.equal(NOTES_VERSION, '1.6');
    // Seen or hidden under 1.6 (stored before 1.6.1 as the display version '1.6'): not shown again.
    const local = memory();
    local.items.set(SEEN_KEY, '1.6');
    assert.equal(whatsNewPending(() => local, () => memory()), false);
    const session = memory();
    session.items.set(SEEN_KEY, '1.6');
    assert.equal(whatsNewPending(() => memory(), () => session), false);
    // Never seen: shown, also when storage is blocked.
    assert.equal(whatsNewPending(() => memory(), () => memory()), true);
    assert.equal(whatsNewPending(() => memory(true), () => memory(true)), true);
    // An older notes version, or the site version itself, does not count.
    const old = memory();
    old.items.set(SEEN_KEY, '1.5');
    assert.equal(whatsNewPending(() => old, () => memory()), true);
    old.items.set(SEEN_KEY, '1.6.1');
    assert.equal(whatsNewPending(() => old, () => memory()), true);
    // Closing stores the notes version, not the site version.
    const closed = memory();
    writeWhatsNewSeen(() => closed);
    assert.equal(closed.items.get(SEEN_KEY), '1.6');
    assert.equal(whatsNewPending(() => memory(), () => closed), false);
    assert.doesNotThrow(() => writeWhatsNewSeen(() => memory(true)));
  });
});
