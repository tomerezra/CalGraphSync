// The site's version number and the form users see (the version without a server only).
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { describe, test } from 'node:test';
import { DISPLAY_VERSION, displayVersion, RELEASE_NOTE_GROUPS, RELEASE_NOTES, VERSION } from '../client/src/version.ts';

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
    assert.equal(DISPLAY_VERSION, '1.5.1');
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
});
