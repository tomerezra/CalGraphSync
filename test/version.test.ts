// The site's version number and the form users see (the version without a server only).
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { describe, test } from 'node:test';
import { DISPLAY_VERSION, displayVersion, VERSION } from '../client/src/version.ts';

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
    assert.equal(DISPLAY_VERSION, '1.1');
  });
});
