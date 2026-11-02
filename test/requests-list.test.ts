// The requests list on screen when reading the requests fails (SharePoint version): the last list
// read stays for the same user (the "בקשות" count does not drop to 0), and is never shown to
// another user. The logic is in client/src/requestsList.ts; App.tsx calls it on a failed read.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { afterFailedRead } from '../client/src/requestsList.ts';

describe('requests list after a failed read', () => {
  const held = [{ id: 'R1' }, { id: 'R2' }];

  test('the same user keeps the last list read', () => {
    assert.deepEqual(afterFailedRead(held, 'U1', 'U1'), held);
  });

  test('another user gets an empty list, not the previous user\'s', () => {
    assert.deepEqual(afterFailedRead(held, 'U1', 'U2'), []);
  });

  test('nothing read yet (just logged in) gives an empty list', () => {
    assert.deepEqual(afterFailedRead(held, null, 'U1'), []);
    assert.deepEqual(afterFailedRead([], null, 'U1'), []);
  });
});
