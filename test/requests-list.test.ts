// The requests list on screen when reading the requests fails (SharePoint version): the last list
// read stays for the same user (the "בקשות" count does not drop to 0), and is never shown to
// another user. The logic is in client/src/requestsList.ts; App.tsx calls it on a failed read.
import assert from 'node:assert/strict';
import { describe, test } from 'node:test';
import { afterFailedRead, shownChanges } from '../client/src/requestsList.ts';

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

// Which fields a request shows in the list. A new or restored event sent for approval ("אישור")
// shows its main details, so whoever approves sees what they approve.
describe('fields shown for a request', () => {
  const event = {
    title: 'כנס', startDate: '2026-11-10', endDate: '2026-11-10', unitId: 'U1', categoryId: 'C1', startTime: '09:00', endTime: '',
    location: 'אולם', description: '', status: 'מתוכנן', internal: false, links: [], showInGraph: true, blockedUnits: '',
  };

  test('a new or restored event for approval: its filled-in main details', () => {
    for (const action of ['הוספה', 'שחזור']) {
      assert.deepEqual(shownChanges({ subject: 'אישור', action, changes: event }), ['categoryId', 'startTime', 'location']);
    }
    assert.deepEqual(shownChanges({ subject: 'אישור', action: 'הוספה', changes: { ...event, internal: true } }),
      ['categoryId', 'startTime', 'location', 'internal']);
  });

  test('a change for approval: the fields it changes', () => {
    assert.deepEqual(shownChanges({ subject: 'אישור', action: 'עדכון', changes: { startDate: '2026-11-11', endDate: '2026-11-11' } }),
      ['startDate', 'endDate']);
  });

  test('blocked-dates and twin requests for a new event, and any deletion: none', () => {
    assert.deepEqual(shownChanges({ subject: 'חסימה', action: 'הוספה', changes: event }), []);
    assert.deepEqual(shownChanges({ subject: 'כפילות', action: 'שחזור', changes: event }), []);
    assert.deepEqual(shownChanges({ subject: 'אישור', action: 'מחיקה', changes: {} }), []);
  });

  test('a new מסגרת: its fields but the name, order and icon', () => {
    assert.deepEqual(shownChanges({ subject: 'מסגרת', action: 'הוספה', changes: { name: 'א', parentId: 'U1', order: 2, icon: '', color: '#000' } }),
      ['parentId', 'color']);
  });
});
