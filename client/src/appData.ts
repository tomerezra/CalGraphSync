// The recent changes and the requests the header's buttons show (moved out of App.tsx).
import { useEffect, useMemo, useRef, useState } from 'react';
import { fetchChanges, fetchRequests, FILE_ONLY } from './api';
import { countNewChanges, effectiveMarker, markerToStore, readMarker, writeMarker } from './newChanges';
import { recentWeek } from './recentRange';
import { toEditors } from './RequestsDialog';
import { afterFailedRead, readKey } from './requestsList';
import { ADMIN, type Change, type ChangeRequest, PENDING, type User } from './types';

/** The recent changes, the count on their button, and whether their list is open. */
export function useRecentChanges(user: User | null, shown: string, refreshKey: number) {
  const [changes, setChanges] = useState<Change[]>([]);
  const [showChanges, setShowChanges] = useState(false);
  // Who is logged in and the choice of other מסגרות' local and shared events (`shown`, the query of
  // shownOthersParam) decide which of those events' changes are listed.
  // A failed read keeps the last list read for the same user and choice (the count does not drop to
  // 0, see afterFailedRead); logging out clears it at once, and a reply that a newer read (or
  // logging out) replaced is ignored.
  const changesReadFor = useRef<string | null>(null);
  const changesUser = useRef<string | null>(null);
  useEffect(() => {
    const userId = user?.id ?? null;
    if (changesUser.current && changesUser.current !== userId) {
      changesReadFor.current = null;
      setChanges([]);
    }
    changesUser.current = userId;
    const key = readKey(userId, shown);
    let current = true;
    fetchChanges(shown).then(
      (list) => {
        if (!current) return;
        changesReadFor.current = key;
        setChanges(list);
      },
      () => {
        if (current) setChanges((previous) => afterFailedRead(previous, changesReadFor.current, key));
      },
    );
    return () => {
      current = false;
    };
  }, [refreshKey, user, shown]);
  // "New since your last visit" (SharePoint version, logged-in users; see newChanges.ts): the button
  // counts only the changes after this browser's marker for the user, and opening the list moves
  // the marker on. While the list is open, its entries are tagged by the marker as it was on opening.
  const tracksNew = FILE_ONLY && !!user;
  // Read afresh each time: another tab may have moved it on.
  const marker = user ? effectiveMarker(readMarker(user.id)) : null;
  const [openedMarker, setOpenedMarker] = useState<string | null>(null);
  // The window may look further back (see recentRange.ts); the button and the marker go by the last week only.
  const week = useMemo(() => recentWeek(changes), [changes]);
  const changesCount = tracksNew ? countNewChanges(week, marker, user.username) : week.length;
  // Shown again when the marker moved (the count on the button follows it).
  const [, setMarkerVersion] = useState(0);

  function openChanges() {
    if (user && tracksNew) {
      const stored = readMarker(user.id);
      setOpenedMarker(effectiveMarker(stored));
      const next = markerToStore(week, stored);
      if (next) {
        writeMarker(user.id, next);
        setMarkerVersion((version) => version + 1);
      }
    }
    setShowChanges(true);
  }

  return { changes, week, showChanges, setShowChanges, tracksNew, openedMarker, changesCount, openChanges };
}

/**
 * Requests to change locked events: all of them for an administrator, one's own for an editor; and
 * how many wait for this user to decide.
 */
export function useRequests(user: User | null, refreshKey: number) {
  const [requests, setRequests] = useState<ChangeRequest[]>([]);
  // Whose requests the list holds: a failed read keeps the last list only for that same user.
  const requestsReadFor = useRef<string | null>(null);
  useEffect(() => {
    if (!user) {
      requestsReadFor.current = null;
      return setRequests([]);
    }
    // A read that a newer one (or logging out) replaced is ignored.
    let current = true;
    fetchRequests().then(
      (list) => {
        if (!current) return;
        requestsReadFor.current = user.id;
        setRequests(list);
      },
      () => {
        if (current) setRequests((previous) => afterFailedRead(previous, requestsReadFor.current, user.id));
      },
    );
    return () => {
      current = false;
    };
  }, [user, refreshKey]);
  // The ones waiting for this user to decide. An administrator's own: not those sent to the
  // editors of a blocking unit, which an administrator can decide too, but need not (unless only
  // an administrator can, see toEditors).
  const pendingRequests = requests.filter(
    (request) => request.status === PENDING && request.canDecide && !(user?.role === ADMIN && toEditors(request)),
  ).length;
  return { requests, pendingRequests };
}
