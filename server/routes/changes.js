import { Router } from 'express';
import { SHEETS } from '../store/schema.js';

/** How long a change counts as "recent" - in the list and as a mark on the calendar. */
export const RECENT_DAYS = 7;
const MAX_ITEMS = 200;

// Fields a user can edit, with their names as shown to users.
const LABELS = Object.fromEntries(
  SHEETS.events.columns
    .filter(({ key }) => !['id', 'createdBy', 'createdAt', 'updatedBy', 'updatedAt', 'version'].includes(key))
    .map(({ key, header }) => [key, header]),
);

function parse(json) {
  try {
    return json ? JSON.parse(json) : null;
  } catch {
    return null;
  }
}

/** Recent changes to events, newest first, read from the audit log. Open to everyone. */
export function changesRouter(store) {
  const router = Router();

  router.get('/', (req, res) => {
    const since = new Date(Date.now() - RECENT_DAYS * 24 * 60 * 60 * 1000).toISOString();
    const existing = new Set(store.table('events').map((event) => event.id));

    const changes = store
      .table('audit')
      .filter((entry) => entry.time >= since)
      .map((entry) => {
        const before = parse(entry.before);
        const after = parse(entry.after);
        const event = after ?? before ?? {};
        const datesChanged =
          before && after && (before.startDate !== after.startDate || before.endDate !== after.endDate);
        return {
          time: entry.time,
          user: entry.user,
          action: entry.action,
          eventId: entry.eventId,
          title: event.title ?? '',
          unitId: event.unitId ?? '',
          layerId: event.layerId ?? '',
          startDate: event.startDate ?? '',
          endDate: event.endDate ?? '',
          // For an update: which fields were changed.
          changed:
            before && after
              ? Object.keys(LABELS).filter((key) => before[key] !== after[key]).map((key) => LABELS[key])
              : [],
          // For an update that moved the event: when it used to be.
          previousDates: datesChanged
            ? { startDate: before.startDate, endDate: before.endDate }
            : null,
          // False once the event was deleted, so there is nothing to open.
          exists: existing.has(entry.eventId),
        };
      })
      .reverse()
      .slice(0, MAX_ITEMS);

    res.json(changes);
  });

  return router;
}
