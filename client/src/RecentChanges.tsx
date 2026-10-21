import { useMemo, useState } from 'react';
import { formatDate } from './dates';
import { Modal } from './Modal';
import type { Change, Layer, Unit } from './types';
import { unitPath, unitTree } from './units';

/** How long a change counts as "recent" - in this list and as a mark on the calendar. */
export const RECENT_DAYS = 7;

/** Whether an ISO timestamp falls within the last RECENT_DAYS days. */
export function isRecent(timestamp: string) {
  return Date.now() - Date.parse(timestamp) < RECENT_DAYS * 24 * 60 * 60 * 1000;
}

interface Props {
  changes: Change[];
  units: Map<string, Unit>;
  layers: Map<string, Layer>;
  onOpen: (eventId: string) => void;
  onClose: () => void;
}

const dayFormat = new Intl.DateTimeFormat('he-IL', { weekday: 'long', day: 'numeric', month: 'long' });
const timeFormat = new Intl.DateTimeFormat('he-IL', { hour: '2-digit', minute: '2-digit' });

const VERBS: Record<string, string> = { יצירה: 'נוסף', עדכון: 'עודכן', מחיקה: 'נמחק' };

function dateRange({ startDate, endDate }: { startDate: string; endDate: string }) {
  if (!startDate) return '';
  return startDate === endDate
    ? formatDate(startDate)
    : `${formatDate(startDate)} עד ${formatDate(endDate)}`;
}

export function RecentChanges({ changes, units, layers, onOpen, onClose }: Props) {
  // Filters: a unit (with the units beneath it) or a layer, what was done, and by whom.
  const [where, setWhere] = useState('');
  const [action, setAction] = useState('');
  const [user, setUser] = useState('');
  const tree = useMemo(() => unitTree([...units.values()]), [units]);
  // Who did it, by full name (the username for entries from before full names were kept, of a user since deleted).
  const nameOf = (change: Change) => change.userName || change.user;
  const people = useMemo(() => {
    const names = new Map(changes.map((change) => [change.user, nameOf(change)]));
    return [...names].sort((a, b) => a[1].localeCompare(b[1], 'he'));
  }, [changes]);
  const shown = useMemo(() => {
    const [kind, id] = where.split(':');
    const unitIds = new Set(kind === 'unit' ? [id] : []);
    for (const { unit } of tree) if (unitIds.has(unit.parentId)) unitIds.add(unit.id);
    return changes.filter(
      (change) =>
        (kind !== 'unit' || (!change.layerId && unitIds.has(change.unitId))) &&
        (kind !== 'layer' || change.layerId === id) &&
        (!action || change.action === action) &&
        (!user || change.user === user),
    );
  }, [changes, tree, where, action, user]);
  const filtered = !!(where || action || user);

  // Newest first, grouped under the day they happened.
  const days: { label: string; items: Change[] }[] = [];
  for (const change of shown) {
    const label = dayFormat.format(new Date(change.time));
    if (days.at(-1)?.label !== label) days.push({ label, items: [] });
    days.at(-1)!.items.push(change);
  }

  return (
    <Modal open title={`שינויים ב-${RECENT_DAYS} הימים האחרונים`} onClose={onClose}>
      <div className="change-filters">
        <select aria-label="מסגרת או שכבה" value={where} onChange={(e) => setWhere(e.target.value)}>
          <option value="">כל המסגרות והשכבות</option>
          <optgroup label="מסגרות">
            {tree.map(({ unit, depth }) => (
              <option key={unit.id} value={`unit:${unit.id}`}>{' '.repeat(depth * 3)}{unit.name}</option>
            ))}
          </optgroup>
          {layers.size > 0 && (
            <optgroup label="שכבות">
              {[...layers.values()].map((layer) => (
                <option key={layer.id} value={`layer:${layer.id}`}>{layer.name}</option>
              ))}
            </optgroup>
          )}
        </select>
        <select aria-label="פעולה" value={action} onChange={(e) => setAction(e.target.value)}>
          <option value="">כל הפעולות</option>
          {Object.entries(VERBS).map(([key, verb]) => (
            <option key={key} value={key}>{verb}</option>
          ))}
        </select>
        <select aria-label="מי ביצע" value={user} onChange={(e) => setUser(e.target.value)}>
          <option value="">כל המשתמשים</option>
          {people.map(([username, name]) => (
            <option key={username} value={username}>{name}</option>
          ))}
        </select>
        {filtered && (
          <button type="button" onClick={() => { setWhere(''); setAction(''); setUser(''); }}>נקה סינון</button>
        )}
      </div>
      {changes.length === 0 && <p className="when">לא היו שינויים בתקופה הזו.</p>}
      {changes.length > 0 && shown.length === 0 && <p className="when">אין שינויים שעונים על הסינון.</p>}
      <div className="changes">
        {days.map((day) => (
          <section key={day.label}>
            <h3>{day.label}</h3>
            <ul>
              {day.items.map((change, index) => (
                <li key={`${change.time}-${index}`} className={`change ${change.exists ? '' : 'gone'}`}>
                  <span className={`verb verb-${change.action}`}>{VERBS[change.action] ?? change.action}</span>
                  <div>
                    {change.exists ? (
                      <button type="button" className="link" onClick={() => onOpen(change.eventId)}>
                        {change.title}
                      </button>
                    ) : (
                      <span className="title">{change.title}</span>
                    )}
                    <small>
                      {[
                        change.layerId ? (layers.get(change.layerId)?.name ?? '') : unitPath(units, change.unitId),
                        dateRange(change),
                      ].filter(Boolean).join(' · ')}
                    </small>
                    {change.changed.length > 0 && <small>שונו: {change.changed.join(', ')}</small>}
                    {change.previousDates && (
                      <small className="previous">התאריך הקודם: {dateRange(change.previousDates)}</small>
                    )}
                    <small>
                      {timeFormat.format(new Date(change.time))} · {nameOf(change)}
                    </small>
                  </div>
                </li>
              ))}
            </ul>
          </section>
        ))}
      </div>
    </Modal>
  );
}
