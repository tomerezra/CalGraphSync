import { formatDate } from './dates';
import { Modal } from './Modal';
import type { Change, Layer, Unit } from './types';
import { unitPath } from './units';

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
  // Newest first, grouped under the day they happened.
  const days: { label: string; items: Change[] }[] = [];
  for (const change of changes) {
    const label = dayFormat.format(new Date(change.time));
    if (days.at(-1)?.label !== label) days.push({ label, items: [] });
    days.at(-1)!.items.push(change);
  }

  return (
    <Modal open title={`שינויים ב-${RECENT_DAYS} הימים האחרונים`} onClose={onClose}>
      {changes.length === 0 && <p className="when">לא היו שינויים בתקופה הזו.</p>}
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
                      {timeFormat.format(new Date(change.time))} · {change.user}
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
