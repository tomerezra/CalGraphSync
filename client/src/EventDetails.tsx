import { useEffect, useState } from 'react';
import { deleteEvent } from './api';
import { safeColor } from './colors';
import { formatDate } from './dates';
import { Modal } from './Modal';
import { isRecent } from './RecentChanges';
import type { CalendarEvent, Category, Unit } from './types';
import { blockedUnitIds, unitPath } from './units';

interface Props {
  event: CalendarEvent | null;
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  /** Whether the current user may change this event. */
  canEdit: boolean;
  onEdit: (event: CalendarEvent) => void;
  onDuplicate: (event: CalendarEvent) => void;
  onDeleted: () => void;
  onClose: () => void;
}

const stampFormat = new Intl.DateTimeFormat('he-IL', { dateStyle: 'medium', timeStyle: 'short' });

function when(event: CalendarEvent) {
  const sameDay = event.startDate === event.endDate;
  const start = [formatDate(event.startDate), event.startTime].filter(Boolean).join(', ');
  if (sameDay) return event.endTime ? `${start}–${event.endTime}` : start;
  const end = [formatDate(event.endDate), event.endTime].filter(Boolean).join(', ');
  return `${start} עד ${end}`;
}

export function EventDetails({
  event, units, categories, canEdit, onEdit, onDuplicate, onDeleted, onClose,
}: Props) {
  const [confirming, setConfirming] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const category = event && categories.get(event.categoryId);
  const blocked = event ? blockedUnitIds(event).map((id) => units.get(id)?.name ?? id) : [];

  useEffect(() => {
    setConfirming(false);
    setError(null);
  }, [event]);

  async function remove(id: string) {
    try {
      await deleteEvent(id);
      onDeleted();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'המחיקה נכשלה');
    }
  }

  return (
    <Modal open={!!event} title={event?.title ?? ''} onClose={onClose}>
      {event && (
        <>
          <p className="when">{when(event)}</p>
          <dl>
            <dt>יחידה</dt>
            <dd>
              <span
                className="swatch"
                style={{ background: safeColor(units.get(event.unitId)?.color) }}
              />
              {unitPath(units, event.unitId)}
            </dd>
            <dt>קטגוריה</dt>
            <dd>
              <span className="swatch" style={{ background: safeColor(category?.color) }} />
              {category?.name ?? event.categoryId}
            </dd>
            <dt>סטטוס</dt>
            <dd>{event.status}</dd>
            <dt>גרף שנתי</dt>
            <dd>{event.showInGraph ? 'מוצג' : 'לא מוצג'}</dd>
            {blocked.length > 0 && (
              <>
                <dt>חסימה</dt>
                <dd>
                  בתאריכים האלה אי אפשר להוסיף מופעים ביחידות: {blocked.join(', ')}
                  {blocked.length > 0 && ' (כולל היחידות שמתחתיהן)'}
                </dd>
              </>
            )}
            {event.location && (
              <>
                <dt>מיקום</dt>
                <dd>{event.location}</dd>
              </>
            )}
          </dl>
          {event.description && <p className="description">{event.description}</p>}
          <p className={isRecent(event.updatedAt) ? 'stamp recent' : 'stamp'}>
            {event.version > 1 ? 'עודכן' : 'נוסף'} ב-{stampFormat.format(new Date(event.updatedAt))} על ידי{' '}
            {event.updatedBy}
          </p>
          {error && <p className="error" role="alert">{error}</p>}
          {canEdit &&
            (confirming ? (
              <footer className="actions">
                <span>למחוק את המופע?</span>
                <button type="button" className="danger" onClick={() => remove(event.id)}>
                  כן, למחוק
                </button>
                <button type="button" onClick={() => setConfirming(false)}>ביטול</button>
              </footer>
            ) : (
              <footer className="actions">
                <button type="button" className="primary" onClick={() => onEdit(event)}>
                  עריכה
                </button>
                <button type="button" onClick={() => onDuplicate(event)}>שכפול</button>
                <button type="button" onClick={() => setConfirming(true)}>מחיקה</button>
              </footer>
            ))}
        </>
      )}
    </Modal>
  );
}
