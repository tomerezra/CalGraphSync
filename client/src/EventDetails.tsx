import { useEffect, useState } from 'react';
import { createRequest, deleteEvent, FILE_ONLY } from './api';
import { errorClass } from './notices';
import { safeColor } from './colors';
import { formatDate } from './dates';
import { Modal } from './Modal';
import { isRecent } from './RecentChanges';
import { ADMIN, type CalendarEvent, type Category, type ChangeRequest, HOLIDAYS, type Layer, PENDING, type Unit, type User } from './types';
import { blockedUnitIds, unitPath } from './units';

interface Props {
  event: CalendarEvent | null;
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  layers: Map<string, Layer>;
  /** Whether the current user may change this event (or, when it is locked, ask to). */
  canEdit: boolean;
  user: User | null;
  /** The requests the current user can see, to show the pending ones on this event. */
  requests: ChangeRequest[];
  /** A request to delete this locked event was sent. */
  onRequested: () => void;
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
  event, units, categories, layers, canEdit, user, requests, onRequested, onEdit, onDuplicate, onDeleted, onClose,
}: Props) {
  const [confirming, setConfirming] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [note, setNote] = useState('');
  // A locked event: anyone but an administrator can only ask for it to be deleted.
  const askOnly = !!event?.locked && user?.role !== ADMIN;
  const pending = event ? requests.filter((request) => request.subject === 'מופע' && request.targetId === event.id && request.status === PENDING) : [];
  const category = event && categories.get(event.categoryId);
  const layer = event ? layers.get(event.layerId) : undefined;
  // A day of a holidays layer is only a name and dates.
  const holiday = layer?.kind === HOLIDAYS;
  const blocked = event ? blockedUnitIds(event).map((id) => units.get(id)?.name ?? id) : [];

  useEffect(() => {
    setConfirming(false);
    setError(null);
    setNote('');
  }, [event]);

  async function remove(id: string) {
    try {
      if (askOnly) {
        await createRequest({ targetId: id, action: 'מחיקה', note });
        return onRequested();
      }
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
          {event.locked && <p className="locked-line">🔒 נעול על ידי מנהל מערכת</p>}
          {event.internal && (
            <p className="locked-line">
              <span className="internal-mark" />
              מופע פנימי – מוצג למשתמשי המסגרת ושל המסגרות שמתחתיה
            </p>
          )}
          {pending.length > 0 && (
            <p className="pending-line">
              {user?.role === ADMIN
                ? `ממתינות ${pending.length === 1 ? 'בקשה אחת' : `${pending.length} בקשות`} לשינוי המופע (בכפתור "בקשות").`
                : 'שלחת בקשה לשינוי המופע, והיא ממתינה לאישור.'}
            </p>
          )}
          <dl>
            {layer ? (
              <>
                <dt>שכבה</dt>
                <dd>
                  <span
                    className={holiday ? 'swatch holiday-swatch' : 'swatch layer-swatch'}
                    style={{ ['--layer-color' as string]: safeColor(layer.color) }}
                  />
                  {layer.name}
                </dd>
              </>
            ) : (
              <>
                <dt>מסגרת</dt>
                <dd>
                  <span
                    className="swatch"
                    style={{ background: safeColor(units.get(event.unitId)?.color) }}
                  />
                  {unitPath(units, event.unitId)}
                </dd>
              </>
            )}
            {!holiday && (
            <>
            <dt>קטגוריה</dt>
            <dd>
              <span className="swatch" style={{ background: safeColor(category?.color) }} />
              {category?.name ?? event.categoryId}
            </dd>
            <dt>סטטוס</dt>
            <dd>{event.status}</dd>
            <dt>גרף שנתי</dt>
            <dd>{event.showInGraph ? 'מוצג' : 'לא מוצג'}</dd>
            </>
            )}
            {blocked.length > 0 && (
              <>
                <dt>חסימה</dt>
                <dd>
                  בתאריכים האלה אי אפשר להוסיף מופעים במסגרות: {blocked.join(', ')}
                  {blocked.length > 0 && ' (כולל המסגרות שמתחתיהן)'}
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
            {event.updatedByName || event.updatedBy}
          </p>
          {error && <p className={errorClass(error)} role="alert">{error}</p>}
          {canEdit &&
            (confirming ? (
              <footer className="actions">
                {askOnly ? (
                  <>
                    <label className="request-note">
                      המופע נעול. בקשת המחיקה תישלח לאישור מנהל מערכת. הסבר (לא חובה):
                      <input value={note} onChange={(e) => setNote(e.target.value)} />
                    </label>
                    <button type="button" className="danger" onClick={() => remove(event.id)}>
                      שליחה לאישור
                    </button>
                  </>
                ) : (
                  <>
                    <span>למחוק את המופע?{FILE_ONLY && ' הוא יועבר לסל המחזור למשך 30 יום.'}</span>
                    <button type="button" className="danger" onClick={() => remove(event.id)}>
                      כן, למחוק
                    </button>
                  </>
                )}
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
