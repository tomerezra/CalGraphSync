import { useEffect, useState } from 'react';
import { createRequest, deleteEvent, downloadIcs, fetchEventHistory, FILE_ONLY } from './api';
import { errorClass } from './notices';
import { safeColor } from './colors';
import { eventWhen, showStamp } from './dates';
import { Modal } from './Modal';
import { isRecent } from './RecentChanges';
import { HISTORY_DAYS, historyLine, historyMoved } from './eventHistory';
import { buildIcs, icsFileName } from './ics';
import { ADMIN, type CalendarEvent, type Change, type Category, type ChangeRequest, HOLIDAYS, type Layer, PENDING, type Status, type Unit, type User } from './types';
import { blockedUnitIds, unitPath } from './units';
import { deletedOwner, unitName } from './orphans';
import { linkLabel, linkProblem, linksOf } from './links';

interface Props {
  event: CalendarEvent | null;
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  layers: Map<string, Layer>;
  /** For "הוספה ל-Outlook": a struck-through status marks the Outlook item cancelled. */
  statuses: Status[];
  /** Whether the current user may change this event (or, when it is locked, ask to). */
  canEdit: boolean;
  user: User | null;
  /** The requests the current user can see, to show the pending ones on this event. */
  requests: ChangeRequest[];
  /** Whether other units' internal events are shown (the filter), for the event's history. */
  internal: boolean;
  /** A request to delete this locked event was sent. */
  onRequested: () => void;
  onEdit: (event: CalendarEvent) => void;
  onDuplicate: (event: CalendarEvent) => void;
  onDeleted: () => void;
  onClose: () => void;
}

export function EventDetails({
  event, units, categories, layers, statuses, canEdit, user, requests, internal, onRequested, onEdit, onDuplicate, onDeleted, onClose,
}: Props) {
  const [confirming, setConfirming] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [note, setNote] = useState('');
  // SharePoint version: the event's change log, asked for once when the window opens.
  const [history, setHistory] = useState<Change[]>([]);
  // A locked event: anyone but an administrator can only ask for it to be deleted.
  const askOnly = !!event?.locked && user?.role !== ADMIN;
  const pending = event ? requests.filter((request) => request.subject === 'מופע' && request.targetId === event.id && request.status === PENDING) : [];
  const category = event && categories.get(event.categoryId);
  const layer = event ? layers.get(event.layerId) : undefined;
  // A day of a holidays layer is only a name and dates.
  const holiday = layer?.kind === HOLIDAYS;
  // SharePoint version, system administrators only: the event as an Outlook (.ics) file.
  const outlook = FILE_ONLY && user?.role === ADMIN;
  const blocked = event ? blockedUnitIds(event).map((id) => unitName(units, id)) : [];
  // SharePoint version: the event's links (a holiday has none).
  const links = FILE_ONLY && !holiday ? linksOf(event) : [];

  useEffect(() => {
    setConfirming(false);
    setError(null);
    setNote('');
  }, [event]);

  const eventId = event?.id;
  useEffect(() => {
    setHistory([]);
    if (!FILE_ONLY || !eventId) return;
    let current = true;
    // Not there (or failed to load): the section is not shown.
    fetchEventHistory(eventId, internal).then(
      (entries) => current && setHistory(entries),
      () => undefined,
    );
    return () => {
      current = false;
    };
  }, [eventId, internal]);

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
          <p className="when">{eventWhen(event)}</p>
          {event.locked && (
            <p className="locked-line">
              <span className="lock-mark" />
              נעול על ידי מנהל מערכת
            </p>
          )}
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
                {/* Also an event whose layer was deleted: then it says so. */}
                <dt>{event.layerId ? 'שכבה' : 'מסגרת'}</dt>
                <dd>
                  <span
                    className="swatch"
                    style={{ background: safeColor(units.get(event.unitId)?.color) }}
                  />
                  {deletedOwner(event, units, layers) ?? unitPath(units, event.unitId)}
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
            {links.length > 0 && (
              <>
                <dt>קישורים</dt>
                <dd>
                  <ul className="event-links">
                    {links.map((link, index) => (
                      <li key={index}>
                        {/* Only an http/https address opens (one written into the file by hand otherwise is shown as text). */}
                        {/* An address without a name reads left to right, on one line (the full address in the tooltip). */}
                        {linkProblem(link) ? (
                          <span className={link.name ? undefined : 'link-address'} dir={link.name ? undefined : 'ltr'} title={link.url}>
                            {linkLabel(link)}
                          </span>
                        ) : (
                          <a
                            href={link.url}
                            target="_blank"
                            rel="noopener noreferrer"
                            title={link.url}
                            className={link.name ? undefined : 'link-address'}
                            dir={link.name ? undefined : 'ltr'}
                          >
                            {linkLabel(link)}
                          </a>
                        )}
                      </li>
                    ))}
                  </ul>
                </dd>
              </>
            )}
          </dl>
          {event.description && <p className="description">{event.description}</p>}
          <p className="stamp">
            {isRecent(event.updatedAt) && <span className="recent-mark" />}
            {event.version > 1 ? 'עודכן' : 'נוסף'} ב-{showStamp(event.updatedAt)} על ידי{' '}
            {event.updatedByName || event.updatedBy}
          </p>
          {history.length > 0 && (
            <section className="event-history" aria-label="היסטוריה">
              <h3>היסטוריה</h3>
              <ul>
                {history.map((change, index) => {
                  const moved = historyMoved(change);
                  return (
                    <li key={`${change.time}-${index}`}>
                      {historyLine(change)}
                      {moved && <small>{moved}</small>}
                    </li>
                  );
                })}
              </ul>
              <p className="history-note">ההיסטוריה נשמרת {HISTORY_DAYS} יום</p>
            </section>
          )}
          {error && <p className={errorClass(error)} role="alert">{error}</p>}
          {(canEdit || outlook) &&
            (canEdit && confirming ? (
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
                {canEdit && (
                  <>
                    <button type="button" className="primary" onClick={() => onEdit(event)}>
                      עריכה
                    </button>
                    <button type="button" onClick={() => onDuplicate(event)}>שכפול</button>
                    <button type="button" className="danger-outline" onClick={() => setConfirming(true)}>מחיקה</button>
                  </>
                )}
                {outlook && (
                  <button
                    type="button"
                    className="outlook-button"
                    onClick={() => downloadIcs(icsFileName(event.title), buildIcs([event], { units, layers, categories, statuses }))}
                  >
                    📅 הוספה ל-Outlook
                  </button>
                )}
              </footer>
            ))}
        </>
      )}
    </Modal>
  );
}
