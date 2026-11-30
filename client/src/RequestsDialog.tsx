import { useEffect, useRef, useState } from 'react';
import { approveAllRequests, decideRequest, fetchStays, FILE_ONLY } from './api';
import { errorClass } from './notices';
import { israelIsoDate, showDate, showDateRange, showStamp } from './dates';
import { confirmClose, Modal } from './Modal';
import { ADMIN, type Category, type ChangeRequest, type Layer, PENDING, REJECTED, type Unit, type User } from './types';
import { ownerLabel, unitName } from './orphans';
import { message as errorMessage } from './helpers';
import { linksReadable } from './links';
import { requestLevel, shownChanges } from './requestsList';
import { requestDeletionNote } from './occupancyRules';
import type { Stay } from './types';

interface Props {
  requests: ChangeRequest[];
  user: User;
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  layers: Map<string, Layer>;
  /** Opens the event a request is about. */
  onOpenEvent: (eventId: string) => void;
  /** Something was decided: the requests and the events are to be loaded again. */
  onChanged: () => void;
  onClose: () => void;
  /** A request to open on (from "לוח מיקומים"): its direction and tab, scrolled to and marked. */
  focusId?: string;
}

const UNIT_LABELS: Record<string, string> = {
  name: 'שם', parentId: 'מסגרת אב', color: 'צבע', order: 'סדר תצוגה', icon: 'סמל',
};
const LABELS: Record<string, string> = {
  title: 'כותרת', startDate: 'מתאריך', endDate: 'עד תאריך', startTime: 'שעת התחלה', endTime: 'שעת סיום',
  unitId: 'מסגרת', layerId: 'שכבה', categoryId: 'קטגוריה', location: 'מיקום', description: 'תיאור',
  status: 'סטטוס', showInGraph: 'הצגה בגרף', blockedUnits: 'חסימה', internal: 'מופע פנימי', links: 'קישורים',
  // SharePoint version: "פנימי" and the parent level as one field (see shownChanges).
  audience: 'למי מוצג',
};

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

/** What a request asks for, in a word or two. */
function kindOf(request: ChangeRequest) {
  if (request.subject === 'מסגרת') {
    return request.action === 'הוספה' ? 'מסגרת חדשה' : request.action === 'מחיקה' ? 'מחיקת מסגרת' : 'שינוי מסגרת';
  }
  // An event of a מסגרת that needs approval (where it stands - in the request's step note).
  if (request.subject === 'אישור') {
    return { 'הוספה': 'מופע חדש לאישור', 'עדכון': 'שינוי מופע לאישור', 'מחיקה': 'מחיקת מופע לאישור', 'שחזור': 'שחזור מופע לאישור' }[request.action];
  }
  if (request.subject === 'חסימה' && request.action === 'שחזור') return 'שחזור מופע בתאריכים חסומים';
  if (request.subject === 'כפילות' && request.action === 'שחזור') return 'שחזור מופע שקיים גם במסגרת שמעל';
  if (request.subject === 'חסימה') return request.action === 'הוספה' ? 'מופע בתאריכים חסומים' : 'הזזה לתאריכים חסומים';
  // The same event is in a unit above (where - in the request's warning).
  if (request.subject === 'כפילות') return request.action === 'הוספה' ? 'מופע שקיים גם במסגרת שמעל' : 'שינוי שיוצר כפילות עם מסגרת שמעל';
  return request.action === 'מחיקה' ? 'מחיקת מופע' : 'שינוי מופע';
}

/**
 * A request sent to the editors of a blocking unit, or (an "אישור" request) waiting for the editors
 * of a מסגרת at its step - which an administrator can decide too - not while only an administrator
 * can decide it (a twin added above since, or a מסגרת with no active editor, say): then it is theirs.
 */
export const toEditors = (request: ChangeRequest) =>
  ((request.subject === 'חסימה' && !!request.toUnit) || request.subject === 'אישור') && !request.adminOnly;

/**
 * Requests waiting for a decision, by direction. An editor sees those that came to them (an event
 * in dates their unit blocked) and those they sent. An administrator sees those for them (locked
 * events, units, blocks from several units) and those sent to the editors of a blocking unit,
 * which they can decide too.
 */
export function RequestsDialog({ requests, user, units, categories, layers, onOpenEvent, onChanged, onClose, focusId }: Props) {
  const isAdmin = user.role === ADMIN;
  const directions = isAdmin
    ? [
        { id: 'mine', label: 'אליי', test: (request: ChangeRequest) => !toEditors(request) },
        { id: 'others', label: 'לגורמים אחרים', test: toEditors },
      ]
    : [
        { id: 'received', label: 'התקבלו', test: (request: ChangeRequest) => request.user !== user.username },
        { id: 'sent', label: 'נשלחו', test: (request: ChangeRequest) => request.user === user.username },
      ];
  // Opens where something waits for a decision; failing that, where something is pending at all.
  const focused = requests.find((request) => request.id === focusId);
  const [direction, setDirection] = useState(
    () => (focused && directions.find((entry) => entry.test(focused))?.id)
      ?? directions.find((entry) => requests.some((request) => entry.test(request) && request.status === PENDING && request.canDecide))?.id
      ?? directions.find((entry) => requests.some((request) => entry.test(request) && request.status === PENDING))?.id
      ?? directions[0].id,
  );
  const inDirection = requests.filter(directions.find((entry) => entry.id === direction)!.test);
  const [tab, setTab] = useState<'pending' | 'decided'>(focused && focused.status !== PENDING ? 'decided' : 'pending');
  const focusedItem = useRef<HTMLLIElement>(null);
  // In braces: what scrollIntoView answers (a promise, in newer browsers) must not become the effect's cleanup.
  useEffect(() => {
    focusedItem.current?.scrollIntoView({ block: 'center' });
  }, []);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [summary, setSummary] = useState<string | null>(null);
  // The request being rejected, and the reason being typed for it.
  const [rejecting, setRejecting] = useState<{ id: string; reason: string } | null>(null);
  const [confirmAll, setConfirmAll] = useState(false);

  // SharePoint version, "תעסוקה": a request to delete a מסגרת that the administrator decides shows
  // what the deletion does to its stays (the note of the direct delete). Read once, when there is one;
  // if reading fails, no note is shown.
  const unitDeletes = isAdmin && FILE_ONLY
    && requests.some((request) => request.status === PENDING && request.canDecide
      && request.subject === 'מסגרת' && request.action === 'מחיקה');
  const [stays, setStays] = useState<Stay[]>([]);
  useEffect(() => {
    if (!unitDeletes) return;
    let live = true;
    fetchStays().then((list) => live && setStays(list), () => {});
    return () => {
      live = false;
    };
  }, [unitDeletes, requests]);
  const today = israelIsoDate(new Date());

  const pending = inDirection.filter((request) => request.status === PENDING);
  const decided = inDirection.filter((request) => request.status !== PENDING);
  const shown = tab === 'pending' ? pending : decided;
  const decidable = pending.filter((request) => request.canDecide);
  const clean = decidable.filter((request) => !request.warning).length;

  // A value as a person reads it: names instead of ids, dates as dates.
  function readable(key: string, value: unknown, unit: boolean) {
    if (key === 'links') return linksReadable(value);
    if (value === '' || value === undefined || value === null) return unit && key === 'parentId' ? 'ללא (מסגרת עליונה)' : '—';
    if (unit && key === 'parentId') return ownerLabel({ unitId: String(value) }, units, layers);
    if (unit && key === 'icon') return 'תמונה';
    if (unit && key === 'color') return <span className="swatch" style={{ background: String(value) }} title={String(value)} />;
    if (key === 'startDate' || key === 'endDate') return showDate(String(value));
    if (key === 'unitId') return ownerLabel({ unitId: String(value) }, units, layers);
    if (key === 'layerId') return ownerLabel({ layerId: String(value) }, units, layers);
    if (key === 'categoryId') return categories.get(String(value))?.name ?? String(value);
    if (key === 'showInGraph' || key === 'internal') return value ? 'כן' : 'לא';
    if (key === 'blockedUnits') {
      return String(value).split(',').filter(Boolean).map((id) => unitName(units, id)).join(', ') || '—';
    }
    return String(value);
  }

  async function run(action: () => Promise<unknown>) {
    setBusy(true);
    setError(null);
    setSummary(null);
    try {
      await action();
      onChanged();
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  const where = (request: ChangeRequest) => {
    if (request.subject === 'מסגרת') {
      // For a new unit, where it is to go; for another, the unit itself.
      return request.action === 'הוספה'
        ? (ownerLabel({ unitId: request.unitId }, units, layers) ? `תחת ${ownerLabel({ unitId: request.unitId }, units, layers)}` : 'מסגרת עליונה')
        : ownerLabel({ unitId: request.unitId }, units, layers);
    }
    return ownerLabel(request, units, layers);
  };
  const dates = (request: ChangeRequest) =>
    !request.startDate ? '' : showDateRange(request.startDate, request.endDate);

  return (
    <Modal open title="בקשות" onClose={() => confirmClose(!!rejecting?.reason, onClose)}>
      <div className="requests">
        <nav className="tabs directions" role="tablist">
          {directions.map((entry) => {
            const waiting = requests.filter((request) => entry.test(request) && request.status === PENDING).length;
            return (
              <button key={entry.id} type="button" role="tab" aria-selected={direction === entry.id} onClick={() => setDirection(entry.id)}>
                {entry.label}
                {waiting > 0 && <span className="count">{waiting}</span>}
              </button>
            );
          })}
        </nav>
        <nav className="tabs" role="tablist">
          <button type="button" role="tab" aria-selected={tab === 'pending'} onClick={() => setTab('pending')}>
            ממתינות ({pending.length})
          </button>
          <button type="button" role="tab" aria-selected={tab === 'decided'} onClick={() => setTab('decided')}>
            הוחלטו בשבוע האחרון ({decided.length})
          </button>
        </nav>

        {tab === 'pending' && clean > 0 && (
          <div className="requests-bar">
            {confirmAll ? (
              <>
                <span>לאשר {clean === 1 ? 'בקשה אחת' : `${clean} בקשות`}? בקשות עם אזהרה יישארו להחלטה.</span>
                <button
                  type="button"
                  className="primary"
                  disabled={busy}
                  onClick={() =>
                    run(async () => {
                      const { approved, left } = await approveAllRequests(decidable.map((request) => request.id));
                      setConfirmAll(false);
                      setSummary(`אושרו ${approved}${left ? `, נשארו ${left} להחלטה` : ''}.`);
                    })
                  }
                >
                  כן, לאשר
                </button>
                <button type="button" onClick={() => setConfirmAll(false)}>ביטול</button>
              </>
            ) : (
              <button type="button" className="primary" onClick={() => setConfirmAll(true)}>אשר הכל</button>
            )}
          </div>
        )}
        {summary && <p className="success" role="status">{summary}</p>}
        {error && <p className={errorClass(error)} role="alert">{error}</p>}

        {shown.length === 0 && (
          <p className="field-hint">{tab === 'pending' ? 'אין בקשות ממתינות.' : 'לא הוחלט על בקשות בשבוע האחרון.'}</p>
        )}
        <ul className="request-list">
          {shown.map((request) => (
            <li
              key={request.id}
              ref={request.id === focusId ? focusedItem : undefined}
              className={request.id === focusId ? 'request request-focused' : 'request'}
            >
              <header>
                <span className={`verb verb-${request.action}`}>{kindOf(request)}</span>
                {request.subject === 'מופע' || (['חסימה', 'כפילות', 'אישור'].includes(request.subject) && request.action === 'עדכון')
                  || (request.subject === 'אישור' && request.action === 'מחיקה') ? (
                  <button type="button" className="link" onClick={() => onOpenEvent(request.targetId)}>{request.title}</button>
                ) : (
                  <b>{request.title}</b>
                )}
                <small>{[where(request), dates(request)].filter(Boolean).join(' · ')}</small>
              </header>
              {request.blockedBy && <p className="request-warning-plain">⛔ חסום בגלל: {request.blockedBy}</p>}
              {request.stepNote && <p className="request-step">{request.stepNote}</p>}
              {shownChanges(request, FILE_ONLY).length > 0 && (
                <ul className="request-changes">
                  {shownChanges(request, FILE_ONLY).map((key) => {
                    const unit = request.subject === 'מסגרת';
                    const level = !unit && key === 'audience';
                    return (
                      <li key={key}>
                        <b>{(unit ? UNIT_LABELS : LABELS)[key] ?? key}:</b>{' '}
                        {['הוספה', 'שחזור'].includes(request.action)
                          ? null
                          : <>{level ? requestLevel(request, 'before', units) : readable(key, request.before[key], unit)} ← </>}
                        {level ? requestLevel(request, 'after', units) : readable(key, request.changes[key], unit)}
                      </li>
                    );
                  })}
                </ul>
              )}
              {request.note && <p className="request-text">"{request.note}"</p>}
              <small>
                {request.user !== user.username ? `${request.userName || request.user} · ` : ''}
                נשלחה {showStamp(request.time)}
              </small>
              {request.warning && <p className="request-warning">⚠ {request.warning}</p>}
              {request.canDecide && request.status === PENDING && unitDeletes && requestDeletionNote(request, stays, today) && (
                <p className="request-step">{requestDeletionNote(request, stays, today)}</p>
              )}

              {request.status !== PENDING && (
                <p className={`request-status status-${request.status}`}>
                  {request.status}
                  {request.decidedBy && ` על ידי ${request.decidedByName || request.decidedBy}`} · {showStamp(request.decidedAt)}
                  {request.status === REJECTED && request.reason && <> · סיבה: {request.reason}</>}
                </p>
              )}

              {request.canDecide && request.status === PENDING && (
                rejecting?.id === request.id ? (
                  <footer>
                    <input
                      placeholder="סיבת הדחייה (לא חובה)"
                      value={rejecting.reason}
                      onChange={(e) => setRejecting({ id: request.id, reason: e.target.value })}
                    />
                    <button
                      type="button"
                      className="danger"
                      disabled={busy}
                      onClick={() => run(async () => {
                        await decideRequest(request.id, 'reject', rejecting.reason);
                        setRejecting(null);
                      })}
                    >
                      דחייה
                    </button>
                    <button type="button" onClick={() => setRejecting(null)}>ביטול</button>
                  </footer>
                ) : (
                  <footer>
                    {!/נמחק/.test(request.warning ?? '') && (
                      <button type="button" className="primary" disabled={busy} onClick={() => run(() => decideRequest(request.id, 'approve'))}>
                        אישור
                      </button>
                    )}
                    <button type="button" disabled={busy} onClick={() => setRejecting({ id: request.id, reason: '' })}>דחייה</button>
                  </footer>
                )
              )}
            </li>
          ))}
        </ul>
      </div>
    </Modal>
  );
}
