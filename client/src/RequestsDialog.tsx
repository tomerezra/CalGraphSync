import { useState } from 'react';
import { approveAllRequests, decideRequest } from './api';
import { formatDate } from './dates';
import { Modal } from './Modal';
import { ADMIN, type Category, type ChangeRequest, type Layer, PENDING, REJECTED, type Unit, type User } from './types';
import { unitPath } from './units';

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
}

const LABELS: Record<string, string> = {
  title: 'כותרת', startDate: 'מתאריך', endDate: 'עד תאריך', startTime: 'שעת התחלה', endTime: 'שעת סיום',
  unitId: 'מסגרת', layerId: 'שכבה', categoryId: 'קטגוריה', location: 'מיקום', description: 'תיאור',
  status: 'סטטוס', showInGraph: 'הצגה בגרף', blockedUnits: 'חסימה',
};

const stamp = new Intl.DateTimeFormat('he-IL', { dateStyle: 'short', timeStyle: 'short' });
const message = (error: unknown) => (error instanceof Error ? error.message : 'הפעולה נכשלה');

/**
 * Requests to change locked events. An administrator sees them all and decides; anyone else
 * sees their own and what became of them.
 */
export function RequestsDialog({ requests, user, units, categories, layers, onOpenEvent, onChanged, onClose }: Props) {
  const isAdmin = user.role === ADMIN;
  const [tab, setTab] = useState<'pending' | 'decided'>('pending');
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [summary, setSummary] = useState<string | null>(null);
  // The request being rejected, and the reason being typed for it.
  const [rejecting, setRejecting] = useState<{ id: string; reason: string } | null>(null);
  const [confirmAll, setConfirmAll] = useState(false);

  const pending = requests.filter((request) => request.status === PENDING);
  const decided = requests.filter((request) => request.status !== PENDING);
  const shown = tab === 'pending' ? pending : decided;
  const clean = pending.filter((request) => !request.warning).length;

  // A value as a person reads it: names instead of ids, dates as dates.
  function readable(key: string, value: unknown) {
    if (value === '' || value === undefined || value === null) return '—';
    if (key === 'startDate' || key === 'endDate') return formatDate(String(value));
    if (key === 'unitId') return unitPath(units, String(value));
    if (key === 'layerId') return layers.get(String(value))?.name ?? String(value);
    if (key === 'categoryId') return categories.get(String(value))?.name ?? String(value);
    if (key === 'showInGraph') return value ? 'כן' : 'לא';
    if (key === 'blockedUnits') {
      return String(value).split(',').filter(Boolean).map((id) => units.get(id)?.name ?? id).join(', ') || '—';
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

  const where = (request: ChangeRequest) =>
    request.layerId ? (layers.get(request.layerId)?.name ?? '') : unitPath(units, request.unitId);
  const dates = (request: ChangeRequest) =>
    request.startDate === request.endDate
      ? formatDate(request.startDate)
      : `${formatDate(request.startDate)} עד ${formatDate(request.endDate)}`;

  return (
    <Modal open title={isAdmin ? 'בקשות לשינוי מופעים נעולים' : 'הבקשות שלי'} onClose={onClose}>
      <div className="requests">
        <nav className="tabs" role="tablist">
          <button type="button" role="tab" aria-selected={tab === 'pending'} onClick={() => setTab('pending')}>
            ממתינות ({pending.length})
          </button>
          <button type="button" role="tab" aria-selected={tab === 'decided'} onClick={() => setTab('decided')}>
            הוחלטו בשבוע האחרון ({decided.length})
          </button>
        </nav>

        {isAdmin && tab === 'pending' && clean > 0 && (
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
                      const { approved, left } = await approveAllRequests();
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
        {error && <p className="error" role="alert">{error}</p>}

        {shown.length === 0 && (
          <p className="field-hint">{tab === 'pending' ? 'אין בקשות ממתינות.' : 'לא הוחלט על בקשות בשבוע האחרון.'}</p>
        )}
        <ul className="request-list">
          {shown.map((request) => (
            <li key={request.id} className="request">
              <header>
                <span className={`verb verb-${request.action}`}>{request.action === 'מחיקה' ? 'מחיקה' : 'שינוי'}</span>
                <button type="button" className="link" onClick={() => onOpenEvent(request.eventId)}>{request.title}</button>
                <small>{[where(request), dates(request)].filter(Boolean).join(' · ')}</small>
              </header>
              {request.action !== 'מחיקה' && (
                <ul className="request-changes">
                  {Object.keys(request.changes).map((key) => (
                    <li key={key}>
                      <b>{LABELS[key] ?? key}:</b> {readable(key, request.before[key])} ← {readable(key, request.changes[key])}
                    </li>
                  ))}
                </ul>
              )}
              {request.note && <p className="request-text">"{request.note}"</p>}
              <small>
                {isAdmin ? `${request.userName || request.user} · ` : ''}
                נשלחה {stamp.format(new Date(request.time))}
              </small>
              {request.warning && <p className="request-warning">⚠ {request.warning}</p>}

              {request.status !== PENDING && (
                <p className={`request-status status-${request.status}`}>
                  {request.status}
                  {request.decidedBy && ` על ידי ${request.decidedBy}`} · {stamp.format(new Date(request.decidedAt))}
                  {request.status === REJECTED && request.reason && <> · סיבה: {request.reason}</>}
                </p>
              )}

              {isAdmin && request.status === PENDING && (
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
                    {!request.warning?.includes('נמחק') && (
                      <button type="button" className="primary" disabled={busy} onClick={() => run(() => decideRequest(request.id, 'approve'))}>
                        אישור
                      </button>
                    )}
                    <button type="button" disabled={busy} onClick={() => setRejecting({ id: request.id, reason: '' })}>דחייה</button>
                    <button type="button" disabled={busy} onClick={() => run(() => decideRequest(request.id, 'handled'))} title="אחרי ששינית את המופע בעצמך">
                      סימון כמטופלת
                    </button>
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
