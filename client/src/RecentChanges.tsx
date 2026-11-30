import { useEffect, useMemo, useState } from 'react';
import { approvalSteps, createRequest, fetchRecycleBin, FILE_ONLY, isAncestorDuplicate, isBlockedError, isNeedsApproval, restoreDeleted } from './api';
import { approvalQuestion, blockedDatesRequest, errorClass, pastBlockQuestion } from './notices';
import { DAY_MS, israelIsoDate, showDateRange, showStamp, showTime, showWeekdayDate } from './dates';
import { filterPeople, filterPerson, keptPerson } from './changePeople';
import { Modal } from './Modal';
import type { Change, ChangeRequest, DeletedEvent, Layer, Location, Unit, User } from './types';
import { unitTree } from './units';
import { ownerLabel } from './orphans';
import { changedLabels } from './eventHistory';
import { CHANGE_RANGES, changesWithin, rangeTitle, RECENT_DAYS } from './recentRange';
import { changeLook, isPlanApproval, PLAN_APPROVAL_VERB, VERBS } from './changeLook';
import { DRAFT_APPROVED } from './occupancyRules';

export { RECENT_DAYS };

/** Whether an ISO timestamp falls within the last RECENT_DAYS days. */
export function isRecent(timestamp: string) {
  return Date.now() - Date.parse(timestamp) < RECENT_DAYS * DAY_MS;
}

interface Props {
  changes: Change[];
  units: Map<string, Unit>;
  layers: Map<string, Layer>;
  onOpen: (eventId: string) => void;
  onClose: () => void;
  /** Logged in (SharePoint version): the recycle bin of the events this user deleted is offered too. */
  showRecycleBin: boolean;
  /** An event was restored from the recycle bin. */
  onRestored: () => void;
  /** Logged in (SharePoint version): whether a change is new since the user's last visit, to tag it "חדש". */
  isNew?: (change: Change) => boolean;
  /** The logged-in user is an administrator: restores past the same event in a unit above, when confirmed. */
  isAdmin?: boolean;
  /** SharePoint version: how far back to look can be chosen (the server version lists the last week only). */
  offerRanges?: boolean;
  /** The logged-in user, and the requests they see: whether a restore needs approval, and replaces a pending request. */
  currentUser?: User | null;
  requests?: ChangeRequest[];
  /** SharePoint version: the places of the list (restoring an event booked at one needs approval). */
  locations?: Location[];
}


function dateRange({ startDate, endDate }: { startDate: string; endDate: string }) {
  if (!startDate) return '';
  return showDateRange(startDate, endDate);
}

export function RecentChanges({ changes: allChanges, units, layers, onOpen, onClose, showRecycleBin, onRestored, isNew, isAdmin = false, offerRanges = false, currentUser = null, requests = [], locations = [] }: Props) {
  const [tab, setTab] = useState<'changes' | 'bin'>('changes');
  // How far back to look: a week each time the window opens (not kept).
  const [range, setRange] = useState<number>(RECENT_DAYS);
  const changes = useMemo(() => changesWithin(allChanges, range), [allChanges, range]);
  // Filters: a unit (with the units beneath it) or a layer, what was done, and by whom.
  const [where, setWhere] = useState('');
  const [action, setAction] = useState('');
  const [user, setUser] = useState('');
  const tree = useMemo(() => unitTree([...units.values()]), [units]);
  // Who did it, by full name (the username for entries from before full names were kept, of a user since deleted).
  const nameOf = (change: Change) => change.userName || change.user;
  // An approved request's change is listed under the editor who asked (see filterPerson).
  const people = useMemo(() => filterPeople(changes), [changes]);
  const shown = useMemo(() => {
    const [kind, id] = where.split(':');
    const unitIds = new Set(kind === 'unit' ? [id] : []);
    for (const { unit } of tree) if (unitIds.has(unit.parentId)) unitIds.add(unit.id);
    return changes.filter(
      (change) =>
        (kind !== 'unit' || (!change.layerId && unitIds.has(change.unitId))) &&
        (kind !== 'layer' || change.layerId === id) &&
        (!action || change.action === action) &&
        (!user || filterPerson(change).username === user),
    );
  }, [changes, tree, where, action, user]);
  const filtered = !!(where || action || user);
  // A new range keeps the "מי ביצע" choice only while that person still has changes in it.
  const chooseRange = (days: number) => {
    setRange(days);
    setUser(keptPerson(user, changesWithin(allChanges, days)));
  };

  // Newest first, grouped under the day (in Israel) they happened.
  const days: { label: string; items: Change[] }[] = [];
  for (const change of shown) {
    const label = showWeekdayDate(israelIsoDate(change.time));
    if (days.at(-1)?.label !== label) days.push({ label, items: [] });
    days.at(-1)!.items.push(change);
  }

  return (
    <Modal open title={showRecycleBin && tab === 'bin' ? 'סל מחזור' : rangeTitle(range)} onClose={onClose}>
      {showRecycleBin && (
        <nav className="tabs" role="tablist">
          <button type="button" role="tab" aria-selected={tab === 'changes'} onClick={() => setTab('changes')}>שינויים</button>
          <button type="button" role="tab" aria-selected={tab === 'bin'} onClick={() => setTab('bin')}>סל מחזור</button>
        </nav>
      )}
      {showRecycleBin && tab === 'bin' ? (
        <RecycleBin units={units} layers={layers} onRestored={onRestored} isAdmin={isAdmin} currentUser={currentUser} requests={requests} locations={locations} />
      ) : (
      <>
      {offerRanges && (
        <div className="segmented change-range" role="group" aria-label="תקופה">
          {CHANGE_RANGES.map((option) => (
            <button key={option.days} type="button" aria-pressed={range === option.days} onClick={() => chooseRange(option.days)}>
              {option.label}
            </button>
          ))}
        </div>
      )}
      <div className="change-filters">
        <select aria-label="שכבה או מסגרת" value={where} onChange={(e) => setWhere(e.target.value)}>
          <option value="">כל השכבות והמסגרות</option>
          {/* Layers always come before מסגרות. */}
          {layers.size > 0 && (
            <optgroup label="שכבות">
              {[...layers.values()].map((layer) => (
                <option key={layer.id} value={`layer:${layer.id}`}>{layer.name}</option>
              ))}
            </optgroup>
          )}
          <optgroup label="מסגרות">
            {tree.map(({ unit, depth }) => (
              <option key={unit.id} value={`unit:${unit.id}`}>{' '.repeat(depth * 3)}{unit.name}</option>
            ))}
          </optgroup>
        </select>
        <select aria-label="פעולה" value={action} onChange={(e) => setAction(e.target.value)}>
          <option value="">כל הפעולות</option>
          {Object.entries(VERBS).map(([key, verb]) => (
            <option key={key} value={key}>{verb}</option>
          ))}
          {/* SharePoint version: a draft's approval, once there is one. */}
          {(action === DRAFT_APPROVED || allChanges.some(isPlanApproval)) && <option value={DRAFT_APPROVED}>{PLAN_APPROVAL_VERB}</option>}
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
              {day.items.map((change, index) => {
                const look = changeLook(change, units, layers);
                return (
                <li key={`${change.time}-${index}`} className={`change ${look.gone ? 'gone' : ''}`}>
                  <span className={`verb ${look.verbClass}`}>{look.verb}</span>
                  <div>
                    <span className="change-title">
                      {change.exists ? (
                        <button type="button" className="link" onClick={() => onOpen(change.eventId)}>
                          {change.title}
                        </button>
                      ) : (
                        <span className="title">{change.title}</span>
                      )}
                      {isNew?.(change) && <span className="new-tag">חדש</span>}
                    </span>
                    {look.meta && <small>{look.meta}</small>}
                    {change.changed.length > 0 && <small>שונו: {changedLabels(change.changed).join(', ')}</small>}
                    {change.previousDates && (
                      <small className="previous">התאריך הקודם: {dateRange(change.previousDates)}</small>
                    )}
                    <small>
                      {showTime(change.time)} · {nameOf(change)}
                      {change.approvedFor && ` (אישור בקשה של ${change.approvedForName || change.approvedFor})`}
                    </small>
                  </div>
                </li>
                );
              })}
            </ul>
          </section>
        ))}
      </div>
      </>
      )}
    </Modal>
  );
}

/** The events the logged-in user deleted in the last 30 days - only theirs - each with a restore button. */
function RecycleBin({ units, layers, onRestored, isAdmin, currentUser: user, requests, locations }: {
  units: Map<string, Unit>; layers: Map<string, Layer>; onRestored: () => void; isAdmin: boolean;
  currentUser: User | null; requests: ChangeRequest[]; locations: Location[];
}) {
  const [records, setRecords] = useState<DeletedEvent[] | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [done, setDone] = useState<string | null>(null);

  const load = () => fetchRecycleBin().then(setRecords, (e: Error) => setError(e.message));
  useEffect(() => {
    load();
  }, []);

  /** `confirmDuplicate`: the same event in a unit above was confirmed (an administrator's restore goes ahead). */
  async function restore(record: DeletedEvent, confirmDuplicate = false) {
    setBusy(true);
    setError(null);
    setDone(null);
    try {
      await restoreDeleted(record.event.id, confirmDuplicate);
      setDone(`המופע "${record.event.title}" שוחזר.`);
      onRestored();
      await load();
    } catch (e) {
      const text = e instanceof Error ? e.message : 'השחזור נכשל';
      // The question before an "אישור" request, and that it replaces the user's pending one.
      const approval = approvalQuestion(requests, record.event.id, user?.username);
      // As when adding an event: blocked dates are asked of whoever set the block (of administrators
      // when a twin is above) - or, when the restore needs approval too (SharePoint version, as the
      // form works it out), sent as one "אישור" request, the block its first step; the same event in
      // a unit above - restored anyway by an administrator, sent for approval by an editor. Until
      // decided, the event stays in the recycle bin.
      if (isBlockedError(e)) {
        const needsApproval = FILE_ONLY && !!user && approvalSteps(user, [...units.values()], null, record.event, locations).length > 0;
        if (window.confirm(pastBlockQuestion(text, needsApproval, approval, 'לשחזור'))) await ask(record, blockedDatesRequest(needsApproval));
        else setError(text);
      } else if (isAncestorDuplicate(e)) {
        if (!window.confirm(isAdmin ? `${text} להמשיך?` : `${text}\nלשלוח בקשה לאישור מנהל מערכת?`)) setError(text);
        else if (isAdmin) await restore(record, true);
        else await ask(record, 'כפילות');
      } else if (isNeedsApproval(e)) {
        // A מסגרת that needs approval (SharePoint version): as when adding an event there.
        if (window.confirm(`${text}\n${approval}`)) await ask(record, 'אישור');
        else setError(text);
      } else {
        setError(text);
      }
    } finally {
      setBusy(false);
    }
  }

  async function ask(record: DeletedEvent, subject: 'חסימה' | 'כפילות' | 'אישור') {
    try {
      await createRequest({ subject, action: 'שחזור', targetId: record.event.id, note: '' });
      setDone(`הבקשה לשחזור המופע "${record.event.title}" נשלחה לאישור. אפשר לעקוב אחריה בכפתור "בקשות", בלשונית "נשלחו".`);
      onRestored();
    } catch (e) {
      setError(e instanceof Error ? e.message : 'שליחת הבקשה נכשלה');
    }
  }

  return (
    <div className="changes">
      <p className="when">מופעים שמחקת ב-30 הימים האחרונים. כל משתמש רואה כאן רק את מה שהוא עצמו מחק.</p>
      {done && <p className="success" role="status">{done}</p>}
      {error && <p className={errorClass(error)} role="alert">{error}</p>}
      {records?.length === 0 && <p className="when">סל המחזור ריק.</p>}
      <ul>
        {records?.map((record) => (
          <li key={record.event.id} className="change">
            <span className="verb verb-מחיקה">{VERBS['מחיקה']}</span>
            <div>
              <span className="title">{record.event.title}</span>
              <small>
                {[
                  ownerLabel(record.event, units, layers),
                  dateRange(record.event),
                ].filter(Boolean).join(' · ')}
              </small>
              <small>נמחק ב-{showStamp(record.deletedAt)}</small>
            </div>
            <button type="button" disabled={busy} onClick={() => restore(record)}>שחזור</button>
          </li>
        ))}
      </ul>
    </div>
  );
}
