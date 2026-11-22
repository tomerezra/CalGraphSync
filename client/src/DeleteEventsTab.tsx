import { useEffect, useMemo, useState } from 'react';
import { deleteEvents, fetchAllEvents } from './api';
import { errorClass } from './notices';
import { type DeleteCriteria, eventsToDelete, hasCriteria, NO_CRITERIA } from './bulkDelete';
import { DateField } from './DateField';
import { showDateRange } from './dates';
import type { CalendarEvent, Category, Layer, Status, Unit } from './types';
import { unitTree } from './units';
import { ownerLabel } from './orphans';
import { message as errorMessage } from './helpers';

interface Props {
  units: Unit[];
  layers: Layer[];
  categories: Category[];
  statuses: Status[];
  onChanged: () => void;
}

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');
// More than this many are counted, not listed.
const LISTED = 200;

/** An administrator deletes many events at once, chosen by unit or layer, category, status and dates. */
export function DeleteEventsTab({ units, layers, categories, statuses, onChanged }: Props) {
  const [criteria, setCriteria] = useState<DeleteCriteria>(NO_CRITERIA);
  const [events, setEvents] = useState<CalendarEvent[] | null>(null);
  const [confirming, setConfirming] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [done, setDone] = useState<string | null>(null);

  const load = () => fetchAllEvents().then(setEvents, (err) => setError(message(err)));
  useEffect(() => {
    load();
  }, []);

  const set = (changes: Partial<DeleteCriteria>) => {
    setCriteria({ ...criteria, ...changes });
    setConfirming(false);
    setDone(null);
  };
  const unitsById = useMemo(() => new Map(units.map((unit) => [unit.id, unit])), [units]);
  const layersById = useMemo(() => new Map(layers.map((layer) => [layer.id, layer])), [layers]);
  const categoriesById = useMemo(() => new Map(categories.map((category) => [category.id, category])), [categories]);
  const matching = useMemo(
    () => (events ? eventsToDelete(events, units, criteria) : []).sort((a, b) => a.startDate.localeCompare(b.startDate)),
    [events, units, criteria],
  );
  const datesWrong = !!criteria.from && !!criteria.to && criteria.to < criteria.from;
  // A date field that is red (an invalid date typed): no list and no delete button until it is fixed.
  const [invalid, setInvalid] = useState({ from: false, to: false });
  const flag = (name: 'from' | 'to') => (bad: boolean) => {
    setInvalid((current) => (current[name] === bad ? current : { ...current, [name]: bad }));
    if (bad) setConfirming(false);
  };
  const datesInvalid = invalid.from || invalid.to;

  async function remove() {
    setBusy(true);
    setError(null);
    try {
      const { deleted } = await deleteEvents(matching.map((event) => event.id));
      setDone(deleted === 1 ? 'נמחק מופע אחד.' : `נמחקו ${deleted} מופעים.`);
      setConfirming(false);
      await load();
      onChanged();
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  const count = matching.length === 1 ? 'מופע אחד' : `${matching.length} מופעים`;

  return (
    <div className="panel">
      <header>
        <h2>מחיקת מופעים</h2>
      </header>
      <p className="hint">
        בוחרים תנאי אחד או יותר, בודקים את הרשימה ומוחקים. המחיקה כוללת גם מופעים נעולים, וכל מופע שנמחק נרשם
        ב"שינויים אחרונים". המופעים שנמחקו יועברו לסל המחזור שלך למשך 30 יום, ואפשר לשחזר אותם משם.
      </p>

      <div className="form delete-criteria">
        <label>
          שכבה או מסגרת
          <select value={criteria.where} onChange={(e) => set({ where: e.target.value })}>
            <option value="">הכל</option>
            {/* Layers always come before מסגרות. */}
            {layers.length > 0 && (
              <optgroup label="שכבות">
                {layers.map((layer) => (
                  <option key={layer.id} value={`layer:${layer.id}`}>{layer.name}</option>
                ))}
              </optgroup>
            )}
            <optgroup label="מסגרות">
              {unitTree(units).map(({ unit, depth }) => (
                <option key={unit.id} value={`unit:${unit.id}`}>
                  {' '.repeat(depth * 3)}{unit.name}
                </option>
              ))}
            </optgroup>
          </select>
        </label>
        {criteria.where.startsWith('unit:') && (
          <label className="checkbox">
            <input type="checkbox" checked={criteria.beneath} onChange={(e) => set({ beneath: e.target.checked })} />
            כולל המסגרות שמתחת
          </label>
        )}
        <label>
          קטגוריה
          <select value={criteria.categoryId} onChange={(e) => set({ categoryId: e.target.value })}>
            <option value="">הכל</option>
            {categories.map((category) => (
              <option key={category.id} value={category.id}>{category.name}</option>
            ))}
          </select>
        </label>
        <label>
          סטטוס
          <select value={criteria.status} onChange={(e) => set({ status: e.target.value })}>
            <option value="">הכל</option>
            {statuses.map((status) => (
              <option key={status.id} value={status.name}>{status.name}</option>
            ))}
          </select>
        </label>
        <DateField label="מתאריך" value={criteria.from} onChange={(from) => set({ from })} onInvalid={flag('from')} />
        <DateField label="עד תאריך" value={criteria.to} onChange={(to) => set({ to })} onInvalid={flag('to')} />
      </div>
      <p className="hint">בתאריכים נכללים רק מופעים שכולם בתוך הטווח, מהיום הראשון שלהם עד האחרון.</p>
      {datesWrong && !datesInvalid && <p className="error" role="alert">תאריך הסיום לפני תאריך ההתחלה.</p>}
      {error && <p className={errorClass(error)} role="alert">{error}</p>}
      {done && <p className="success" role="status">{done}</p>}

      {!events ? (
        <p className="hint">טוען מופעים…</p>
      ) : datesInvalid ? null : !hasCriteria(criteria) ? (
        <p className="hint">יש לבחור לפחות תנאי אחד.</p>
      ) : matching.length === 0 ? (
        <p className="hint">אין מופעים שעונים על התנאים.</p>
      ) : (
        <>
          <footer className="delete-bar">
            {confirming ? (
              <>
                <span>למחוק {count}? {matching.length === 1 ? 'הוא יועבר' : 'הם יועברו'} לסל המחזור למשך 30 יום.</span>
                <button type="button" className="danger" disabled={busy} onClick={remove}>כן, למחוק</button>
                <button type="button" onClick={() => setConfirming(false)}>ביטול</button>
              </>
            ) : (
              <button type="button" className="danger" onClick={() => setConfirming(true)}>מחיקת {count}</button>
            )}
          </footer>
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>כותרת</th>
                  <th>תאריכים</th>
                  <th>שכבה או מסגרת</th>
                  <th>קטגוריה</th>
                  <th>סטטוס</th>
                </tr>
              </thead>
              <tbody>
                {matching.slice(0, LISTED).map((event) => (
                  <tr key={event.id}>
                    <td>
                      {event.locked && <span className="lock-mark" role="img" aria-label="נעול" />}
                      {event.title}
                    </td>
                    <td>
                      {showDateRange(event.startDate, event.endDate)}
                    </td>
                    <td>{ownerLabel(event, unitsById, layersById)}</td>
                    <td>{categoriesById.get(event.categoryId)?.name ?? '—'}</td>
                    <td>{event.status || '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {matching.length > LISTED && <p className="hint">מוצגים {LISTED} הראשונים מתוך {matching.length}.</p>}
        </>
      )}
    </div>
  );
}
