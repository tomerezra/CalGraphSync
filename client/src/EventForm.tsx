import { type FormEvent, useMemo, useState } from 'react';
import { ApiError, createEvent, fetchEvent, updateEvent } from './api';
import { Modal } from './Modal';
import {
  STATUSES,
  type CalendarEvent,
  type Category,
  type EventDraft,
  type EventFields,
  type Unit,
} from './types';
import { unitTree } from './units';

interface Props {
  draft: EventDraft;
  units: Unit[];
  /** Units the current user may put events in. */
  editableUnits: Set<string>;
  categories: Category[];
  onClose: () => void;
  onSaved: () => void;
}

const message = (error: unknown) => (error instanceof Error ? error.message : 'השמירה נכשלה');

function fieldsOf(event: EventFields): EventFields {
  const {
    title, startDate, endDate, startTime, endTime,
    unitId, categoryId, location, description, status, showInGraph,
  } = event;
  return {
    title, startDate, endDate, startTime, endTime,
    unitId, categoryId, location, description, status, showInGraph,
  };
}

export function EventForm({ draft, units, editableUnits, categories, onClose, onSaved }: Props) {
  const [form, setForm] = useState<EventFields>(() => fieldsOf(draft));
  const [version, setVersion] = useState(draft.version ?? 0);
  // In a new event the graph checkbox follows the dates (several days = shown) until the user sets it.
  const [graphChosen, setGraphChosen] = useState(!!draft.id);
  // Someone else's newer copy of this event, when our save was refused.
  const [conflict, setConflict] = useState<CalendarEvent | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  const unitOptions = useMemo(
    () => unitTree(units.filter((unit) => editableUnits.has(unit.id))),
    [units, editableUnits],
  );
  // Opened up front when there is something in it to see.
  const hasDetails =
    !!(form.startTime || form.location || form.description) || form.status !== STATUSES[0];

  const set = <K extends keyof EventFields>(key: K, value: EventFields[K]) =>
    setForm((current) => ({ ...current, [key]: value }));

  function setDates(changes: { startDate?: string; endDate?: string }) {
    setForm((current) => {
      const startDate = changes.startDate ?? current.startDate;
      const requestedEnd = changes.endDate ?? current.endDate;
      const endDate = requestedEnd < startDate ? startDate : requestedEnd;
      return {
        ...current,
        startDate,
        endDate,
        showInGraph: graphChosen ? current.showInGraph : startDate !== endDate,
      };
    });
  }

  async function save(baseVersion = version) {
    setBusy(true);
    setError(null);
    try {
      if (draft.id) await updateEvent(draft.id, { ...form, version: baseVersion });
      else await createEvent(form);
      onSaved();
    } catch (err) {
      if (draft.id && err instanceof ApiError && err.status === 409) {
        const latest = await fetchEvent(draft.id).catch(() => null);
        if (latest) setConflict(latest);
        else setError(message(err));
      } else {
        setError(message(err));
      }
    } finally {
      setBusy(false);
    }
  }

  function submit(e: FormEvent) {
    e.preventDefault();
    save();
  }

  function loadLatest(latest: CalendarEvent) {
    setForm(fieldsOf(latest));
    setVersion(latest.version);
    setConflict(null);
    setError(null);
  }

  return (
    <Modal open title={draft.id ? 'עריכת מופע' : 'מופע חדש'} onClose={onClose}>
      <form className="form" onSubmit={submit}>
        <label>
          כותרת
          <input value={form.title} onChange={(e) => set('title', e.target.value)} required />
        </label>
        <div className="row">
          <label>
            מתאריך
            <input
              type="date"
              value={form.startDate}
              onChange={(e) => setDates({ startDate: e.target.value })}
              required
            />
          </label>
          <label>
            עד תאריך
            <input
              type="date"
              value={form.endDate}
              min={form.startDate}
              onChange={(e) => setDates({ endDate: e.target.value })}
              required
            />
          </label>
        </div>
        <div className="row">
          <label>
            יחידה
            <select value={form.unitId} onChange={(e) => set('unitId', e.target.value)} required>
              {unitOptions.map(({ unit, depth }) => (
                <option key={unit.id} value={unit.id}>
                  {'   '.repeat(depth) + unit.name}
                </option>
              ))}
            </select>
          </label>
          <label>
            קטגוריה
            <select
              value={form.categoryId}
              onChange={(e) => set('categoryId', e.target.value)}
              required
            >
              {categories.map((category) => (
                <option key={category.id} value={category.id}>
                  {category.name}
                </option>
              ))}
            </select>
          </label>
        </div>

        <label className="checkbox">
          <input
            type="checkbox"
            checked={form.showInGraph}
            onChange={(e) => {
              setGraphChosen(true);
              set('showInGraph', e.target.checked);
            }}
          />
          הצגה בגרף השנתי
        </label>

        <details open={hasDetails}>
          <summary>פרטים נוספים</summary>
          <div className="form">
            <div className="row">
              <label>
                שעת התחלה
                <input
                  type="time"
                  value={form.startTime}
                  onChange={(e) => {
                    set('startTime', e.target.value);
                    if (!e.target.value) set('endTime', '');
                  }}
                />
              </label>
              <label>
                שעת סיום
                <input
                  type="time"
                  value={form.endTime}
                  disabled={!form.startTime}
                  onChange={(e) => set('endTime', e.target.value)}
                />
              </label>
            </div>
            <label>
              סטטוס
              <select value={form.status} onChange={(e) => set('status', e.target.value)}>
                {STATUSES.map((status) => (
                  <option key={status}>{status}</option>
                ))}
              </select>
            </label>
            <label>
              מיקום
              <input value={form.location} onChange={(e) => set('location', e.target.value)} />
            </label>
            <label>
              תיאור
              <textarea
                rows={3}
                value={form.description}
                onChange={(e) => set('description', e.target.value)}
              />
            </label>
          </div>
        </details>

        {conflict ? (
          <div className="error" role="alert">
            <p>
              המופע עודכן בינתיים על ידי {conflict.updatedBy}. אפשר לטעון את הגרסה העדכנית (השינויים
              שלך כאן יאבדו), או לשמור בכל זאת ולדרוס אותה.
            </p>
            <footer>
              <button type="button" onClick={() => loadLatest(conflict)} disabled={busy}>
                טעינת הגרסה העדכנית
              </button>
              <button type="button" onClick={() => save(conflict.version)} disabled={busy}>
                שמירה בכל זאת
              </button>
            </footer>
          </div>
        ) : (
          error && <p className="error" role="alert">{error}</p>
        )}

        <footer>
          <button type="submit" className="primary" disabled={busy || !!conflict}>שמירה</button>
          <button type="button" onClick={onClose}>ביטול</button>
        </footer>
      </form>
    </Modal>
  );
}
