// Our own date and time fields (instead of Chrome's boxes, 2.11): typed text, cleaned and shown in
// full (02/11/2026, 09:30) on leaving the field or on Enter; an invalid value turns the field red
// with the error under it. The date field also has a button that opens a small calendar. The
// reading rules are in dateInput.ts.
import { type CSSProperties, type KeyboardEvent, useEffect, useId, useLayoutEffect, useRef, useState } from 'react';
import { flushSync } from 'react-dom';
import { pickerMove, pickerPlace, pickerWeeks, parseDateInput, parseTimeInput, type Read, shiftDayByMonths } from './dateInput';
import { israelIsoDate, showDate, showWeekdayDate } from './dates';
import { monthTitle } from './listView';

const WEEKDAYS = ['א', 'ב', 'ג', 'ד', 'ה', 'ו', 'ש'];

const today = () => israelIsoDate(Date.now());

/**
 * The typed text of a field and its error. `draft` is what was typed since the last time it was
 * read (null: show the stored value); the error stays until the text is read again.
 */
function useTypedField(
  value: string,
  read: (text: string) => Read,
  onChange: (value: string) => void,
  onInvalid: ((invalid: boolean) => void) | undefined,
) {
  const [draft, setDraft] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  // A new stored value (chosen here, moved by the form, or loaded again) replaces whatever was typed.
  useEffect(() => {
    setDraft(null);
    setError(null);
  }, [value]);
  const report = useRef(onInvalid);
  report.current = onInvalid;
  useEffect(() => report.current?.(error !== null), [error]);
  // A field that is gone (such as the hours of a holiday) holds nothing up.
  useEffect(() => () => report.current?.(false), []);

  /** Reads the typed text; true when it is valid (the stored value is then updated). */
  function commit() {
    if (draft === null) return error === null;
    const result = read(draft);
    if (result.error !== undefined) {
      setError(result.error);
      return false;
    }
    setDraft(null);
    setError(null);
    if (result.value !== value) onChange(result.value);
    return true;
  }

  /** Sets a valid value directly (a day chosen in the calendar). */
  function choose(next: string) {
    setDraft(null);
    setError(null);
    if (next !== value) onChange(next);
  }

  function reset() {
    setDraft(null);
    setError(null);
  }

  // Enter reads the text at once, so that a form sent by the same Enter gets the cleaned value; an
  // invalid value does not send it.
  function onEnter(e: KeyboardEvent<HTMLInputElement>) {
    if (e.key !== 'Enter') return;
    let valid = true;
    flushSync(() => {
      valid = commit();
    });
    if (!valid) e.preventDefault();
  }

  return { draft, setDraft, error, commit, choose, reset, onEnter };
}

interface DateFieldProps {
  label: string;
  /** YYYY-MM-DD, or '' for none. */
  value: string;
  /** Called with a valid date (or '' when the field may be empty and was emptied). */
  onChange: (value: string) => void;
  /** Empty is an error. */
  required?: boolean;
  /** Days before it are greyed out in the calendar and cannot be chosen there. */
  min?: string;
  /** Days after it are greyed out in the calendar and cannot be chosen there. */
  max?: string;
  /** Whether the field is red (saving waits until it is not). */
  onInvalid?: (invalid: boolean) => void;
  /**
   * The day whose month the calendar opens on while the field is empty or invalid (YYYY-MM-DD);
   * not given: today's month, as always.
   */
  openOn?: string;
}

/** The day the small calendar opens on: the field's own day, or else `openOn`, or else today. */
export const pickerStart = (value: string, openOn: string | undefined, now: string) => value || openOn || now;

export function DateField({ label, value, onChange, required = false, min, max, onInvalid, openOn }: DateFieldProps) {
  const id = useId();
  const field = useTypedField(value, (text) => parseDateInput(text, today(), required), onChange, onInvalid);
  const [open, setOpen] = useState(false);
  const wrap = useRef<HTMLDivElement>(null);
  const input = useRef<HTMLInputElement>(null);

  // A click anywhere outside the field and its calendar closes the calendar.
  useEffect(() => {
    if (!open) return;
    const outside = (e: MouseEvent) => {
      if (!wrap.current?.contains(e.target as Node)) setOpen(false);
    };
    document.addEventListener('mousedown', outside);
    return () => document.removeEventListener('mousedown', outside);
  }, [open]);

  function closePicker() {
    setOpen(false);
    input.current?.focus();
  }

  const errorId = `${id}-error`;
  return (
    <div
      className="typed-field"
      ref={wrap}
      // Leaving the field and its calendar (with Tab) closes the calendar.
      onBlur={(e) => {
        if (open && !wrap.current?.contains(e.relatedTarget as Node | null)) setOpen(false);
      }}
    >
      <label htmlFor={id}>{label}</label>
      <div className="date-field-box">
        <input
          id={id}
          ref={input}
          dir="ltr"
          className="typed-input"
          autoComplete="off"
          value={field.draft ?? (value ? showDate(value) : '')}
          onChange={(e) => field.setDraft(e.target.value)}
          onBlur={field.commit}
          onKeyDown={(e) => {
            if (e.key === 'Escape' && open) {
              e.preventDefault();
              e.stopPropagation();
              setOpen(false);
            }
            field.onEnter(e);
          }}
          aria-invalid={field.error ? true : undefined}
          aria-describedby={field.error ? errorId : undefined}
        />
        <button
          type="button"
          className="date-field-button"
          aria-label={`בחירת ${label} מלוח שנה`}
          aria-expanded={open}
          title="בחירה מלוח שנה"
          onClick={() => setOpen(!open)}
        >
          📅
        </button>
        {open && (
          <DatePicker
            // An empty or invalid field opens on today's month.
            value={field.error ? '' : value}
            openOn={openOn}
            min={min}
            max={max}
            label={label}
            onChoose={(day) => {
              field.choose(day);
              closePicker();
            }}
            onClose={closePicker}
          />
        )}
      </div>
      {field.error && (
        <p id={errorId} className="field-error">
          {field.error}
        </p>
      )}
    </div>
  );
}

interface PickerProps {
  value: string;
  openOn?: string;
  min?: string;
  max?: string;
  label: string;
  onChoose: (day: string) => void;
  onClose: () => void;
}

/**
 * The small calendar: Sunday first, month arrows only; today is marked and the chosen day
 * highlighted. Drawn inside the field (not in a portal), so it stays above an open dialog.
 */
function DatePicker({ value, openOn, min, max, label, onChoose, onClose }: PickerProps) {
  const now = today();
  // The day the keyboard is on; its month is the one shown.
  const [focus, setFocus] = useState(pickerStart(value, openOn, now));
  const grid = useRef<HTMLTableElement>(null);
  const box = useRef<HTMLDivElement>(null);
  const keyboard = useRef(true);
  // Opened under the field's right edge; when that would cross the window's left edge (a field on
  // the left of a dialog), it opens under the field's left edge instead.
  const [flip, setFlip] = useState(false);
  // Inside a window whose body scrolls (a stay's window, `.sd-body`), which would cut it: drawn over
  // the window instead (position: fixed), upward when there is no room below (pickerPlace), and kept
  // by its field as the body scrolls or the window changes size.
  const [fixed, setFixed] = useState<CSSProperties | null>(null);
  useLayoutEffect(() => {
    const picker = box.current;
    if (!picker) return;
    const field = picker.parentElement;
    if (field && picker.closest('.sd-body')) {
      const place = () => {
        const { top, left } = pickerPlace(
          field.getBoundingClientRect(),
          { width: picker.offsetWidth, height: picker.offsetHeight },
          { width: window.innerWidth, height: window.innerHeight },
        );
        setFixed({ position: 'fixed', top, left, right: 'auto', bottom: 'auto' });
      };
      place();
      // A month of six weeks is taller than one of five: placed again.
      const observer = new ResizeObserver(place);
      observer.observe(picker);
      window.addEventListener('scroll', place, true);
      window.addEventListener('resize', place);
      return () => {
        observer.disconnect();
        window.removeEventListener('scroll', place, true);
        window.removeEventListener('resize', place);
      };
    }
    const bounds = picker.closest('dialog')?.getBoundingClientRect() ?? { left: 0 };
    if (picker.getBoundingClientRect().left < bounds.left) setFlip(true);
  }, []);
  const month = focus.slice(0, 7);
  const blocked = (day: string) => (!!min && day < min) || (!!max && day > max);

  // The marked day takes the keyboard focus on opening and when the keys move it.
  useEffect(() => {
    if (keyboard.current) grid.current?.querySelector<HTMLButtonElement>('button[tabindex="0"]')?.focus();
  }, [focus]);

  function onKeyDown(e: KeyboardEvent<HTMLTableElement>) {
    const next = pickerMove(focus, e.key);
    if (next) {
      e.preventDefault();
      keyboard.current = true;
      setFocus(next);
    } else if (e.key === 'Enter' || e.key === ' ') {
      e.preventDefault();
      if (!blocked(focus)) onChoose(focus);
    }
  }

  function turn(by: number) {
    keyboard.current = false;
    setFocus(shiftDayByMonths(focus, by));
  }

  return (
    <div
      ref={box}
      className={flip ? 'date-picker flip' : 'date-picker'}
      style={fixed ?? undefined}
      role="dialog"
      aria-label={label}
      onKeyDown={(e) => {
        // Esc closes the calendar only, never the window around it.
        if (e.key === 'Escape') {
          e.preventDefault();
          e.stopPropagation();
          onClose();
        }
      }}
    >
      <div className="date-picker-head">
        <button type="button" aria-label="החודש הקודם" onClick={() => turn(-1)}>
          →
        </button>
        <strong aria-live="polite">{monthTitle(month)}</strong>
        <button type="button" aria-label="החודש הבא" onClick={() => turn(1)}>
          ←
        </button>
      </div>
      <table ref={grid} onKeyDown={onKeyDown}>
        <thead>
          <tr>
            {WEEKDAYS.map((letter) => (
              <th key={letter} scope="col">{letter}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {pickerWeeks(month).map((week, row) => (
            <tr key={row}>
              {week.map((day, column) =>
                day ? (
                  <td key={day}>
                    <button
                      type="button"
                      tabIndex={day === focus ? 0 : -1}
                      className={[day === now && 'today', day === value && 'chosen'].filter(Boolean).join(' ') || undefined}
                      aria-label={showWeekdayDate(day)}
                      aria-current={day === now ? 'date' : undefined}
                      aria-pressed={day === value}
                      aria-disabled={blocked(day) || undefined}
                      onClick={() => {
                        if (!blocked(day)) onChoose(day);
                      }}
                    >
                      {Number(day.slice(8))}
                    </button>
                  </td>
                ) : (
                  <td key={`blank-${column}`} />
                ),
              )}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

interface TimeFieldProps {
  label: string;
  /** HH:MM, or '' for no hours. */
  value: string;
  onChange: (value: string) => void;
  disabled?: boolean;
  /** An error from outside the field (such as an end time before the start), shown like its own. */
  problem?: string | null;
  onInvalid?: (invalid: boolean) => void;
}

/** A typed 24-hour time; no list. */
export function TimeField({ label, value, onChange, disabled = false, problem, onInvalid }: TimeFieldProps) {
  const id = useId();
  const field = useTypedField(value, parseTimeInput, onChange, onInvalid);
  // A field that cannot be used holds nothing up.
  useEffect(() => {
    if (disabled) field.reset();
  }, [disabled]);
  const shown = field.error ?? problem ?? null;
  const errorId = `${id}-error`;
  return (
    <div className="typed-field">
      <label htmlFor={id}>{label}</label>
      <input
        id={id}
        dir="ltr"
        className="typed-input"
        autoComplete="off"
        disabled={disabled}
        value={field.draft ?? value}
        onChange={(e) => field.setDraft(e.target.value)}
        onBlur={field.commit}
        onKeyDown={field.onEnter}
        aria-invalid={shown ? true : undefined}
        aria-describedby={shown ? errorId : undefined}
      />
      {shown && (
        <p id={errorId} className="field-error">
          {shown}
        </p>
      )}
    </div>
  );
}
