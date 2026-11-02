import { useMemo, useState } from 'react';
import { addHolidays } from './api';
import { errorClass } from './notices';
import { holidaysOfYear } from './holidays';
import { Modal } from './Modal';
import type { Layer } from './types';
import { message as errorMessage } from './helpers';

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

/** Fills a holidays layer with a year's holidays, worked out in the browser. */
export function HolidaysDialog({ layer, onClose, onDone }: { layer: Layer; onClose: () => void; onDone: () => void }) {
  const thisYear = new Date().getFullYear();
  const [year, setYear] = useState(thisYear);
  const [busy, setBusy] = useState(false);
  const [result, setResult] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const days = useMemo(() => holidaysOfYear(year), [year]);

  async function add() {
    setBusy(true);
    setError(null);
    setResult(null);
    try {
      const { added, skipped } = await addHolidays(layer.id, days);
      setResult(
        added === 0
          ? `החגים של ${year} כבר נמצאים בשכבה. לא נוסף דבר.`
          : `נוספו ${added} חגים ומועדים לשנת ${year}.${skipped ? ` ${skipped} כבר היו בשכבה ולא נוספו שוב.` : ''}`,
      );
      onDone();
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Modal open title={`הוספת חגים ומועדים ל"${layer.name}"`} onClose={onClose}>
      <div className="form">
        <label>
          שנה
          <select value={year} onChange={(e) => setYear(Number(e.target.value))}>
            {[thisYear - 1, thisYear, thisYear + 1, thisYear + 2].map((option) => (
              <option key={option} value={option}>{option}</option>
            ))}
          </select>
        </label>
        <p className="field-hint">
          יתווספו {days.length} חגים, מועדים וימי זיכרון (לפי כללי ההזזה). חג שכבר נמצא בשכבה באותו תאריך
          לא יתווסף שוב. אחרי ההוספה אפשר לערוך, למחוק ולהוסיף ימים כמו כל מופע.
        </p>
        <ul className="holiday-preview">
          {days.map((day) => (
            <li key={`${day.title}-${day.startDate}`}>
              <span>{day.title}</span>
              <small>
                {day.startDate.split('-').reverse().join('.')}
                {day.endDate !== day.startDate && `–${day.endDate.split('-').reverse().join('.')}`}
              </small>
            </li>
          ))}
        </ul>
        {result && <p className="success" role="status">{result}</p>}
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
        <footer>
          <button type="button" className="primary" disabled={busy} onClick={add}>הוספה</button>
          <button type="button" onClick={onClose}>{result ? 'סגירה' : 'ביטול'}</button>
        </footer>
      </div>
    </Modal>
  );
}
