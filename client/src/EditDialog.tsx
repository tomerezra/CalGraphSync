import { type FormEvent, type ReactNode, useState } from 'react';
import { safeColor } from './colors';
import { errorClass } from './notices';
import { confirmClose, Modal } from './Modal';
import { message as errorMessage } from './helpers';

export const DEFAULT_COLOR = '#1f6feb';
const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

/** The shared frame of the add/edit dialogs: save, cancel, and a two-step delete. */
export function EditDialog({ title, onSave, onDelete, countEvents, deleteWarning, deleteNote, saveLabel, dirty = false, shownInForm, onClose, onDone, children }: {
  title: string;
  /** A message the form already shows (no free colour, say): a save failing with it does not repeat it. */
  shownInForm?: string;
  /** Something in the form was changed: closing without saving asks first. */
  dirty?: boolean;
  /** The save button's label, when not "שמירה". */
  saveLabel?: string;
  onSave: () => Promise<unknown>;
  /** Absent when adding. Told whether the events counted below are to be deleted along with it. */
  onDelete?: (withEvents: boolean) => Promise<unknown>;
  /** How many events belong to what is deleted - asked before confirming, so they can go along with it. */
  countEvents?: () => Promise<number>;
  /** What to say before confirming the delete instead of the usual words (asked when "מחיקה" is clicked). */
  deleteWarning?: () => Promise<string>;
  /** Added after the words before confirming the delete ("" for nothing), asked when "מחיקה" is clicked. */
  deleteNote?: () => Promise<string>;
  onClose: () => void;
  onDone: () => void;
  children: ReactNode;
}) {
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [confirming, setConfirming] = useState(false);
  const [events, setEvents] = useState(0);
  const [warning, setWarning] = useState('');
  const [note, setNote] = useState('');

  async function confirmDelete() {
    setBusy(true);
    setError(null);
    try {
      setEvents(countEvents ? await countEvents() : 0);
      setWarning(deleteWarning ? await deleteWarning() : '');
      setNote(deleteNote ? await deleteNote() : '');
      setConfirming(true);
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  async function run(action: () => Promise<unknown>) {
    setBusy(true);
    setError(null);
    try {
      await action();
      onDone();
    } catch (err) {
      setError(message(err));
      setConfirming(false);
    } finally {
      setBusy(false);
    }
  }

  function submit(e: FormEvent) {
    e.preventDefault();
    run(onSave);
  }

  const close = () => confirmClose(dirty, onClose);

  return (
    <Modal open title={title} onClose={close}>
      <form className="form" onSubmit={submit}>
        {children}
        {error && error !== shownInForm && <p className={errorClass(error)} role="alert">{error}</p>}
        {confirming && onDelete ? (
          <footer>
            <span>
              {warning || (events > 0
                ? `למחוק לצמיתות? ${events === 1 ? 'המופע שלה יימחק' : `${events} המופעים שלה יימחקו`}, ואפשר להחזיר ${events === 1 ? 'אותו' : 'אותם'} רק משחזור גיבוי.`
                : 'למחוק לצמיתות?')}
              {note && ` ${note}`}
            </span>
            <button type="button" className="danger" disabled={busy} onClick={() => run(() => onDelete(events > 0))}>
              {events > 0 ? 'כן, למחוק הכל' : 'כן, למחוק'}
            </button>
            <button type="button" onClick={() => setConfirming(false)}>ביטול</button>
          </footer>
        ) : (
          <footer>
            <button type="submit" className="primary" disabled={busy}>{saveLabel ?? 'שמירה'}</button>
            <button type="button" onClick={close}>ביטול</button>
            {onDelete && (
              <button type="button" className="delete" disabled={busy} onClick={confirmDelete}>
                מחיקה
              </button>
            )}
          </footer>
        )}
      </form>
    </Modal>
  );
}

export function ColorField({ value, onChange }: { value: string; onChange: (color: string) => void }) {
  return (
    <label>
      צבע
      <input type="color" value={safeColor(value)} onChange={(e) => onChange(e.target.value)} />
    </label>
  );
}
