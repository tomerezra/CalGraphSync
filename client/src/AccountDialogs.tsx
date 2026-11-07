import { type FormEvent, useState } from 'react';
import { changePassword, login, setUpSite, splitDataFile } from './api';
import { errorClass } from './notices';
import { confirmClose, Modal } from './Modal';
import { INITIAL_PASSWORD, type User } from './types';
import { message as errorMessage } from './helpers';

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

export function LoginDialog({ onClose, onLogin }: { onClose: () => void; onLogin: (user: User) => void }) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  async function submit(e: FormEvent) {
    e.preventDefault();
    setBusy(true);
    setError(null);
    try {
      onLogin(await login(username, password));
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Modal open title="התחברות" onClose={onClose}>
      <form className="form" onSubmit={submit}>
        <label>
          שם משתמש
          <input
            value={username}
            onChange={(e) => setUsername(e.target.value)}
            autoComplete="username"
            dir="ltr"
            required
          />
        </label>
        <label>
          סיסמה
          <input
            type="password"
            value={password}
            onChange={(e) => setPassword(e.target.value)}
            autoComplete="current-password"
            dir="ltr"
            required
          />
        </label>
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
        <footer>
          <button type="submit" className="primary" disabled={busy}>התחברות</button>
          <button type="button" onClick={onClose}>ביטול</button>
        </footer>
      </form>
    </Modal>
  );
}

/**
 * Changing one's password. With `initial`, the user is still on a password an administrator gave
 * (the initial one, or one set later): the current password is not asked for, and the window
 * cannot be closed, only the password chosen or the user logged out.
 */
export function PasswordDialog({ onClose, initial }: { onClose: () => void; initial?: { onLogout: () => void } }) {
  const [current, setCurrent] = useState(initial ? INITIAL_PASSWORD : '');
  const [next, setNext] = useState('');
  const [repeat, setRepeat] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  // Closing after typing asks first.
  const close = () => confirmClose(!!(next || repeat || (!initial && current)), onClose);

  async function submit(e: FormEvent) {
    e.preventDefault();
    if (next !== repeat) return setError('הסיסמאות החדשות אינן זהות');
    setBusy(true);
    setError(null);
    try {
      await changePassword(current, next);
      onClose();
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Modal open title={initial ? 'בחירת סיסמה אישית' : 'החלפת סיסמה'} onClose={initial ? initial.onLogout : close}>
      <form className="form" onSubmit={submit}>
        {initial && (
          <p className="locked-note">
            הסיסמה שלך נקבעה על ידי מנהל המערכת. כדי להמשיך יש לבחור סיסמה אישית.
          </p>
        )}
        {!initial && (
        <label>
          סיסמה נוכחית
          <input
            type="password"
            value={current}
            onChange={(e) => setCurrent(e.target.value)}
            autoComplete="current-password"
            dir="ltr"
            required
          />
        </label>
        )}
        <label>
          סיסמה חדשה (8 תווים לפחות)
          <input
            type="password"
            value={next}
            onChange={(e) => setNext(e.target.value)}
            autoComplete="new-password"
            dir="ltr"
            minLength={8}
            required
          />
        </label>
        <label>
          סיסמה חדשה שוב
          <input
            type="password"
            value={repeat}
            onChange={(e) => setRepeat(e.target.value)}
            autoComplete="new-password"
            dir="ltr"
            minLength={8}
            required
          />
        </label>
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
        <footer>
          <button type="submit" className="primary" disabled={busy}>שמירה</button>
          {initial ? (
            <button type="button" onClick={initial.onLogout}>התנתקות</button>
          ) : (
            <button type="button" onClick={close}>ביטול</button>
          )}
        </footer>
      </form>
    </Modal>
  );
}

/** First run of the file-only version: the folder has no data yet, so its first administrator is created. */
export function SetupDialog({ onDone }: { onDone: (user: User) => void }) {
  const [username, setUsername] = useState('');
  const [fullName, setFullName] = useState('');
  const [password, setPassword] = useState('');
  const [repeat, setRepeat] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  async function submit(e: FormEvent) {
    e.preventDefault();
    if (password !== repeat) return setError('הסיסמאות אינן זהות');
    setBusy(true);
    setError(null);
    try {
      onDone(await setUpSite({ username, fullName, password }));
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Modal open title="הגדרה ראשונה של האתר" onClose={() => {}}>
      <form className="form" onSubmit={submit}>
        <p className="hint">
          בתיקייה הזו עדיין אין נתונים. יוצרים עכשיו את מנהל המערכת הראשון; את שאר המשתמשים הוא יוסיף
          אחר כך במסך ההגדרות.
        </p>
        <label>
          שם מלא
          <input value={fullName} onChange={(e) => setFullName(e.target.value)} required />
        </label>
        <label>
          שם משתמש (באנגלית)
          <input value={username} onChange={(e) => setUsername(e.target.value)} dir="ltr" autoComplete="username" required />
        </label>
        <label>
          סיסמה (8 תווים לפחות)
          <input type="password" value={password} onChange={(e) => setPassword(e.target.value)} dir="ltr" autoComplete="new-password" minLength={8} required />
        </label>
        <label>
          סיסמה שוב
          <input type="password" value={repeat} onChange={(e) => setRepeat(e.target.value)} dir="ltr" autoComplete="new-password" minLength={8} required />
        </label>
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
        <footer>
          <button type="submit" className="primary" disabled={busy}>יצירת מנהל המערכת</button>
        </footer>
      </form>
    </Modal>
  );
}

/**
 * File-only version, after an update from a version that kept all the data in one file: an
 * administrator splits it into the new files before anyone can save again.
 */
export function SplitDialog({ onDone, onLater }: { onDone: () => void; onLater: () => void }) {
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  async function split() {
    setBusy(true);
    setError(null);
    try {
      await splitDataFile();
      onDone();
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Modal open title="עדכון קובצי הנתונים" onClose={onLater}>
      <div className="form">
        <p className="hint">
          בגרסה הזו הנתונים נשמרים בכמה קבצים במקום בקובץ אחד: קובץ הגדרות, קובץ לכל מסגרת שיש תחתיה
          מסגרות, וקובץ לשכבות. כך עורכים ממסגרות שונות לא שומרים לאותו קובץ, והשמירה מהירה יותר.
        </p>
        <p className="hint">
          העדכון לוקח כמה שניות. הקובץ הקיים נשמר כמו שהוא בשם <span dir="ltr">calendar-data-before-split.txt</span>.
          עד שהעדכון נעשה, אפשר לצפות באתר אבל לא לשמור בו. מי שהאתר פתוח אצלו צריך לרענן את העמוד אחרי העדכון.
        </p>
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
        <footer>
          <button type="button" className="primary" disabled={busy} onClick={split}>
            {busy ? 'מעדכן…' : 'עדכון עכשיו'}
          </button>
          <button type="button" onClick={onLater} disabled={busy}>לא עכשיו</button>
        </footer>
      </div>
    </Modal>
  );
}
