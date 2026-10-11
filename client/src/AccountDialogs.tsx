import { type FormEvent, useState } from 'react';
import { changePassword, login } from './api';
import { Modal } from './Modal';
import type { User } from './types';

const message = (error: unknown) => (error instanceof Error ? error.message : 'הפעולה נכשלה');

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
        {error && <p className="error" role="alert">{error}</p>}
        <footer>
          <button type="submit" className="primary" disabled={busy}>התחברות</button>
          <button type="button" onClick={onClose}>ביטול</button>
        </footer>
      </form>
    </Modal>
  );
}

export function PasswordDialog({ onClose }: { onClose: () => void }) {
  const [current, setCurrent] = useState('');
  const [next, setNext] = useState('');
  const [repeat, setRepeat] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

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
    <Modal open title="החלפת סיסמה" onClose={onClose}>
      <form className="form" onSubmit={submit}>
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
        {error && <p className="error" role="alert">{error}</p>}
        <footer>
          <button type="submit" className="primary" disabled={busy}>שמירה</button>
          <button type="button" onClick={onClose}>ביטול</button>
        </footer>
      </form>
    </Modal>
  );
}
