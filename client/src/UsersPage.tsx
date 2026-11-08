import { type FormEvent, useCallback, useEffect, useMemo, useState } from 'react';
import { createUser, deleteUser, FILE_ONLY, fetchUsers, updateUser } from './api';
import { errorClass } from './notices';
import { confirmClose, Modal } from './Modal';
import { ADMIN, EDITOR, INITIAL_PASSWORD, type Unit, type User, type UserInput } from './types';
import { unitTree } from './units';
import { ownerLabel } from './orphans';
import { showStamp } from './dates';
import { message as errorMessage } from './helpers';

interface Props {
  units: Unit[];
  currentUser: User;
}

const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

const EMPTY: UserInput = {
  username: '', fullName: '', role: EDITOR, unitId: '', active: true, password: '',
};

export function UsersPage({ units, currentUser }: Props) {
  const [users, setUsers] = useState<User[] | null>(null);
  const [error, setError] = useState<string | null>(null);
  // null = closed, 'new' = adding, otherwise the user being edited
  const [editing, setEditing] = useState<User | 'new' | null>(null);

  const unitsById = useMemo(() => new Map(units.map((unit) => [unit.id, unit])), [units]);

  const reload = useCallback(() => {
    fetchUsers().then(setUsers, (e) => setError(message(e)));
  }, []);
  useEffect(reload, [reload]);

  return (
    <section className="users">
      <header>
        <h2>ניהול משתמשים</h2>
        <button type="button" className="primary" onClick={() => setEditing('new')}>
          משתמש חדש
        </button>
      </header>

      {error && <p className={errorClass(error)} role="alert">{error}</p>}

      {users && (
        <div className="table-wrap">
          <table>
            <thead>
              <tr>
                <th>שם מלא</th>
                <th>שם משתמש</th>
                <th>תפקיד</th>
                <th>מסגרת</th>
                <th>מצב</th>
                {/* SharePoint version only: the server does not keep it. */}
                {FILE_ONLY && <th>כניסה אחרונה</th>}
                <th />
              </tr>
            </thead>
            <tbody>
              {users.map((user) => (
                <tr key={user.id} className={user.active ? undefined : 'inactive'}>
                  <td>{user.fullName}</td>
                  <td dir="ltr">{user.username}</td>
                  <td>{user.role}</td>
                  <td>{user.unitId ? ownerLabel({ unitId: user.unitId }, unitsById, new Map()) : '—'}</td>
                  <td>{user.active ? 'פעיל' : 'מושבת'}</td>
                  {FILE_ONLY && <td>{user.lastLoginAt ? showStamp(user.lastLoginAt) : 'לא נכנס מעולם'}</td>}
                  <td>
                    <button type="button" onClick={() => setEditing(user)}>עריכה</button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      {editing && (
        <UserDialog
          user={editing === 'new' ? null : editing}
          isSelf={editing !== 'new' && editing.id === currentUser.id}
          units={units}
          onClose={() => setEditing(null)}
          onSaved={() => {
            setEditing(null);
            reload();
          }}
        />
      )}
    </section>
  );
}

interface DialogProps {
  user: User | null;
  isSelf: boolean;
  units: Unit[];
  onClose: () => void;
  onSaved: () => void;
}

function UserDialog({ user, isSelf, units, onClose, onSaved }: DialogProps) {
  const [form, setForm] = useState<UserInput>(user ? { ...user, password: '' } : EMPTY);
  // What the form opened with: closing after a change asks first.
  const [initial] = useState(form);
  const close = () => confirmClose(JSON.stringify(form) !== JSON.stringify(initial), onClose);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [confirming, setConfirming] = useState(false);
  const tree = useMemo(() => unitTree(units), [units]);

  async function remove() {
    setBusy(true);
    setError(null);
    try {
      await deleteUser(user!.id);
      onSaved();
    } catch (err) {
      setError(message(err));
      setConfirming(false);
    } finally {
      setBusy(false);
    }
  }

  const set = <K extends keyof UserInput>(key: K, value: UserInput[K]) =>
    setForm((current) => ({ ...current, [key]: value }));

  async function submit(e: FormEvent) {
    e.preventDefault();
    setBusy(true);
    setError(null);
    try {
      if (user) {
        await updateUser(user.id, form);
        // Your own new username: the page learns it again (the requests dialog goes by it).
        if (isSelf && form.username.trim() !== user.username) {
          window.location.reload();
          return;
        }
      } else {
        await createUser(form);
      }
      onSaved();
    } catch (err) {
      setError(message(err));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Modal open title={user ? `עריכת ${user.fullName}` : 'משתמש חדש'} onClose={close}>
      <form className="form" onSubmit={submit}>
        <label>
          שם מלא
          <input value={form.fullName} onChange={(e) => set('fullName', e.target.value)} required />
        </label>
        <label>
          שם משתמש
          <input
            value={form.username}
            onChange={(e) => set('username', e.target.value)}
            dir="ltr"
            autoComplete="off"
            required
          />
          {user && <small>שינוי שם המשתמש מעדכן אותו גם בהיסטוריה. הסיסמה לא משתנה.</small>}
        </label>
        <label>
          תפקיד
          <select value={form.role} onChange={(e) => set('role', e.target.value)} disabled={isSelf}>
            <option value={EDITOR}>{EDITOR}</option>
            <option value={ADMIN}>{ADMIN}</option>
          </select>
        </label>
        <label>
          מסגרת
          <select
            value={form.unitId}
            onChange={(e) => set('unitId', e.target.value)}
            required={form.role === EDITOR}
          >
            <option value="">{form.role === EDITOR ? 'בחירת מסגרת…' : 'ללא'}</option>
            {tree.map(({ unit, depth }) => (
              <option key={unit.id} value={unit.id}>
                {'   '.repeat(depth) + unit.name}
              </option>
            ))}
          </select>
          {form.role === EDITOR && (
            <small>עורך מסגרת עורך מופעים של המסגרת הזו ושל כל המסגרות שתחתיה.</small>
          )}
        </label>
        {user ? (
          <label>
            סיסמה חדשה (להשאיר ריק כדי לא לשנות)
            <input
              type="password"
              value={form.password}
              onChange={(e) => set('password', e.target.value)}
              dir="ltr"
              autoComplete="new-password"
              minLength={8}
            />
            {/* SharePoint version only, like the change it tells of (see updateUser in files/users.ts). */}
            {FILE_ONLY && !isSelf && <small>אחרי החלפת הסיסמה, המשתמש יתבקש לבחור סיסמה אישית בכניסה הבאה.</small>}
          </label>
        ) : (
          <p className="field-hint">
            הסיסמה הראשונית היא <b dir="ltr">{INITIAL_PASSWORD}</b>. בכניסה הראשונה המשתמש יתבקש לבחור סיסמה אישית.
          </p>
        )}
        {user && (
          <label className="checkbox">
            <input
              type="checkbox"
              checked={form.active}
              onChange={(e) => set('active', e.target.checked)}
              disabled={isSelf}
            />
            משתמש פעיל
          </label>
        )}
        {error && <p className={errorClass(error)} role="alert">{error}</p>}
        {confirming ? (
          <footer>
            <span>למחוק את {user!.fullName} לצמיתות? השם יישאר בהיסטוריה.</span>
            <button type="button" className="danger" disabled={busy} onClick={remove}>כן, למחוק</button>
            <button type="button" onClick={() => setConfirming(false)}>ביטול</button>
          </footer>
        ) : (
          <footer>
            <button type="submit" className="primary" disabled={busy}>שמירה</button>
            <button type="button" onClick={close}>ביטול</button>
            {user && !isSelf && (
              <button type="button" className="delete" onClick={() => setConfirming(true)}>מחיקה</button>
            )}
          </footer>
        )}
      </form>
    </Modal>
  );
}
