import { type FormEvent, useCallback, useEffect, useMemo, useState } from 'react';
import { createUser, fetchUsers, updateUser } from './api';
import { Modal } from './Modal';
import { ADMIN, EDITOR, type Unit, type User, type UserInput } from './types';
import { unitPath, unitTree } from './units';

interface Props {
  units: Unit[];
  currentUser: User;
}

const message = (error: unknown) => (error instanceof Error ? error.message : 'הפעולה נכשלה');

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

      {error && <p className="error" role="alert">{error}</p>}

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
                <th />
              </tr>
            </thead>
            <tbody>
              {users.map((user) => (
                <tr key={user.id} className={user.active ? undefined : 'inactive'}>
                  <td>{user.fullName}</td>
                  <td dir="ltr">{user.username}</td>
                  <td>{user.role}</td>
                  <td>{user.unitId ? unitPath(unitsById, user.unitId) : '—'}</td>
                  <td>{user.active ? 'פעיל' : 'מושבת'}</td>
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
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const tree = useMemo(() => unitTree(units), [units]);

  const set = <K extends keyof UserInput>(key: K, value: UserInput[K]) =>
    setForm((current) => ({ ...current, [key]: value }));

  async function submit(e: FormEvent) {
    e.preventDefault();
    setBusy(true);
    setError(null);
    try {
      if (user) {
        const { username, ...changes } = form;
        await updateUser(user.id, changes);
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
    <Modal open title={user ? `עריכת ${user.fullName}` : 'משתמש חדש'} onClose={onClose}>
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
            disabled={!!user}
            required
          />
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
        <label>
          {user ? 'סיסמה חדשה (להשאיר ריק כדי לא לשנות)' : 'סיסמה ראשונית (8 תווים לפחות)'}
          <input
            type="password"
            value={form.password}
            onChange={(e) => set('password', e.target.value)}
            dir="ltr"
            autoComplete="new-password"
            minLength={8}
            required={!user}
          />
        </label>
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
        {error && <p className="error" role="alert">{error}</p>}
        <footer>
          <button type="submit" className="primary" disabled={busy}>שמירה</button>
          <button type="button" onClick={onClose}>ביטול</button>
        </footer>
      </form>
    </Modal>
  );
}
