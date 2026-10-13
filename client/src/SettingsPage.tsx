import { type FormEvent, type ReactNode, useMemo, useState } from 'react';
import {
  createCategory, createUnit, deleteCategory, deleteUnit, updateCategory, updateSettings, updateUnit,
} from './api';
import { safeColor } from './colors';
import { Modal } from './Modal';
import { TransferTab } from './TransferTab';
import type { Category, SiteSettings, Unit, User } from './types';
import { unitTree } from './units';
import { UsersPage } from './UsersPage';

interface Props {
  units: Unit[];
  categories: Category[];
  settings: SiteSettings;
  currentUser: User;
  /** Units, categories or events were changed and must be loaded again. */
  onChanged: () => void;
}

const TABS = [
  { id: 'units', label: 'יחידות' },
  { id: 'categories', label: 'קטגוריות' },
  { id: 'users', label: 'משתמשים' },
  { id: 'transfer', label: 'ייבוא וגיבוי' },
] as const;

const DEFAULT_COLOR = '#1f6feb';
const message = (error: unknown) => (error instanceof Error ? error.message : 'הפעולה נכשלה');

export function SettingsPage({ units, categories, settings, currentUser, onChanged }: Props) {
  const [tab, setTab] = useState<(typeof TABS)[number]['id']>('units');

  return (
    <section className="settings">
      <nav className="tabs" role="tablist">
        {TABS.map(({ id, label }) => (
          <button key={id} type="button" role="tab" aria-selected={tab === id} onClick={() => setTab(id)}>
            {label}
          </button>
        ))}
      </nav>
      {tab === 'units' && <UnitsTab units={units} settings={settings} onChanged={onChanged} />}
      {tab === 'categories' && <CategoriesTab categories={categories} onChanged={onChanged} />}
      {tab === 'users' && <UsersPage units={units} currentUser={currentUser} />}
      {tab === 'transfer' && <TransferTab onChanged={onChanged} />}
    </section>
  );
}

/** The shared frame of the add/edit dialogs: save, cancel, and a two-step delete. */
function EditDialog({ title, onSave, onDelete, onClose, onDone, children }: {
  title: string;
  onSave: () => Promise<unknown>;
  /** Absent when adding. */
  onDelete?: () => Promise<unknown>;
  onClose: () => void;
  onDone: () => void;
  children: ReactNode;
}) {
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [confirming, setConfirming] = useState(false);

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

  return (
    <Modal open title={title} onClose={onClose}>
      <form className="form" onSubmit={submit}>
        {children}
        {error && <p className="error" role="alert">{error}</p>}
        {confirming && onDelete ? (
          <footer>
            <span>למחוק לצמיתות?</span>
            <button type="button" className="danger" disabled={busy} onClick={() => run(onDelete)}>
              כן, למחוק
            </button>
            <button type="button" onClick={() => setConfirming(false)}>ביטול</button>
          </footer>
        ) : (
          <footer>
            <button type="submit" className="primary" disabled={busy}>שמירה</button>
            <button type="button" onClick={onClose}>ביטול</button>
            {onDelete && (
              <button type="button" className="delete" onClick={() => setConfirming(true)}>
                מחיקה
              </button>
            )}
          </footer>
        )}
      </form>
    </Modal>
  );
}

function ColorField({ value, onChange }: { value: string; onChange: (color: string) => void }) {
  return (
    <label>
      צבע
      <input type="color" value={safeColor(value)} onChange={(e) => onChange(e.target.value)} />
    </label>
  );
}

// ---------- Units ----------

type UnitDraft = Omit<Unit, 'id' | 'order'> & { id?: string; order: string };

function UnitsTab({ units, settings, onChanged }: { units: Unit[]; settings: SiteSettings; onChanged: () => void }) {
  const [draft, setDraft] = useState<UnitDraft | null>(null);
  const [error, setError] = useState<string | null>(null);
  const tree = useMemo(() => unitTree(units), [units]);

  function setPinned(pinTopUnits: boolean) {
    setError(null);
    updateSettings({ pinTopUnits }).then(onChanged, (e) => setError(message(e)));
  }

  return (
    <>
    <div className="panel">
      <header>
        <h2>תצוגת הגרף השנתי</h2>
      </header>
      <label className="checkbox">
        <input type="checkbox" checked={settings.pinTopUnits} onChange={(e) => setPinned(e.target.checked)} />
        קיבוע היחידות העליונות בגרף
      </label>
      <p className="hint">
        כשהאפשרות מסומנת, השורות של היחידות העליונות (יחידות ללא יחידת אב) נשארות בראש הגרף גם כשגוללים
        למטה. ההגדרה חלה על כל המשתמשים.
      </p>
      {error && <p className="error" role="alert">{error}</p>}
    </div>
    <div className="panel">
      <header>
        <h2>יחידות</h2>
        <button
          type="button"
          className="primary"
          onClick={() => setDraft({ name: '', parentId: tree[0]?.unit.id ?? '', color: DEFAULT_COLOR, order: '' })}
        >
          יחידה חדשה
        </button>
      </header>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              <th>סדר תצוגה</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {tree.map(({ unit, depth }) => (
              <tr key={unit.id}>
                <td style={{ paddingInlineStart: 12 + depth * 24 }}>
                  <span className="swatch" style={{ background: safeColor(unit.color) }} />
                  {unit.name}
                </td>
                <td>{unit.order ?? ''}</td>
                <td>
                  <button
                    type="button"
                    onClick={() => setDraft({ name: '', parentId: unit.id, color: safeColor(unit.color), order: '' })}
                  >
                    הוספת תת-יחידה
                  </button>{' '}
                  <button type="button" onClick={() => setDraft({ ...unit, order: String(unit.order ?? '') })}>
                    עריכה
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {draft && (
        <UnitDialog
          draft={draft}
          units={units}
          onClose={() => setDraft(null)}
          onDone={() => {
            setDraft(null);
            onChanged();
          }}
        />
      )}
    </div>
    </>
  );
}

function UnitDialog({ draft, units, onClose, onDone }: {
  draft: UnitDraft;
  units: Unit[];
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;

  // A unit cannot be moved beneath itself or beneath one of its own sub-units.
  const parents = useMemo(() => {
    const excluded = new Set<string>(id ? [id] : []);
    const tree = unitTree(units);
    for (const { unit } of tree) if (excluded.has(unit.parentId)) excluded.add(unit.id);
    return tree.filter(({ unit }) => !excluded.has(unit.id));
  }, [units, id]);

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'יחידה חדשה'}
      onSave={() => (id ? updateUnit(id, form) : createUnit(form))}
      onDelete={id ? () => deleteUnit(id) : undefined}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      <label>
        יחידת אב
        <select value={form.parentId} onChange={(e) => setForm({ ...form, parentId: e.target.value })}>
          <option value="">ללא (יחידה עליונה)</option>
          {parents.map(({ unit, depth }) => (
            <option key={unit.id} value={unit.id}>
              {'   '.repeat(depth) + unit.name}
            </option>
          ))}
        </select>
      </label>
      <div className="row">
        <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />
        <label>
          סדר תצוגה
          <input
            type="number"
            value={form.order}
            placeholder="אחרון"
            onChange={(e) => setForm({ ...form, order: e.target.value })}
          />
        </label>
      </div>
    </EditDialog>
  );
}

// ---------- Categories ----------

type CategoryDraft = Omit<Category, 'id'> & { id?: string };


function CategoriesTab({ categories, onChanged }: { categories: Category[]; onChanged: () => void }) {
  const [draft, setDraft] = useState<CategoryDraft | null>(null);

  return (
    <div className="panel">
      <header>
        <h2>קטגוריות</h2>
        <button type="button" className="primary" onClick={() => setDraft({ name: '', color: DEFAULT_COLOR, edgesOnly: false })}>
          קטגוריה חדשה
        </button>
      </header>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {categories.map((category) => (
              <tr key={category.id}>
                <td>
                  <span className="swatch" style={{ background: safeColor(category.color) }} />
                  {category.name}
                  {category.edgesOnly && <small className="tag">רק תחילה וסיום</small>}
                </td>
                <td>
                  <button type="button" onClick={() => setDraft(category)}>עריכה</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {draft && (
        <CategoryDialog
          draft={draft}
          onClose={() => setDraft(null)}
          onDone={() => {
            setDraft(null);
            onChanged();
          }}
        />
      )}
    </div>
  );
}

function CategoryDialog({ draft, onClose, onDone }: {
  draft: CategoryDraft;
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'קטגוריה חדשה'}
      onSave={() => (id ? updateCategory(id, form) : createCategory(form))}
      onDelete={id ? () => deleteCategory(id) : undefined}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />
      <label className="checkbox">
        <input
          type="checkbox"
          checked={form.edgesOnly}
          onChange={(e) => setForm({ ...form, edgesOnly: e.target.checked })}
        />
        בלוח החודשי להציג רק תחילה וסיום
      </label>
      <p className="field-hint">
        מופע של כמה ימים בקטגוריה הזו יופיע בלוח החודשי רק ביום הראשון ("תחילת …") וביום האחרון
        ("סיום …"). בגרף השנתי הוא מוצג לכל אורכו.
      </p>
    </EditDialog>
  );
}
