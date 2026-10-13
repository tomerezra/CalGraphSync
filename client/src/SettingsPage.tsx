import { type FormEvent, type ReactNode, useMemo, useState } from 'react';
import {
  createCategory, createStatus, createUnit, deleteCategory, deleteStatus, deleteUnit,
  updateCategory, updateSettings, updateStatus, updateUnit,
} from './api';
import { safeColor } from './colors';
import { Modal } from './Modal';
import { TransferTab } from './TransferTab';
import { ADMIN, type Category, type SiteSettings, type Status, type Unit, type User } from './types';
import { editableUnitIds, unitTree } from './units';
import { UsersPage } from './UsersPage';

interface Props {
  units: Unit[];
  categories: Category[];
  statuses: Status[];
  settings: SiteSettings;
  currentUser: User;
  /** Units, categories or events were changed and must be loaded again. */
  onChanged: () => void;
}

// An editor manages only the units beneath their own; the rest is for an administrator.
const TABS = [
  { id: 'units', label: 'מסגרות', adminOnly: false },
  { id: 'categories', label: 'קטגוריות', adminOnly: true },
  { id: 'statuses', label: 'סטטוסים', adminOnly: true },
  { id: 'users', label: 'משתמשים', adminOnly: true },
  { id: 'transfer', label: 'ייבוא וגיבוי', adminOnly: true },
] as const;

const DEFAULT_COLOR = '#1f6feb';
const message = (error: unknown) => (error instanceof Error ? error.message : 'הפעולה נכשלה');

export function SettingsPage({ units, categories, statuses, settings, currentUser, onChanged }: Props) {
  const [tab, setTab] = useState<(typeof TABS)[number]['id']>('units');
  const isAdmin = currentUser.role === ADMIN;

  return (
    <section className="settings">
      <nav className="tabs" role="tablist">
        {TABS.filter((entry) => isAdmin || !entry.adminOnly).map(({ id, label }) => (
          <button key={id} type="button" role="tab" aria-selected={tab === id} onClick={() => setTab(id)}>
            {label}
          </button>
        ))}
      </nav>
      {tab === 'units' && <UnitsTab units={units} settings={settings} currentUser={currentUser} onChanged={onChanged} />}
      {isAdmin && tab === 'categories' && <CategoriesTab categories={categories} onChanged={onChanged} />}
      {isAdmin && tab === 'statuses' && <StatusesTab statuses={statuses} onChanged={onChanged} />}
      {isAdmin && tab === 'users' && <UsersPage units={units} currentUser={currentUser} />}
      {isAdmin && tab === 'transfer' && <TransferTab onChanged={onChanged} />}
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

const ICON_SIZE = 64;

/** Shrinks a chosen picture to a small square icon, so that it fits inside the data file. */
async function toIcon(file: File): Promise<string> {
  const image = await createImageBitmap(file);
  const canvas = document.createElement('canvas');
  canvas.width = ICON_SIZE;
  canvas.height = ICON_SIZE;
  const scale = Math.min(ICON_SIZE / image.width, ICON_SIZE / image.height);
  const width = image.width * scale;
  const height = image.height * scale;
  canvas.getContext('2d')!.drawImage(image, (ICON_SIZE - width) / 2, (ICON_SIZE - height) / 2, width, height);
  return canvas.toDataURL('image/png');
}

function IconField({ value, onChange }: { value: string; onChange: (icon: string) => void }) {
  const [error, setError] = useState<string | null>(null);

  async function choose(file: File | undefined) {
    setError(null);
    if (!file) return;
    try {
      onChange(await toIcon(file));
    } catch {
      setError('לא ניתן לקרוא את הקובץ כתמונה');
    }
  }

  return (
    <div className="icon-field">
      <label>
        סמל (תמונה קטנה שתופיע ליד הצבע במקרא)
        <input type="file" accept="image/*" aria-label="סמל" onChange={(e) => choose(e.target.files?.[0])} />
      </label>
      {value && (
        <span className="icon-preview">
          <img className="unit-icon large" src={value} alt="הסמל הנוכחי" />
          <button type="button" onClick={() => onChange('')}>הסרת הסמל</button>
        </span>
      )}
      {error && <p className="error" role="alert">{error}</p>}
    </div>
  );
}

// ---------- Units ----------

type UnitDraft = Omit<Unit, 'id' | 'order'> & { id?: string; order: string };

function UnitsTab({ units, settings, currentUser, onChanged }: {
  units: Unit[];
  settings: SiteSettings;
  currentUser: User;
  onChanged: () => void;
}) {
  const [draft, setDraft] = useState<UnitDraft | null>(null);
  const [error, setError] = useState<string | null>(null);
  const isAdmin = currentUser.role === ADMIN;
  // An editor sees their own unit and what is beneath it; their own unit itself cannot be changed.
  const mine = useMemo(() => editableUnitIds(currentUser, units), [currentUser, units]);
  const tree = useMemo(() => unitTree(units.filter((unit) => mine.has(unit.id))), [units, mine]);
  const mayChange = (unit: Unit) => isAdmin || unit.id !== currentUser.unitId;

  function setPinned(pinTopUnits: boolean) {
    setError(null);
    updateSettings({ pinTopUnits }).then(onChanged, (e) => setError(message(e)));
  }

  return (
    <>
    {isAdmin && (
    <div className="panel">
      <header>
        <h2>תצוגת הגרף השנתי</h2>
      </header>
      <label className="checkbox">
        <input type="checkbox" checked={settings.pinTopUnits} onChange={(e) => setPinned(e.target.checked)} />
        קיבוע המסגרות העליונות בגרף
      </label>
      <p className="hint">
        כשהאפשרות מסומנת, השורות של המסגרות העליונות (מסגרות ללא מסגרת אב) נשארות בראש הגרף גם כשגוללים
        למטה. ההגדרה חלה על כל המשתמשים.
      </p>
      {error && <p className="error" role="alert">{error}</p>}
    </div>
    )}
    <div className="panel">
      <header>
        <h2>מסגרות</h2>
        <button
          type="button"
          className="primary"
          onClick={() => setDraft({ name: '', parentId: tree[0]?.unit.id ?? '', color: DEFAULT_COLOR, order: '', icon: '' })}
        >
          מסגרת חדשה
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
                  {unit.icon && <img className="unit-icon" src={unit.icon} alt="" />}
                  {unit.name}
                </td>
                <td>{unit.order ?? ''}</td>
                <td>
                  <button
                    type="button"
                    onClick={() => setDraft({ name: '', parentId: unit.id, color: safeColor(unit.color), order: '', icon: '' })}
                  >
                    הוספת תת-מסגרת
                  </button>{' '}
                  {mayChange(unit) && (
                    <button type="button" onClick={() => setDraft({ ...unit, order: String(unit.order ?? '') })}>
                      עריכה
                    </button>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {draft && (
        <UnitDialog
          draft={draft}
          // An editor can place a unit only under their own unit or beneath it.
          units={units.filter((unit) => mine.has(unit.id))}
          mayBeTop={isAdmin}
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

function UnitDialog({ draft, units, mayBeTop, onClose, onDone }: {
  draft: UnitDraft;
  units: Unit[];
  /** Whether the unit may be placed at the top, with no unit above it. */
  mayBeTop: boolean;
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
      title={id ? `עריכת ${draft.name}` : 'מסגרת חדשה'}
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
        מסגרת אב
        <select value={form.parentId} onChange={(e) => setForm({ ...form, parentId: e.target.value })}>
          {mayBeTop && <option value="">ללא (מסגרת עליונה)</option>}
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
      <IconField value={form.icon} onChange={(icon) => setForm({ ...form, icon })} />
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
        <button type="button" className="primary" onClick={() => setDraft({ name: '', color: DEFAULT_COLOR, edgesOnly: false, colorsDay: false })}>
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
                  {category.colorsDay && <small className="tag">צובע את היום</small>}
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
      <label className="checkbox">
        <input
          type="checkbox"
          checked={form.colorsDay}
          onChange={(e) => setForm({ ...form, colorsDay: e.target.checked })}
        />
        צובע את היום בלוח החודשי
      </label>
      <p className="field-hint">
        יום שיש בו מופע מהקטגוריה הזו (חג או מועד, למשל) נצבע כולו בצבע הקטגוריה.
      </p>
    </EditDialog>
  );
}

// ---------- Statuses ----------

type StatusDraft = { id?: string; name: string; strike: boolean; order: string };

function StatusesTab({ statuses, onChanged }: { statuses: Status[]; onChanged: () => void }) {
  const [draft, setDraft] = useState<StatusDraft | null>(null);

  return (
    <div className="panel">
      <header>
        <h2>סטטוסים</h2>
        <button type="button" className="primary" onClick={() => setDraft({ name: '', strike: false, order: '' })}>
          סטטוס חדש
        </button>
      </header>
      <p className="hint">הסטטוס הראשון ברשימה הוא זה שמופע חדש מקבל.</p>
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
            {statuses.map((status, index) => (
              <tr key={status.id}>
                <td>
                  <span style={status.strike ? { textDecoration: 'line-through' } : undefined}>{status.name}</span>
                  {index === 0 && <small className="tag">ברירת מחדל</small>}
                  {status.strike && <small className="tag">מוצג עם קו חוצה</small>}
                </td>
                <td>{status.order ?? ''}</td>
                <td>
                  <button type="button" onClick={() => setDraft({ ...status, order: String(status.order ?? '') })}>
                    עריכה
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {draft && (
        <StatusDialog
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

function StatusDialog({ draft, onClose, onDone }: { draft: StatusDraft; onClose: () => void; onDone: () => void }) {
  const [form, setForm] = useState(draft);
  const id = draft.id;

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'סטטוס חדש'}
      onSave={() => (id ? updateStatus(id, form) : createStatus(form))}
      onDelete={id ? () => deleteStatus(id) : undefined}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      {id && draft.name !== form.name && (
        <p className="field-hint">שינוי השם יעדכן את כל המופעים שהסטטוס שלהם הוא "{draft.name}".</p>
      )}
      <label>
        סדר תצוגה
        <input
          type="number"
          value={form.order}
          placeholder="אחרון"
          onChange={(e) => setForm({ ...form, order: e.target.value })}
        />
      </label>
      <label className="checkbox">
        <input type="checkbox" checked={form.strike} onChange={(e) => setForm({ ...form, strike: e.target.checked })} />
        מופעים בסטטוס הזה מוצגים עם קו חוצה
      </label>
    </EditDialog>
  );
}
