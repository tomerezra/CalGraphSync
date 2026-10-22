import { type FormEvent, type ReactNode, useEffect, useMemo, useState } from 'react';
import {
  addHolidays, createCategory, createLayer, createRequest, createStatus, createUnit, deleteCategory, deleteLayer, deleteStatus,
  deleteUnit, fetchAllEvents, fetchUsers, updateCategory, updateLayer, updateSettings, updateStatus, updateUnit,
} from './api';
import { safeColor } from './colors';
import { holidaysOfYear } from './holidays';
import { DeleteEventsTab } from './DeleteEventsTab';
import { confirmClose, Modal } from './Modal';
import { TransferTab } from './TransferTab';
import { ADMIN, type Category, DEFAULT_SITE_NAME, HOLIDAYS, type Layer, LAYER_EVENTS, type LayerKind, type SiteSettings, type Status, type Unit, type User } from './types';
import { editableUnitIds, unitTree } from './units';
import { UsersPage } from './UsersPage';
import { message as errorMessage } from './helpers';

interface Props {
  units: Unit[];
  layers: Layer[];
  categories: Category[];
  statuses: Status[];
  settings: SiteSettings;
  currentUser: User;
  /** Units, categories or events were changed and must be loaded again. */
  onChanged: () => void;
  /** An editor's change to the units was sent to an administrator for approval. */
  onRequested: () => void;
}

// An editor manages only the units beneath their own; the rest is for an administrator.
const TABS = [
  { id: 'units', label: 'מסגרות', adminOnly: false },
  { id: 'categories', label: 'קטגוריות', adminOnly: true },
  { id: 'statuses', label: 'סטטוסים', adminOnly: true },
  { id: 'display', label: 'תצוגה', adminOnly: true },
  { id: 'layers', label: 'שכבות', adminOnly: true },
  { id: 'users', label: 'משתמשים', adminOnly: true },
  { id: 'delete-events', label: 'מחיקת מופעים', adminOnly: true },
  { id: 'transfer', label: 'ייבוא וגיבוי', adminOnly: true },
] as const;

const DEFAULT_COLOR = '#1f6feb';
const message = (error: unknown) => errorMessage(error, 'הפעולה נכשלה');

export function SettingsPage({ units, layers, categories, statuses, settings, currentUser, onChanged, onRequested }: Props) {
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
      {tab === 'units' && (
        <UnitsTab units={units} settings={settings} currentUser={currentUser} onChanged={onChanged} onRequested={onRequested} />
      )}
      {isAdmin && tab === 'categories' && <CategoriesTab categories={categories} onChanged={onChanged} />}
      {isAdmin && tab === 'statuses' && <StatusesTab statuses={statuses} onChanged={onChanged} />}
      {isAdmin && tab === 'display' && <DisplayTab settings={settings} onChanged={onChanged} />}
      {isAdmin && tab === 'layers' && <LayersTab layers={layers} onChanged={onChanged} />}
      {isAdmin && tab === 'users' && <UsersPage units={units} currentUser={currentUser} />}
      {isAdmin && tab === 'delete-events' && (
        <DeleteEventsTab units={units} layers={layers} categories={categories} statuses={statuses} onChanged={onChanged} />
      )}
      {isAdmin && tab === 'transfer' && <TransferTab onChanged={onChanged} />}
    </section>
  );
}

/** The shared frame of the add/edit dialogs: save, cancel, and a two-step delete. */
function EditDialog({ title, onSave, onDelete, countEvents, saveLabel, dirty = false, onClose, onDone, children }: {
  title: string;
  /** Something in the form was changed: closing without saving asks first. */
  dirty?: boolean;
  /** The save button's label, when not "שמירה". */
  saveLabel?: string;
  onSave: () => Promise<unknown>;
  /** Absent when adding. Told whether the events counted below are to be deleted along with it. */
  onDelete?: (withEvents: boolean) => Promise<unknown>;
  /** How many events belong to what is deleted - asked before confirming, so they can go along with it. */
  countEvents?: () => Promise<number>;
  onClose: () => void;
  onDone: () => void;
  children: ReactNode;
}) {
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [confirming, setConfirming] = useState(false);
  const [events, setEvents] = useState(0);

  async function confirmDelete() {
    setBusy(true);
    setError(null);
    try {
      setEvents(countEvents ? await countEvents() : 0);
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
        {error && <p className="error" role="alert">{error}</p>}
        {confirming && onDelete ? (
          <footer>
            <span>
              {events > 0
                ? `למחוק לצמיתות? ${events === 1 ? 'המופע שלה יימחק' : `${events} המופעים שלה יימחקו`}, ואפשר להחזיר ${events === 1 ? 'אותו' : 'אותם'} רק משחזור גיבוי.`
                : 'למחוק לצמיתות?'}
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

function UnitsTab({ units, settings, currentUser, onChanged, onRequested }: {
  units: Unit[];
  settings: SiteSettings;
  currentUser: User;
  onChanged: () => void;
  onRequested: () => void;
}) {
  const [draft, setDraft] = useState<UnitDraft | null>(null);
  const [error, setError] = useState<string | null>(null);
  const isAdmin = currentUser.role === ADMIN;
  // An editor sees their own unit and what is beneath it; their own unit itself cannot be changed.
  const mine = useMemo(() => editableUnitIds(currentUser, units), [currentUser, units]);
  const tree = useMemo(() => unitTree(units.filter((unit) => mine.has(unit.id))), [units, mine]);

  return (
    <>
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
                  {/* An editor's own unit: only its colour and icon (see UnitDialog). */}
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
          // An editor can place a unit only under their own unit or beneath it.
          units={units.filter((unit) => mine.has(unit.id))}
          mayBeTop={isAdmin}
          // An editor's change waits for an administrator's approval.
          askOnly={!isAdmin}
          ownOnly={!isAdmin && draft.id === currentUser.unitId}
          onClose={() => setDraft(null)}
          onDone={() => {
            setDraft(null);
            if (isAdmin) onChanged();
            else onRequested();
          }}
        />
      )}
    </div>
    </>
  );
}

function UnitDialog({ draft, units, mayBeTop, askOnly, ownOnly = false, onClose, onDone }: {
  draft: UnitDraft;
  units: Unit[];
  /** Whether the unit may be placed at the top, with no unit above it. */
  mayBeTop: boolean;
  /** An editor: the change is sent to an administrator as a request instead of being made. */
  askOnly: boolean;
  /** An editor's own unit: only its colour and icon can be asked for. */
  ownOnly?: boolean;
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const [note, setNote] = useState('');
  const id = draft.id;
  const { id: _, ...all } = form;
  const fields = ownOnly ? { color: form.color, icon: form.icon } : all;
  const ask = (action: 'הוספה' | 'עדכון' | 'מחיקה') =>
    createRequest({ subject: 'מסגרת', action, targetId: id, changes: action === 'מחיקה' ? undefined : fields, note });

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
      onSave={() => (askOnly ? ask(id ? 'עדכון' : 'הוספה') : id ? updateUnit(id, form) : createUnit(form))}
      onDelete={id && !ownOnly ? (withEvents) => (askOnly ? ask('מחיקה') : deleteUnit(id, withEvents)) : undefined}
      // An administrator may delete the unit together with its events.
      countEvents={id && !askOnly ? () => fetchAllEvents().then((all) => all.filter((event) => event.unitId === id).length) : undefined}
      saveLabel={askOnly ? 'שליחה לאישור' : undefined}
      dirty={note !== '' || JSON.stringify(form) !== JSON.stringify(draft)}
      onClose={onClose}
      onDone={onDone}
    >
      {askOnly && (
        <div className="locked-note">
          <p>
            {ownOnly ? 'במסגרת שלך אפשר לבקש לשנות את הצבע והסמל. ' : ''}
            שינוי במסגרות נשלח לאישור מנהל מערכת, ונעשה רק אחרי האישור.
          </p>
          <label>
            הסבר למנהל (לא חובה)
            <textarea rows={2} value={note} onChange={(e) => setNote(e.target.value)} />
          </label>
        </div>
      )}
      <label>
        שם
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required disabled={ownOnly} />
      </label>
      {!ownOnly && (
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
      )}
      <div className="row">
        <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />
        {!ownOnly && (
        <label>
          סדר תצוגה
          <input
            type="number"
            value={form.order}
            placeholder="אחרון"
            onChange={(e) => setForm({ ...form, order: e.target.value })}
          />
        </label>
        )}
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
      dirty={JSON.stringify(form) !== JSON.stringify(draft)}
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
      dirty={JSON.stringify(form) !== JSON.stringify(draft)}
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

type LayerDraft = { id?: string; name: string; color: string; kind: LayerKind; editors: string; order: number | null };

/** Layers: holidays and outside bodies, apart from the organisation's units. */
function LayersTab({ layers, onChanged }: { layers: Layer[]; onChanged: () => void }) {
  const [draft, setDraft] = useState<LayerDraft | null>(null);
  const [filling, setFilling] = useState<Layer | null>(null);
  const [users, setUsers] = useState<User[]>([]);
  useEffect(() => {
    fetchUsers().then(setUsers, () => setUsers([]));
  }, []);
  const names = new Map(users.map((user) => [user.id, user.fullName]));

  return (
    <div className="panel">
      <header>
        <h2>שכבות</h2>
        <button
          type="button"
          className="primary"
          onClick={() => setDraft({ name: '', color: DEFAULT_COLOR, kind: LAYER_EVENTS, editors: '', order: null })}
        >
          שכבה חדשה
        </button>
      </header>
      <p className="field-hint">
        שכבה מרכזת מופעים שאינם של מסגרת בארגון. שכבת חגים צובעת את הימים בלוח ובגרף; שכבת מופעים
        מיועדת לגורם חיצוני, ומופיעה בגרף בקבוצה "חיצוניים". מנהל מערכת עורך כל שכבה, ובנוסף העורכים שנבחרו לה.
      </p>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              <th>עורכים</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {layers.map((layer) => (
              <tr key={layer.id}>
                <td>
                  <span
                    className={layer.kind === HOLIDAYS ? 'swatch holiday-swatch' : 'swatch layer-swatch'}
                    style={{ ['--layer-color' as string]: safeColor(layer.color) }}
                  />
                  {layer.name}
                  <small className="tag">{layer.kind === HOLIDAYS ? 'חגים' : 'מופעים'}</small>
                </td>
                <td>
                  {layer.editors
                    .split(',')
                    .filter(Boolean)
                    .map((id) => names.get(id) ?? id)
                    .join(', ') || <span className="muted">מנהלי מערכת בלבד</span>}
                </td>
                <td className="row-actions">
                  {layer.kind === HOLIDAYS && (
                    <button type="button" onClick={() => setFilling(layer)}>הוספת חגים ומועדים</button>
                  )}
                  <button type="button" onClick={() => setDraft(layer)}>עריכה</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {layers.length === 0 && <p className="field-hint">אין עדיין שכבות.</p>}
      </div>

      {draft && (
        <LayerDialog
          draft={draft}
          users={users}
          onClose={() => setDraft(null)}
          onDone={() => {
            setDraft(null);
            onChanged();
          }}
        />
      )}
      {filling && (
        <HolidaysDialog
          layer={filling}
          onClose={() => setFilling(null)}
          onDone={onChanged}
        />
      )}
    </div>
  );
}

function LayerDialog({ draft, users, onClose, onDone }: {
  draft: LayerDraft;
  users: User[];
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;
  const chosen = form.editors.split(',').filter(Boolean);
  const toggle = (userId: string) =>
    setForm({ ...form, editors: (chosen.includes(userId) ? chosen.filter((other) => other !== userId) : [...chosen, userId]).join(',') });
  // Administrators edit every layer anyway.
  const candidates = users.filter((user) => user.active && user.role !== ADMIN);
  const input = { name: form.name, color: form.color, kind: form.kind, editors: chosen, order: form.order ?? '' };

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'שכבה חדשה'}
      onSave={() => (id ? updateLayer(id, input) : createLayer(input))}
      onDelete={id ? (withEvents) => deleteLayer(id, withEvents) : undefined}
      countEvents={id ? () => fetchAllEvents().then((all) => all.filter((event) => event.layerId === id).length) : undefined}
      dirty={JSON.stringify(form) !== JSON.stringify(draft)}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />
      <fieldset className="choices">
        <legend>סוג</legend>
        <label className="checkbox">
          <input type="radio" checked={form.kind === LAYER_EVENTS} onChange={() => setForm({ ...form, kind: LAYER_EVENTS })} />
          מופעים (גורם חיצוני)
        </label>
        <label className="checkbox">
          <input type="radio" checked={form.kind === HOLIDAYS} onChange={() => setForm({ ...form, kind: HOLIDAYS })} />
          חגים
        </label>
      </fieldset>
      <p className="field-hint">
        {form.kind === HOLIDAYS
          ? 'יום בשכבה הזו הוא שם ותאריכים בלבד. הוא צובע את היום בלוח החודשי, ובגרף השנתי מוצג כעמודה מוצללת.'
          : 'מופע בשכבה הזו הוא מופע רגיל (קטגוריה, סטטוס, שעות), בצבע השכבה. בגרף השנתי לשכבה יש שורה משלה, מעל המסגרות.'}
        {id && ' אי אפשר לשנות את הסוג של שכבה שיש בה מופעים.'}
      </p>
      <fieldset className="choices">
        <legend>עורכים נוספים</legend>
        {candidates.length === 0 && <p className="field-hint">אין משתמשים לבחירה. מנהלי מערכת עורכים כל שכבה.</p>}
        <div className="choice-list">
          {candidates.map((user) => (
            <label key={user.id} className="checkbox">
              <input type="checkbox" checked={chosen.includes(user.id)} onChange={() => toggle(user.id)} />
              {user.fullName} ({user.username})
            </label>
          ))}
        </div>
      </fieldset>
      <label>
        סדר תצוגה
        <input
          type="number"
          value={form.order ?? ''}
          onChange={(e) => setForm({ ...form, order: e.target.value === '' ? null : Number(e.target.value) })}
        />
      </label>
    </EditDialog>
  );
}

/** Fills a holidays layer with a year's holidays, worked out in the browser. */
function HolidaysDialog({ layer, onClose, onDone }: { layer: Layer; onClose: () => void; onDone: () => void }) {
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
        {error && <p className="error" role="alert">{error}</p>}
        <footer>
          <button type="button" className="primary" disabled={busy} onClick={add}>הוספה</button>
          <button type="button" onClick={onClose}>{result ? 'סגירה' : 'ביטול'}</button>
        </footer>
      </div>
    </Modal>
  );
}

// ---------- Display ----------

const LOGO_HEIGHT = 96;
const LOGO_MAX_WIDTH = 320;
const MAX_LOGO_LENGTH = 30000;

/**
 * A picture made small enough to keep in the data file, its proportions kept: at most 96 pixels
 * high and 320 wide, and smaller still if needed to stay under the size the data file allows.
 */
async function toLogo(file: File): Promise<string> {
  const image = await createImageBitmap(file);
  for (let height = LOGO_HEIGHT; height >= 24; height = Math.round(height * 0.75)) {
    const scale = Math.min(height / image.height, LOGO_MAX_WIDTH / image.width, 1);
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round(image.width * scale));
    canvas.height = Math.max(1, Math.round(image.height * scale));
    canvas.getContext('2d')!.drawImage(image, 0, 0, canvas.width, canvas.height);
    const png = canvas.toDataURL('image/png');
    if (png.length <= MAX_LOGO_LENGTH) return png;
    const jpeg = canvas.toDataURL('image/jpeg', 0.85);
    if (jpeg.length <= MAX_LOGO_LENGTH) return jpeg;
  }
  throw new Error('too large');
}

/** What the site looks like for everyone: its name and logo, and the yearly graph's pinned rows. */
function DisplayTab({ settings, onChanged }: { settings: SiteSettings; onChanged: () => void }) {
  const [name, setName] = useState(settings.siteName);
  const [error, setError] = useState<string | null>(null);
  const [saved, setSaved] = useState<string | null>(null);
  useEffect(() => setName(settings.siteName), [settings.siteName]);

  function save(changes: Partial<SiteSettings>, done: string) {
    setError(null);
    setSaved(null);
    updateSettings(changes).then(
      () => {
        setSaved(done);
        onChanged();
      },
      (e) => setError(message(e)),
    );
  }

  async function chooseLogo(file: File | undefined) {
    setError(null);
    if (!file) return;
    try {
      save({ siteLogo: await toLogo(file) }, 'הסמל נשמר.');
    } catch {
      setError('לא ניתן לקרוא את הקובץ כתמונה');
    }
  }

  return (
    <>
      <div className="panel">
        <header>
          <h2>שם האתר וסמל</h2>
        </header>
        <form
          className="form inline-form"
          onSubmit={(e) => {
            e.preventDefault();
            save({ siteName: name }, 'השם נשמר.');
          }}
        >
          <label>
            שם האתר
            <input value={name} maxLength={60} placeholder={DEFAULT_SITE_NAME} onChange={(e) => setName(e.target.value)} />
          </label>
          <button type="submit" className="primary" disabled={name === settings.siteName}>שמירה</button>
        </form>
        <p className="hint">השם מופיע בראש העמוד ובלשונית של הדפדפן. שדה ריק מחזיר את השם "{DEFAULT_SITE_NAME}".</p>
        <div className="icon-field">
          <label>
            סמל (מופיע מימין לשם, בראש העמוד)
            <input type="file" accept="image/png,image/jpeg,image/webp" aria-label="סמל האתר" onChange={(e) => chooseLogo(e.target.files?.[0])} />
          </label>
          {settings.siteLogo && (
            <span className="icon-preview">
              <img className="site-logo" src={settings.siteLogo} alt="הסמל הנוכחי" />
              <button type="button" onClick={() => save({ siteLogo: '' }, 'הסמל הוסר.')}>הסרת הסמל</button>
            </span>
          )}
        </div>
        <p className="hint">התמונה מוקטנת אוטומטית, והפרופורציות שלה נשמרות.</p>
        {saved && <p className="success" role="status">{saved}</p>}
        {error && <p className="error" role="alert">{error}</p>}
      </div>

      <div className="panel">
        <header>
          <h2>תצוגת הגרף השנתי</h2>
        </header>
        <label className="checkbox">
          <input
            type="checkbox"
            checked={settings.pinTopUnits}
            onChange={(e) => save({ pinTopUnits: e.target.checked }, 'ההגדרה נשמרה.')}
          />
          קיבוע המסגרות העליונות בגרף
        </label>
        <p className="hint">
          כשהאפשרות מסומנת, השורות של המסגרות העליונות (מסגרות ללא מסגרת אב) נשארות בראש הגרף גם כשגוללים
          למטה. ההגדרה חלה על כל המשתמשים.
        </p>
      </div>
    </>
  );
}
