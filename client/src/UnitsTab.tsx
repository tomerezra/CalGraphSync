import { useMemo, useState } from 'react';
import { createRequest, createUnit, deleteUnit, fetchAllEvents, updateUnit } from './api';
import { safeColor } from './colors';
import { ColorField, DEFAULT_COLOR, EditDialog } from './EditDialog';
import { ADMIN, type SiteSettings, type Unit, type User } from './types';
import { editableUnitIds, unitTree } from './units';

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

type UnitDraft = Omit<Unit, 'id' | 'order'> & { id?: string; order: string };

export function UnitsTab({ units, settings, currentUser, onChanged, onRequested }: {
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
