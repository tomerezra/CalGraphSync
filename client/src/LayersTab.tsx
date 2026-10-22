import { useEffect, useState } from 'react';
import { createLayer, deleteLayer, fetchAllEvents, fetchUsers, updateLayer } from './api';
import { safeColor } from './colors';
import { ColorField, DEFAULT_COLOR, EditDialog } from './EditDialog';
import { HolidaysDialog } from './HolidaysDialog';
import { ADMIN, HOLIDAYS, type Layer, LAYER_EVENTS, type LayerKind, type User } from './types';

type LayerDraft = { id?: string; name: string; color: string; kind: LayerKind; editors: string; order: number | null };

/** Layers: holidays and outside bodies, apart from the organisation's units. */
export function LayersTab({ layers, onChanged }: { layers: Layer[]; onChanged: () => void }) {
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
