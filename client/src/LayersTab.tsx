import { useEffect, useState } from 'react';
import { createLayer, deleteLayer, fetchAllEvents, fetchUsers, FILE_ONLY, updateLayer } from './api';
import { safeColor } from './colors';
import { ColorField, DEFAULT_COLOR, EditDialog } from './EditDialog';
import { HolidaysDialog } from './HolidaysDialog';
import { IconField, IconImage } from './IconField';
import { ColorPicker } from './ColorPicker';
import { firstFreeColor, heldBy, noFreeColorShown, tableEntry } from './palette';
import { ADMIN, HOLIDAYS, type Layer, LAYER_EVENTS, type LayerKind, type SiteSettings, type Unit, type User } from './types';
import { choicesClearedBy, chosenColors } from './unitColors';
import { ColorWarning } from './ColorWarning';

type LayerDraft = { id?: string; name: string; color: string; kind: LayerKind; editors: string; order: number | null; icon: string };

/** Layers: holidays and outside bodies, apart from the organisation's units. */
export function LayersTab({ layers, units, settings, onChanged }: {
  layers: Layer[];
  /** For the colours already taken (SharePoint version). */
  units: Unit[];
  /** For the colours editors chose, which a new layer does not take while another is free (SharePoint version). */
  settings: SiteSettings;
  onChanged: () => void;
}) {
  const [draft, setDraft] = useState<LayerDraft | null>(null);
  const [filling, setFilling] = useState<Layer | null>(null);
  const [users, setUsers] = useState<User[]>([]);
  useEffect(() => {
    fetchUsers().then(setUsers, () => setUsers([]));
  }, []);
  const names = new Map(users.map((user) => [user.id, user.fullName]));
  // SharePoint version: the "צבע" column, as in the units' tab - saved at once; a colour that
  // clears editors' choices waits for "המשך" in the warning under the table (user, 22.11).
  const [error, setError] = useState<string | null>(null);
  const [coloring, setColoring] = useState(false);
  const [warning, setWarning] = useState<{ layer: Layer; color: string; names: string[]; count: number } | null>(null);
  async function saveColor(layer: Layer, color: string) {
    setColoring(true);
    setError(null);
    setWarning(null);
    try {
      await updateLayer(layer.id, { color });
      onChanged();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'השמירה נכשלה');
    } finally {
      setColoring(false);
    }
  }
  function pickColor(layer: Layer, color: string) {
    const cleared = choicesClearedBy(units, layers, settings.unitColorChoices, { owner: 'layer', id: layer.id, color });
    if (cleared.count > 0) {
      setError(null);
      setWarning({ layer, color, names: cleared.names, count: cleared.count });
    } else if (color !== layer.color) {
      saveColor(layer, color);
    }
  }

  return (
    <div className="panel">
      <header>
        <h2>שכבות</h2>
        <button
          type="button"
          className="primary"
          onClick={() => setDraft({
            // A new layer starts with the first free colour of the table (SharePoint version).
            name: '', color: FILE_ONLY ? firstFreeColor(units, layers, 'layer', undefined, chosenColors(units, layers, settings.unitColorChoices)) : DEFAULT_COLOR,
            kind: LAYER_EVENTS, editors: '', order: null, icon: '',
          })}
        >
          שכבה חדשה
        </button>
      </header>
      <p className="field-hint">
        שכבה מרכזת מופעים שאינם של מסגרת בארגון. שכבת חגים צובעת את הימים בלוח ובגרף; שכבת מופעים
        מיועדת לגורם חיצוני, ומופיעה בגרף בקבוצה "חיצוניים". מנהל מערכת עורך כל שכבה, ובנוסף העורכים שנבחרו לה.
      </p>
      {error && <p className="error" role="alert">{error}</p>}
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              {FILE_ONLY && <th>צבע</th>}
              <th>עורכים</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {layers.map((layer) => (
              <tr key={layer.id}>
                <td>
                  {/* SharePoint version: the colour has its own column. */}
                  {!FILE_ONLY && (
                    <span
                      className={layer.kind === HOLIDAYS ? 'swatch holiday-swatch' : 'swatch layer-swatch'}
                      style={{ ['--layer-color' as string]: safeColor(layer.color) }}
                    />
                  )}
                  {layer.icon && <IconImage className="unit-icon" src={layer.icon} />}
                  {layer.name}
                  <small className="tag">{layer.kind === HOLIDAYS ? 'חגים' : 'מופעים'}</small>
                </td>
                {FILE_ONLY && (
                  <td>
                    <ColorPicker
                      name={layer.name}
                      value={layer.color}
                      taken={heldBy(units, layers, { owner: 'layer', id: layer.id })}
                      disabled={coloring || warning !== null}
                      swatch={{ color: layer.color, caption: tableEntry(layer.color)?.name ?? layer.color }}
                      onPick={(color) => color && pickColor(layer, color)}
                    />
                  </td>
                )}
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
                  <button type="button" onClick={() => setDraft({ ...layer, icon: layer.icon ?? '' })}>עריכה</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {layers.length === 0 && <p className="field-hint">אין עדיין שכבות.</p>}
      </div>
      {warning && (
        <ColorWarning
          count={warning.count}
          from={warning.layer.color}
          to={warning.color}
          names={warning.names}
          onContinue={() => saveColor(warning.layer, warning.color)}
          onCancel={() => setWarning(null)}
        />
      )}

      {draft && (
        <LayerDialog
          draft={draft}
          users={users}
          units={units}
          layers={layers}
          choices={settings.unitColorChoices}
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

function LayerDialog({ draft, users, units, layers, choices, onClose, onDone }: {
  draft: LayerDraft;
  /** The colours editors chose (SharePoint version): a layer colour that clears some asks first. */
  choices?: SiteSettings['unitColorChoices'];
  users: User[];
  units: Unit[];
  layers: Layer[];
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;
  // A colour some editor chose for a unit: chosen only after "המשך" in the warning (user, 22.11).
  const [warning, setWarning] = useState<{ color: string; names: string[]; count: number } | null>(null);
  function pickColor(color: string) {
    const cleared = choicesClearedBy(units, layers, choices, { owner: 'layer', id, color });
    if (cleared.count > 0) setWarning({ color, names: cleared.names, count: cleared.count });
    else {
      setWarning(null);
      setForm({ ...form, color });
    }
  }
  const chosen = form.editors.split(',').filter(Boolean);
  const toggle = (userId: string) =>
    setForm({ ...form, editors: (chosen.includes(userId) ? chosen.filter((other) => other !== userId) : [...chosen, userId]).join(',') });
  // Administrators edit every layer anyway.
  const candidates = users.filter((user) => user.active && user.role !== ADMIN);
  const input = { name: form.name, color: form.color, kind: form.kind, editors: chosen, order: form.order ?? '', icon: form.icon };

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'שכבה חדשה'}
      onSave={() => (id ? updateLayer(id, input) : createLayer(input))}
      shownInForm={FILE_ONLY ? noFreeColorShown(units, layers, 'layer', id) : undefined}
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
      {FILE_ONLY ? (
        <>
          <ColorPicker
            name={form.name || 'השכבה'}
            value={form.color || null}
            onPick={(color) => color && pickColor(color)}
            taken={heldBy(units, layers, id ? { owner: 'layer', id } : undefined)}
          />
          {warning && (
            <ColorWarning
              count={warning.count}
              from={form.color}
              to={warning.color}
              names={warning.names}
              onContinue={() => {
                setForm({ ...form, color: warning.color });
                setWarning(null);
              }}
              onCancel={() => setWarning(null)}
            />
          )}
        </>
      ) : (
        <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />
      )}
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
      <IconField value={form.icon} onChange={(icon) => setForm({ ...form, icon })} />
    </EditDialog>
  );
}
