import { useMemo, useState } from 'react';
import { createRequest, createUnit, deleteUnit, fetchAllEvents, FILE_ONLY, mayMarkUnit, setUnitApproval, updateUnit } from './api';
import { safeColor } from './colors';
import { ColorField, DEFAULT_COLOR, EditDialog } from './EditDialog';
import { IconField, IconImage } from './IconField';
import { applyPalette, firstFreeColor, freeColors, isTopUnit, noFreeColorShown } from './palette';
import { AutoColorField, PaletteField } from './PaletteField';
import { ADMIN, type Layer, type SiteSettings, type Unit, type User } from './types';
import { byId } from './helpers';
import { termName } from './audience';
import { editableUnitIds, internalByLevel, NEW_EVENT_LABEL, newEventChoices, newEventSetting, shownNewEventChoice, unitTree } from './units';

// `audienceDefault` '' clears a unit's "משותף" as a starting value when saved (see unitFrom).
type UnitDraft = Omit<Unit, 'id' | 'order' | 'audienceDefault'> & { id?: string; order: string; audienceDefault?: Unit['audienceDefault'] | '' };

export function UnitsTab({ units, layers, settings, currentUser, onChanged, onRequested }: {
  units: Unit[];
  /** For the colours already taken (SharePoint version). */
  layers: Layer[];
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
  // SharePoint version, an administrator: a new unit's events start out internal by the level rule
  // where it is placed (see UnitDialog). An editor never sets it.
  const internalFor = (parentId: string) =>
    FILE_ONLY && isAdmin ? { internalDefault: internalByLevel(byId(units), parentId) } : {};
  // SharePoint version: "דורשת אישור", set on its own, at once, by an administrator or an editor of
  // the top מסגרת (for those beneath it); shown to anyone else who sees the list, without changing it.
  const [marking, setMarking] = useState<string | null>(null);
  async function mark(unit: Unit, needsApproval: boolean) {
    setMarking(unit.id);
    setError(null);
    try {
      await setUnitApproval(unit.id, needsApproval);
      onChanged();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'השמירה נכשלה');
    } finally {
      setMarking(null);
    }
  }

  return (
    <>
    <div className="panel">
      <header>
        <h2>מסגרות</h2>
        <button
          type="button"
          className="primary"
          onClick={() => {
            const parentId = tree[0]?.unit.id ?? '';
            // A new top unit starts with the first free colour of the list (SharePoint version).
            const color = FILE_ONLY && !parentId ? firstFreeColor(units, layers, 'top') : DEFAULT_COLOR;
            setDraft({ name: '', parentId, color, order: '', icon: '', ...internalFor(parentId) });
          }}
        >
          מסגרת חדשה
        </button>
      </header>
      {error && <p className="error" role="alert">{error}</p>}
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              <th>סדר תצוגה</th>
              {FILE_ONLY && <th title="הוספה, שינוי ומחיקה של מופעים במסגרת נשלחים לאישור המסגרת שמעליה (חוץ ממופעים מקומיים)">דורשת אישור</th>}
              <th />
            </tr>
          </thead>
          <tbody>
            {tree.map(({ unit, depth }) => (
              <tr key={unit.id}>
                <td style={{ paddingInlineStart: 12 + depth * 24 }}>
                  <span className="swatch" style={{ background: safeColor(unit.color) }} />
                  {unit.icon && <IconImage className="unit-icon" src={unit.icon} />}
                  {unit.name}
                </td>
                <td>{unit.order ?? ''}</td>
                {FILE_ONLY && (
                  <td>
                    <input
                      type="checkbox"
                      aria-label={`${unit.name} דורשת אישור`}
                      checked={unit.needsApproval === true}
                      disabled={marking !== null || !mayMarkUnit(currentUser, units, unit.id)}
                      onChange={(e) => mark(unit, e.target.checked)}
                    />
                  </td>
                )}
                <td>
                  <button
                    type="button"
                    onClick={() => setDraft({ name: '', parentId: unit.id, color: safeColor(unit.color), order: '', icon: '', ...internalFor(unit.id) })}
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
          allUnits={units}
          layers={layers}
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

/** Whether `color` is one of the family colours still free for the unit `id`. */
const freeHas = (units: Unit[], layers: Layer[], id: string | undefined, color: string) =>
  freeColors(units, layers, 'top', id).some((entry) => entry.color === color.toLowerCase());

function UnitDialog({ draft, units, allUnits, layers, mayBeTop, askOnly, ownOnly = false, onClose, onDone }: {
  draft: UnitDraft;
  units: Unit[];
  /** Every unit and layer: for the colours already taken, and the colour this unit would get. */
  allUnits: Unit[];
  layers: Layer[];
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
  // Once the administrator chooses how its new events start, a new unit's choice no longer follows its parent.
  const [internalTouched, setInternalTouched] = useState(false);
  const id = draft.id;
  // How new events start is never asked for in an editor's request.
  // Nor whether it needs approval: set on its own, in the list (see UnitsTab).
  const { id: _, internalDefault: __, audienceDefault: ____, needsApproval: ___, ...all } = form;
  // SharePoint version: only a top unit has a colour to choose; any other's comes from the unit above.
  const isTop = isTopUnit(allUnits, { id: id ?? '', parentId: form.parentId });
  const chooses = !FILE_ONLY || isTop;
  // Who a new event's starting choice shows it to, in grey after the term: the unit itself, the unit
  // above it ("משותף" of a unit with a parent), or everyone.
  const newEventShownTo = (choice: 'local' | 'shared' | 'all') => {
    if (choice === 'all') return 'כולם';
    if (choice === 'shared' && !isTop) return byId(allUnits).get(form.parentId)?.name ?? 'המסגרת שמעל';
    return form.name.trim() || 'המסגרת';
  };
  const fields = ownOnly ? (chooses ? { color: form.color, icon: form.icon } : { icon: form.icon }) : all;
  // The colour the unit would get where it is placed in the form (see applyPalette).
  const autoColor = useMemo(() => {
    const unitId = id ?? '__new';
    const placed: Unit = { ...allUnits.find((unit) => unit.id === id), ...form, audienceDefault: form.audienceDefault || undefined, id: unitId, order: form.order === '' ? Number.MAX_SAFE_INTEGER : Number(form.order) };
    // New, or moved: the first free shade there (as when saved, see placeUnit in files/units.ts).
    if (allUnits.find((unit) => unit.id === id)?.parentId !== form.parentId) {
      delete placed.shade;
      placed.color = '';
    }
    const others = allUnits.filter((unit) => unit.id !== unitId);
    return applyPalette([...others, placed], layers).units.find((unit) => unit.id === unitId)?.color ?? form.color;
  }, [allUnits, layers, form, id]);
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
      shownInForm={FILE_ONLY && isTop ? noFreeColorShown(allUnits, layers, 'top', id) : undefined}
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
            {ownOnly ? (chooses ? 'במסגרת שלך אפשר לבקש לשנות את הצבע והסמל. ' : 'במסגרת שלך אפשר לבקש לשנות את הסמל. ') : ''}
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
        <select
          value={form.parentId}
          onChange={(e) => {
            const parentId = e.target.value;
            // Made a top unit: it needs a free colour of the list (SharePoint version).
            const free = FILE_ONLY && !parentId ? firstFreeColor(allUnits, layers, 'top', id) : '';
            const keeps = !FILE_ONLY || parentId || free === '' || freeHas(allUnits, layers, id, form.color);
            // A new unit's choice follows the level rule where it is placed, until changed by hand;
            // a unit that moves keeps its own - "משותף" moved to the top stays "משותף", the top
            // unit's (user decision, 17.11; as saved, see unitFrom).
            const follows = !id && form.internalDefault !== undefined && !internalTouched;
            const sharedUp = !follows && form.audienceDefault === 'parent'
              && isTopUnit(allUnits, { id: id ?? '', parentId });
            setForm({
              ...form, parentId, color: keeps ? form.color : free,
              ...(follows ? { internalDefault: internalByLevel(byId(allUnits), parentId) } : {}),
              ...(sharedUp ? newEventSetting('shared', true) : {}),
            });
          }}
        >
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
        {!FILE_ONLY && <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />}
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
      {FILE_ONLY && (isTop ? (
        <PaletteField
          value={form.color}
          onChange={(color) => setForm({ ...form, color })}
          units={allUnits}
          layers={layers}
          owner="top"
          id={id}
        />
      ) : (
        <AutoColorField color={autoColor} />
      ))}
      <IconField value={form.icon} onChange={(icon) => setForm({ ...form, icon })} />
      {/* An editor sees it read only: an existing unit's choice, or the one a new unit gets where it
          is placed (user decision; the request never carries it, see unitRequest). */}
      {FILE_ONLY && (
        <div className="start-as">
          <fieldset className="choices audience-choices" disabled={askOnly}>
            <legend>{NEW_EVENT_LABEL}</legend>
            {/* Follows the parent chosen in the dialog right now (none yet = a top מסגרת). */}
            {newEventChoices(isTop).map((choice) => (
              <label key={choice} className="checkbox">
                <input
                  type="radio"
                  name="new-event-start"
                  checked={shownNewEventChoice(byId(allUnits), form, isTop) === choice}
                  onChange={() => {
                    setInternalTouched(true);
                    setForm({ ...form, ...newEventSetting(choice, isTop) });
                  }}
                />
                {/* As "למי מוצג" in the event form: the term, and in grey who it is shown to. */}
                {choice === 'all' ? 'ציבורי' : termName(choice)}{' '}
                <span className="audience-of">({newEventShownTo(choice)})</span>
              </label>
            ))}
          </fieldset>
          <p className="field-hint">
            {askOnly && 'רק מנהל מערכת יכול לשנות. '}אפשר לבחור אחרת בכל מופע.
          </p>
        </div>
      )}
    </EditDialog>
  );
}
