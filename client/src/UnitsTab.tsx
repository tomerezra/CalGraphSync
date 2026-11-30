import { useMemo, useState } from 'react';
import {
  createRequest, createUnit, deleteUnit, fetchAllEvents, fetchSpaces, fetchStays, FILE_ONLY, mayMarkUnit, setOccupancyColor, setUnitApproval,
  setUnitColor, setUnitSchedulable, updateUnit,
} from './api';
import { israelIsoDate, showDateRange } from './dates';
import { futureStaysOf, occupancyColorOf, stayLine, unitDeletionEffect, unitDeletionNote, unmarkWarning } from './occupancyRules';
import { ColorPicker } from './ColorPicker';
import { ColorWarning } from './ColorWarning';
import { safeColor } from './colors';
import { ColorField, DEFAULT_COLOR, EditDialog } from './EditDialog';
import { IconField, IconImage } from './IconField';
import { isTopUnit } from './palette';
import { choicesClearedBy, colorColumn, isBeneath } from './unitColors';
import { ADMIN, type Layer, type SiteSettings, type Space, type Stay, type Unit, type User } from './types';
import { byId } from './helpers';
import { termName, topUnitOf } from './audience';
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

  // SharePoint version: the "צבע" column - saved at once (see setUnitColor). An administrator's
  // colour that clears editors' choices waits for "המשך" in the warning under the table.
  const [coloring, setColoring] = useState<string | null>(null);
  const [warning, setWarning] = useState<{ unit: Unit; color: string; names: string[]; count: number; ids: string[] } | null>(null);
  async function saveColor(unit: Unit, color: string | null) {
    setColoring(unit.id);
    setError(null);
    setWarning(null);
    try {
      await setUnitColor(unit.id, color);
      onChanged();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'השמירה נכשלה');
    } finally {
      setColoring(null);
    }
  }
  function pickColor(unit: Unit, color: string | null) {
    if (isAdmin && color) {
      const cleared = choicesClearedBy(units, layers, settings.unitColorChoices, { owner: 'top', id: unit.id, color });
      if (cleared.count > 0) {
        setError(null);
        setWarning({ unit, color, names: cleared.names, count: cleared.count, ids: cleared.cleared.map((choice) => choice.unitId) });
        return;
      }
    }
    saveColor(unit, color);
  }
  // SharePoint version, "תעסוקה" (an administrator's): "ניתן לשיבוץ" and the colour in the occupancy
  // graph, each saved at once. Unmarking a מסגרת with stays from today on waits for the warning under
  // the table (the stays stay).
  const occupancy = FILE_ONLY && isAdmin;
  const [scheduling, setScheduling] = useState<string | null>(null);
  const [unmark, setUnmark] = useState<{ unit: Unit; stays: Stay[]; spaces: Space[] } | null>(null);
  async function saveOccupancy(unit: Unit, action: () => Promise<unknown>) {
    setScheduling(unit.id);
    setError(null);
    setUnmark(null);
    try {
      await action();
      onChanged();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'השמירה נכשלה');
    } finally {
      setScheduling(null);
    }
  }
  async function schedule(unit: Unit, schedulable: boolean) {
    if (!schedulable) {
      setScheduling(unit.id);
      try {
        const [stays, spaces] = await Promise.all([fetchStays(), fetchSpaces()]);
        const future = futureStaysOf(stays, unit.id, israelIsoDate(new Date()));
        if (future.length) {
          setError(null);
          setUnmark({ unit, stays: future, spaces });
          return;
        }
      } catch (err) {
        setError(err instanceof Error ? err.message : 'הטעינה נכשלה');
        return;
      } finally {
        setScheduling(null);
      }
    }
    saveOccupancy(unit, () => setUnitSchedulable(unit.id, schedulable));
  }
  const unmarking = unmark ? unmarkWarning(unmark.unit.name, unmark.stays.length) : null;

  const colorCell = (unit: Unit) => {
    const column = colorColumn(currentUser, isAdmin, units, layers, settings.unitColorChoices, unit.id);
    if (column.kind !== 'active') {
      return (
        <div className={`unit-color ${column.kind}`}>
          <button type="button" className="unit-color-swatch" disabled aria-label={`צבע של ${unit.name}: ${column.caption}`}>
            <span style={{ background: safeColor(column.color) }} />
          </button>
          <span className="unit-color-caption">
            {column.kind === 'locked' && <span className="lock-mark" />}
            {column.caption}
          </span>
        </div>
      );
    }
    return (
      <ColorPicker
        name={unit.name}
        value={column.value}
        parent={column.parent}
        taken={column.taken}
        disabled={coloring !== null || warning !== null}
        swatch={{ color: column.color, caption: column.caption }}
        onPick={(color) => pickColor(unit, color)}
      />
    );
  };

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
            setDraft({ name: '', parentId, color: DEFAULT_COLOR, order: '', icon: '', ...internalFor(parentId) });
          }}
        >
          מסגרת חדשה
        </button>
      </header>
      {error && <p className="error" role="alert">{error}</p>}
      {occupancy && (
        <p className="hint">
          "ניתן לשיבוץ": המסגרת מופיעה ברשימת המסגרות שנפתחת ב־"+" בגרף "תעסוקה". ריבוע הצבע שלידו הוא הצבע של המסגרת בגרף "תעסוקה" – של
          השיבוצים שלה ושל רקע המרחבים שהיא אחראית עליהם. לחיצה עליו משנה אותו. לכל מסגרת יש צבע כזה, גם אם היא לא מסומנת.
        </p>
      )}
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              {FILE_ONLY && <th>צבע</th>}
              <th>סדר תצוגה</th>
              {FILE_ONLY && <th title="הוספה, שינוי ומחיקה של מופעים במסגרת נשלחים לאישור המסגרת שמעליה (חוץ ממופעים מקומיים)">דורשת אישור</th>}
              {occupancy && <th>ניתן לשיבוץ</th>}
              <th />
            </tr>
          </thead>
          <tbody>
            {tree.map(({ unit, depth }) => (
              <tr key={unit.id}>
                <td style={{ paddingInlineStart: 12 + depth * 24 }}>
                  {/* SharePoint version: the colour has its own column. */}
                  {!FILE_ONLY && <span className="swatch" style={{ background: safeColor(unit.color) }} />}
                  {unit.icon && <IconImage className="unit-icon" src={unit.icon} />}
                  {unit.name}
                </td>
                {FILE_ONLY && <td>{colorCell(unit)}</td>}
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
                {occupancy && (
                  <td>
                    <div className="mark-cell">
                      <input
                        type="checkbox"
                        aria-label={`${unit.name} ניתן לשיבוץ`}
                        checked={unit.schedulable === true}
                        disabled={scheduling !== null || unmark !== null}
                        onChange={(e) => schedule(unit, e.target.checked)}
                      />
                      {/* Every מסגרת has a colour in the graph, marked or not (an automatic one until chosen). */}
                      <ColorPicker
                        name={`${unit.name} בגרף "תעסוקה"`}
                        value={occupancyColorOf(units, unit.id)}
                        disabled={scheduling !== null}
                        swatch={{ color: occupancyColorOf(units, unit.id), caption: '' }}
                        onPick={(color) => color && saveOccupancy(unit, () => setOccupancyColor(unit.id, color))}
                      />
                    </div>
                  </td>
                )}
                <td>
                  <button
                    type="button"
                    onClick={() => setDraft({ name: '', parentId: unit.id, color: safeColor(unit.color), order: '', icon: '', ...internalFor(unit.id) })}
                  >
                    הוספת תת-מסגרת
                  </button>{' '}
                  {/* An editor's own unit: only its icon - and colour, in the server version (see UnitDialog). */}
                  <button type="button" onClick={() => setDraft({ ...unit, order: String(unit.order ?? '') })}>
                    עריכה
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {unmark && unmarking && (
        <div className="color-warning" role="alert">
          <p className="color-warning-title">{unmarking.title}</p>
          <p>{unmarking.text}</p>
          <ul>
            {unmark.stays.map((stay) => <li key={stay.id}>{stayLine(stay, unmark.spaces, showDateRange)}</li>)}
          </ul>
          <p>{unmarking.after}</p>
          <div className="color-warning-actions">
            <button type="button" className="primary" onClick={() => saveOccupancy(unmark.unit, () => setUnitSchedulable(unmark.unit.id, false))}>
              הסרת הסימון
            </button>
            <button type="button" onClick={() => setUnmark(null)}>ביטול</button>
          </div>
        </div>
      )}
      {warning && (
        <ColorWarning
          count={warning.count}
          // "תחת <top>" only when every unit it clears is beneath it.
          topName={warning.ids.every((id) => isBeneath(units, warning.unit.id, id)) ? warning.unit.name : undefined}
          from={warning.unit.color}
          to={warning.color}
          names={warning.names}
          onContinue={() => saveColor(warning.unit, warning.color)}
          onCancel={() => setWarning(null)}
        />
      )}

      {draft && (
        <UnitDialog
          draft={draft}
          // An editor can place a unit only under their own unit or beneath it.
          units={units.filter((unit) => mine.has(unit.id))}
          allUnits={units}
          mayBeTop={isAdmin}
          // An editor's change waits for an administrator's approval.
          askOnly={!isAdmin}
          ownOnly={!isAdmin && draft.id === currentUser.unitId}
          occupancy={occupancy}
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

function UnitDialog({ draft, units, allUnits, mayBeTop, askOnly, ownOnly = false, occupancy = false, onClose, onDone }: {
  draft: UnitDraft;
  units: Unit[];
  /** Every unit: whether this one is a top unit, and the level rule. */
  allUnits: Unit[];
  /** Whether the unit may be placed at the top, with no unit above it. */
  mayBeTop: boolean;
  /** An editor: the change is sent to an administrator as a request instead of being made. */
  askOnly: boolean;
  /** An editor's own unit: only its icon (and in the server version, its colour) can be asked for. */
  ownOnly?: boolean;
  /** SharePoint version, an administrator: deleting says what becomes of the unit's stays in "תעסוקה". */
  occupancy?: boolean;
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
  const isTop = isTopUnit(allUnits, { id: id ?? '', parentId: form.parentId });
  // Who a new event's starting choice shows it to, in grey after the term: the unit itself, its whole
  // group by the top unit's name ("משותף" of a unit with a parent), or everyone.
  const newEventShownTo = (choice: 'local' | 'shared' | 'all') => {
    if (choice === 'all') return 'כולם';
    // "משותף" is shown to the whole group: its top מסגרת by name (see topUnitOf in audience.ts).
    if (choice === 'shared' && !isTop) return topUnitOf(allUnits, form.parentId)?.name ?? 'המסגרת שמעל';
    return form.name.trim() || 'המסגרת';
  };
  // SharePoint version: the colour is never sent with the unit - a top unit's is set on its own by
  // an administrator (a new one gets the first free colour), the colours beneath are the editors'.
  const { color: _color, ...uncolored } = all;
  const sent = FILE_ONLY ? uncolored : all;
  const fields = ownOnly ? (FILE_ONLY ? { icon: form.icon } : { color: form.color, icon: form.icon }) : sent;
  const { color: __color, ...formUncolored } = form;
  const saved = FILE_ONLY ? formUncolored : form;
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
      onSave={() => (askOnly ? ask(id ? 'עדכון' : 'הוספה') : id ? updateUnit(id, saved) : createUnit(saved))}
      onDelete={id && !ownOnly ? (withEvents) => (askOnly ? ask('מחיקה') : deleteUnit(id, withEvents)) : undefined}
      // An administrator may delete the unit together with its events.
      countEvents={id && !askOnly ? () => fetchAllEvents().then((all) => all.filter((event) => event.unitId === id).length) : undefined}
      deleteNote={id && occupancy
        ? () => fetchStays().then((stays) => unitDeletionNote(unitDeletionEffect(stays, id, israelIsoDate(new Date()))))
        : undefined}
      saveLabel={askOnly ? 'שליחה לאישור' : undefined}
      dirty={note !== '' || JSON.stringify(form) !== JSON.stringify(draft)}
      onClose={onClose}
      onDone={onDone}
    >
      {askOnly && (
        <div className="locked-note">
          <p>
            {ownOnly ? (FILE_ONLY ? 'במסגרת שלך אפשר לבקש לשנות את הסמל. ' : 'במסגרת שלך אפשר לבקש לשנות את הצבע והסמל. ') : ''}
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
            // A new unit's choice follows the level rule where it is placed, until changed by hand;
            // a unit that moves keeps its own - "משותף" moved to the top stays "משותף", the top
            // unit's (user decision, 17.11; as saved, see unitFrom).
            const follows = !id && form.internalDefault !== undefined && !internalTouched;
            const sharedUp = !follows && form.audienceDefault === 'parent'
              && isTopUnit(allUnits, { id: id ?? '', parentId });
            setForm({
              ...form, parentId,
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
