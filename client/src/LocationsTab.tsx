// SharePoint version: the "מיקומים" tab - the places of the list, each with the מסגרת responsible
// for it and its classification (who may choose it in an event, see mayChooseLocation). Managed by
// administrators (any place) and by every editor (the places of their own מסגרת and the מסגרות
// beneath it); see managesLocations.
import { useEffect, useMemo, useState } from 'react';
import {
  createLocation, deleteLocation, fetchLocationNarrowing, fetchLocationUsage, mayManageExisting, mayManageLocation, updateLocation,
} from './api';
import { topUnitOf } from './audience';
import { EditDialog } from './EditDialog';
import {
  byLocationOrder, classificationChoices, classificationHint, classificationOf, deleteLocationWarning, narrowingWarning, newClassification,
} from './locationRules';
import { unitName } from './orphans';
import { LOCAL_PLACE, type Location, type LocationClassification, SHARED_PLACE, type Unit, type User } from './types';
import { unitTree } from './units';

type LocationDraft = { id?: string; name: string; unitId: string; order: string; classification: LocationClassification };

/** The class of a classification's chip (colours in styles.css). */
const chipClass = (classification: LocationClassification) =>
  `location-class ${classification === LOCAL_PLACE ? 'local' : classification === SHARED_PLACE ? 'shared' : 'public'}`;

/** The grey name after each classification choice: the responsible מסגרת, its top מסגרת, or everyone. */
const choiceName = (classification: LocationClassification, unitLabel: string, topLabel: string) =>
  classification === LOCAL_PLACE ? unitLabel : classification === SHARED_PLACE ? topLabel : 'כולם';

export function LocationsTab({ locations, units, currentUser, onChanged }: {
  locations: Location[]; units: Unit[]; currentUser: User; onChanged: () => void;
}) {
  const [draft, setDraft] = useState<LocationDraft | null>(null);
  const unitsById = useMemo(() => new Map(units.map((unit) => [unit.id, unit])), [units]);
  // The מסגרות this user may make responsible for a place: an editor, their own and those beneath it.
  const choices = useMemo(() => {
    const tree = unitTree(units).filter(({ unit }) => mayManageLocation(currentUser, units, unit.id));
    const top = Math.min(...tree.map(({ depth }) => depth));
    return tree.map(({ unit, depth }) => ({ unit, depth: depth - top }));
  }, [units, currentUser]);

  function addNew() {
    const unitId = choices[0]?.unit.id ?? '';
    setDraft({ name: '', unitId, order: '', classification: newClassification(units, unitId) });
  }

  return (
    <div className="panel">
      <header>
        <h2>מיקומים</h2>
        {choices.length > 0 && (
          <button type="button" className="primary" onClick={addNew}>
            מיקום חדש
          </button>
        )}
      </header>
      <p className="hint">
        כל עורך מוסיף מיקומים למסגרת שלו ולמסגרות שמתחתיה. הסיווג קובע מי יכול לבחור את המיקום במופע. מופע במיקום נשלח
        לאישור המסגרת האחראית עליו.
      </p>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              <th>מסגרת אחראית</th>
              <th>סיווג</th>
              <th>סדר תצוגה</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {byLocationOrder(locations).map((location) => {
              const classification = classificationOf(location, units);
              return (
                <tr key={location.id}>
                  <td>{location.name}</td>
                  <td>{unitName(unitsById, location.unitId)}</td>
                  <td><span className={chipClass(classification)}>{classification}</span></td>
                  <td>{location.order ?? ''}</td>
                  <td className="row-actions">
                    {/* Only the places this user manages (an editor: those of their מסגרת and beneath it). */}
                    {mayManageExisting(currentUser, units, location) && (
                      <button
                        type="button"
                        onClick={() => setDraft({
                          id: location.id, name: location.name, unitId: location.unitId, order: String(location.order ?? ''), classification,
                        })}
                      >
                        עריכה
                      </button>
                    )}
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      {locations.length === 0 && <p className="hint">אין עדיין מיקומים ברשימה.</p>}

      {draft && (
        <LocationDialog
          draft={draft}
          choices={choices}
          units={units}
          unitsById={unitsById}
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

function LocationDialog({ draft, choices, units, unitsById, onClose, onDone }: {
  draft: LocationDraft;
  choices: { unit: Unit; depth: number }[];
  units: Unit[];
  unitsById: Map<string, Unit>;
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;
  // The מסגרת it has now, even if this user could not choose it (a מסגרת deleted since, say).
  const current = form.unitId && !choices.some(({ unit }) => unit.id === form.unitId) ? form.unitId : '';
  const unitLabel = unitName(unitsById, form.unitId);
  const topLabel = topUnitOf(unitsById, form.unitId)?.name ?? unitLabel;
  // A top מסגרת has no "מקומי" (as in "למי מוצג").
  const offered = classificationChoices(units, form.unitId);

  // Another responsible מסגרת: a new place starts as it would there ("מקומי", or "משותף" in a top
  // מסגרת); an existing "מקומי" one moved to a top מסגרת becomes "משותף".
  function chooseUnit(unitId: string) {
    const classification = !id ? newClassification(units, unitId) : classificationOf({ unitId, classification: form.classification }, units);
    setForm({ ...form, unitId, classification });
  }

  // Narrowed (another classification or responsible מסגרת): how many future events of other
  // מסגרות at the place would no longer be allowed - an in-page warning; they stay as they are.
  const [narrowed, setNarrowed] = useState({ count: 0, layers: 0 });
  const changedAccess = !!id && (form.unitId !== draft.unitId || form.classification !== draft.classification);
  useEffect(() => {
    setNarrowed({ count: 0, layers: 0 });
    if (!id || !changedAccess || !form.unitId) return;
    let live = true;
    const timer = window.setTimeout(() => {
      fetchLocationNarrowing(id, { unitId: form.unitId, classification: form.classification })
        .then(({ count, layers }) => live && setNarrowed({ count, layers: layers ?? 0 }), () => undefined);
    }, 200);
    return () => {
      live = false;
      window.clearTimeout(timer);
    };
  }, [id, changedAccess, form.unitId, form.classification]);
  const warning = narrowed.count > 0 ? narrowingWarning(narrowed.count, form.classification, unitLabel, topLabel, narrowed.layers) : null;

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'מיקום חדש'}
      onSave={() => {
        const input = { name: form.name, unitId: form.unitId, order: form.order, classification: form.classification };
        return id ? updateLocation(id, input) : createLocation(input);
      }}
      onDelete={id ? () => deleteLocation(id) : undefined}
      deleteWarning={id ? async () => deleteLocationWarning((await fetchLocationUsage(id)).future) : undefined}
      dirty={JSON.stringify(form) !== JSON.stringify(draft)}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם
        <input value={form.name} placeholder="למשל: חדר ישיבות קומה 2" onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      {id && draft.name !== form.name && (
        <p className="field-hint">השם יתעדכן בכל המופעים במיקום "{draft.name}".</p>
      )}
      <label>
        מסגרת אחראית
        <select value={form.unitId} onChange={(e) => chooseUnit(e.target.value)} required>
          {!form.unitId && <option value="" disabled>יש לבחור מסגרת</option>}
          {current && <option value={current} disabled>{unitName(unitsById, current)}</option>}
          {choices.map(({ unit, depth }) => (
            <option key={unit.id} value={unit.id}>
              {'   '.repeat(depth) + unit.name}
            </option>
          ))}
        </select>
      </label>
      <p className="field-hint">עורכי המסגרת האחראית מאשרים מופעים במיקום.</p>
      {form.unitId && (
        <div className="start-as">
          <fieldset className="choices audience-choices">
            <legend>מי יכול לבחור את המיקום</legend>
            {offered.map((classification) => (
              <label key={classification} className="checkbox">
                <input
                  type="radio"
                  name="location-classification"
                  checked={form.classification === classification}
                  onChange={() => setForm({ ...form, classification })}
                />
                {classification} <span className="audience-of">({choiceName(classification, unitLabel, topLabel)})</span>
              </label>
            ))}
          </fieldset>
          <p className="field-hint">{classificationHint(form.classification, unitLabel, topLabel)}</p>
        </div>
      )}
      {warning && (
        <div className="color-warning" role="alert">
          <p className="color-warning-title">{warning.title}</p>
          <p>{warning.text}</p>
        </div>
      )}
      <label>
        סדר תצוגה
        <input type="number" value={form.order} placeholder="אחרון" onChange={(e) => setForm({ ...form, order: e.target.value })} />
      </label>
    </EditDialog>
  );
}
