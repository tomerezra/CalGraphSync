// SharePoint version: the "מיקומים" tab - the places of the list, each with the מסגרת responsible
// for it. Managed by administrators (any place) and by editors of a top מסגרת (places of the
// מסגרות in their branch); see managesLocations.
import { useMemo, useState } from 'react';
import { createLocation, deleteLocation, fetchLocationUsage, mayManageExisting, mayManageLocation, updateLocation } from './api';
import { EditDialog } from './EditDialog';
import { byLocationOrder, deleteLocationWarning } from './locationRules';
import { unitName } from './orphans';
import type { Location, Unit, User } from './types';
import { unitTree } from './units';

type LocationDraft = { id?: string; name: string; unitId: string; order: string };

export function LocationsTab({ locations, units, currentUser, onChanged }: {
  locations: Location[]; units: Unit[]; currentUser: User; onChanged: () => void;
}) {
  const [draft, setDraft] = useState<LocationDraft | null>(null);
  const unitsById = useMemo(() => new Map(units.map((unit) => [unit.id, unit])), [units]);
  // The מסגרות this user may make responsible for a place.
  const choices = useMemo(() => unitTree(units).filter(({ unit }) => mayManageLocation(currentUser, units, unit.id)), [units, currentUser]);

  return (
    <div className="panel">
      <header>
        <h2>מיקומים</h2>
        <button type="button" className="primary" onClick={() => setDraft({ name: '', unitId: choices[0]?.unit.id ?? '', order: '' })}>
          מיקום חדש
        </button>
      </header>
      <p className="hint">
        בקטגוריה שמחייבת מיקום, כל מסגרת יכולה לבחור מיקום מהרשימה. מופע במיקום נשלח לאישור המסגרת האחראית עליו (עורכיה
        ומנהל מערכת שומרים ישירות).
      </p>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              <th>מסגרת אחראית</th>
              <th>סדר תצוגה</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {byLocationOrder(locations).map((location) => (
              <tr key={location.id}>
                <td>{location.name}</td>
                <td>{unitName(unitsById, location.unitId)}</td>
                <td>{location.order ?? ''}</td>
                <td>
                  {/* Only the places this user manages (an editor: those of their branch). */}
                  {mayManageExisting(currentUser, units, location) && (
                    <button type="button" onClick={() => setDraft({ ...location, order: String(location.order ?? '') })}>עריכה</button>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {locations.length === 0 && <p className="hint">אין עדיין מיקומים ברשימה.</p>}

      {draft && (
        <LocationDialog
          draft={draft}
          choices={choices}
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

function LocationDialog({ draft, choices, unitsById, onClose, onDone }: {
  draft: LocationDraft;
  choices: { unit: Unit; depth: number }[];
  unitsById: Map<string, Unit>;
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;
  // The מסגרת it has now, even if this user could not choose it (a מסגרת deleted since, say).
  const current = form.unitId && !choices.some(({ unit }) => unit.id === form.unitId) ? form.unitId : '';

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'מיקום חדש'}
      onSave={() => (id ? updateLocation(id, form) : createLocation(form))}
      onDelete={id ? () => deleteLocation(id) : undefined}
      deleteWarning={id ? async () => deleteLocationWarning((await fetchLocationUsage(id)).future) : undefined}
      dirty={JSON.stringify(form) !== JSON.stringify(draft)}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      {id && draft.name !== form.name && (
        <p className="field-hint">השם יתעדכן בכל המופעים במיקום "{draft.name}".</p>
      )}
      <label>
        מסגרת אחראית
        <select value={form.unitId} onChange={(e) => setForm({ ...form, unitId: e.target.value })} required>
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
      <label>
        סדר תצוגה
        <input type="number" value={form.order} placeholder="אחרון" onChange={(e) => setForm({ ...form, order: e.target.value })} />
      </label>
    </EditDialog>
  );
}
