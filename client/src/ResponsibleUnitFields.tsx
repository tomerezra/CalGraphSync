// SharePoint version: the parts the edit windows of "מיקומים" (LocationsTab.tsx) and "מרחבים"
// (SpacesTab.tsx) share - the classification's chip, choosing the responsible מסגרת (and the
// classification that follows it), the check of who would no longer be allowed after a narrowing, and
// the classification's choices. Each tab keeps its own words and warnings.
import { type ReactNode, useEffect, useState } from 'react';
import { topUnitOf } from './audience';
import { classificationChoices, classificationOf, newClassification } from './locationRules';
import { unitName } from './orphans';
import { LOCAL_PLACE, type LocationClassification, SHARED_PLACE, type Unit } from './types';

/** The class of a classification's chip (colours in styles.css). */
export const chipClass = (classification: LocationClassification) =>
  `location-class ${classification === LOCAL_PLACE ? 'local' : classification === SHARED_PLACE ? 'shared' : 'public'}`;

type Classified = { unitId: string; classification: LocationClassification };

/**
 * The responsible מסגרת of the form: its name, its top מסגרת's name, the classifications it offers (a
 * top מסגרת has no "מקומי", as in "למי מוצג"), and choosing another one - a new record starts as it
 * would there ("מקומי", or "משותף" in a top מסגרת); an existing "מקומי" one moved to a top מסגרת
 * becomes "משותף".
 */
export function responsibleUnit<F extends Classified>(
  id: string | undefined,
  form: F,
  setForm: (form: F) => void,
  units: Unit[],
  unitsById: Map<string, Unit>,
) {
  const unitLabel = unitName(unitsById, form.unitId);
  const topLabel = topUnitOf(unitsById, form.unitId)?.name ?? unitLabel;
  const offered = classificationChoices(units, form.unitId);
  function chooseUnit(unitId: string) {
    const classification = !id ? newClassification(units, unitId) : classificationOf({ unitId, classification: form.classification }, units);
    setForm({ ...form, unitId, classification });
  }
  return { unitLabel, topLabel, offered, chooseUnit };
}

/**
 * Narrowed (another classification or responsible מסגרת of an existing record): what would no longer
 * be allowed, looked up shortly after the change (`check`); `empty()` while nothing is narrowed.
 */
export function useNarrowing<T>(
  id: string | undefined,
  draft: Classified,
  form: Classified,
  check: (id: string, access: Classified) => Promise<T>,
  empty: () => T,
) {
  const [narrowed, setNarrowed] = useState<T>(empty);
  const changedAccess = !!id && (form.unitId !== draft.unitId || form.classification !== draft.classification);
  useEffect(() => {
    setNarrowed(empty());
    if (!id || !changedAccess || !form.unitId) return;
    let live = true;
    const timer = window.setTimeout(() => {
      check(id, { unitId: form.unitId, classification: form.classification }).then((found) => live && setNarrowed(found), () => undefined);
    }, 200);
    return () => {
      live = false;
      window.clearTimeout(timer);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [id, changedAccess, form.unitId, form.classification]);
  return narrowed;
}

/** "מסגרת אחראית": the מסגרות offered, and the one it has now even if it cannot be chosen (`current`). */
export function ResponsibleUnitSelect({ value, current, choices, unitsById, onChange }: {
  value: string;
  current: string;
  choices: { unit: Unit; depth: number }[];
  unitsById: Map<string, Unit>;
  onChange: (unitId: string) => void;
}) {
  return (
    <label>
      מסגרת אחראית
      <select value={value} onChange={(e) => onChange(e.target.value)} required>
        {!value && <option value="" disabled>יש לבחור מסגרת</option>}
        {current && <option value={current} disabled>{unitName(unitsById, current)}</option>}
        {choices.map(({ unit, depth }) => (
          <option key={unit.id} value={unit.id}>
            {'   '.repeat(depth) + unit.name}
          </option>
        ))}
      </select>
    </label>
  );
}

/** The classification's choices, each with a grey name after it (`nameOf`); `children` after them. */
export function ClassificationChoices({ legend, name, offered, value, nameOf, onChange, children }: {
  legend: string;
  name: string;
  offered: LocationClassification[];
  value: LocationClassification;
  nameOf: (classification: LocationClassification) => string;
  onChange: (classification: LocationClassification) => void;
  children?: ReactNode;
}) {
  return (
    <div className="start-as">
      <fieldset className="choices audience-choices">
        <legend>{legend}</legend>
        {offered.map((classification) => (
          <label key={classification} className="checkbox">
            <input
              type="radio"
              name={name}
              checked={value === classification}
              onChange={() => onChange(classification)}
            />
            {classification} <span className="audience-of">({nameOf(classification)})</span>
          </label>
        ))}
      </fieldset>
      {children}
    </div>
  );
}
