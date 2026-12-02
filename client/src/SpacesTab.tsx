// SharePoint version, "תעסוקה": the "מרחבים" tab (an administrator's) - the spaces that are the rows
// of the occupancy graph, each with its responsible מסגרת, classification (which מסגרות may be
// placed in it, see classificationAllows) and active state; and at the top, the owners of drafts
// B and C. Modelled on the "מיקומים" tab. The rows are reordered by dragging their handle ⋮⋮ (or with
// the arrow keys on it); the order is the order of the graph's rows, for everyone.
import type React from 'react';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { createSpace, deleteSpace, fetchSpaceNarrowing, fetchSpaces, fetchStays, orderSpaces, saveDraftOwners, updateSpace } from './api';
import { topUnitOf } from './audience';
import { showDateRange } from './dates';
import { EditDialog } from './EditDialog';
import { message } from './helpers';
import { classificationChoices, classificationOf, newClassification } from './locationRules';
import { movedIds, ownerChangeText, planName, planSuffix, quotedSpace, spaceClassHint, spaceInUse, spaceNarrowingWarning } from './occupancyRules';
import { unitName } from './orphans';
import { LOCAL_PLACE, type LocationClassification, SHARED_PLACE, type SiteSettings, type Space, type Stay, type Unit } from './types';
import { unitTree } from './units';

type SpaceDraft = { id?: string; name: string; unitId: string; classification: LocationClassification; active: boolean };

/** The class of a classification's chip (the colours of "מיקומים", in styles.css). */
const chipClass = (classification: LocationClassification) =>
  `location-class ${classification === LOCAL_PLACE ? 'local' : classification === SHARED_PLACE ? 'shared' : 'public'}`;

/** The six dots of the handle (as the approved canvas); also shown inline in the help text. */
export const GRIP = (
  <svg width="10" height="16" viewBox="0 0 10 16" aria-hidden="true">
    <g fill="currentColor">
      <circle cx="2.5" cy="3" r="1.5" /><circle cx="7.5" cy="3" r="1.5" />
      <circle cx="2.5" cy="8" r="1.5" /><circle cx="7.5" cy="8" r="1.5" />
      <circle cx="2.5" cy="13" r="1.5" /><circle cx="7.5" cy="13" r="1.5" />
    </g>
  </svg>
);

export function SpacesTab({ units, settings, onChanged }: { units: Unit[]; settings: SiteSettings; onChanged: () => void }) {
  const [spaces, setSpaces] = useState<Space[]>([]);
  const [stays, setStays] = useState<Stay[]>([]);
  const [error, setError] = useState<string | null>(null);
  const [draft, setDraft] = useState<SpaceDraft | null>(null);
  /** The row whose message is open: why it cannot be deleted, or the question before deleting it. */
  const [rowMessage, setRowMessage] = useState<{ id: string; kind: 'in-use' | 'confirm' } | null>(null);
  const [busy, setBusy] = useState(false);
  const unitsById = useMemo(() => new Map(units.map((unit) => [unit.id, unit])), [units]);

  const load = useCallback(() => {
    fetchSpaces().then(setSpaces, (e) => setError(message(e, 'הטעינה נכשלה')));
    fetchStays().then(setStays, (e) => setError(message(e, 'הטעינה נכשלה')));
  }, []);
  useEffect(load, [load]);
  const changed = () => {
    load();
    onChanged();
  };

  // The order: a row is dragged by its handle only (the row is draggable while the handle is held).
  // On a drop the list is shown in its new order at once, and saved; a failure loads it again.
  const [grabbed, setGrabbed] = useState<string | null>(null);
  const [dragged, setDragged] = useState<string | null>(null);
  const [dropAt, setDropAt] = useState<{ id: string; after: boolean } | null>(null);
  const [flashed, setFlashed] = useState<string | null>(null);
  const tableRef = useRef<HTMLTableElement>(null);
  useEffect(() => {
    if (!flashed) return;
    const timer = setTimeout(() => setFlashed(null), 1200);
    return () => clearTimeout(timer);
  }, [flashed]);
  // The handle let go without a drag (anywhere on the page): the row is not draggable again.
  useEffect(() => {
    if (!grabbed) return;
    const release = () => setGrabbed(null);
    window.addEventListener('mouseup', release);
    return () => window.removeEventListener('mouseup', release);
  }, [grabbed]);
  function endDrag() {
    setGrabbed(null);
    setDragged(null);
    setDropAt(null);
  }
  async function saveOrder(ids: string[], movedId: string, keepFocus = false) {
    if (ids.join('\n') === spaces.map((space) => space.id).join('\n')) return;
    const byId = new Map(spaces.map((space) => [space.id, space]));
    setSpaces(ids.map((id) => byId.get(id)!));
    setFlashed(movedId);
    if (keepFocus) {
      requestAnimationFrame(() => tableRef.current?.querySelector<HTMLElement>(`[data-handle="${CSS.escape(movedId)}"]`)?.focus());
    }
    setBusy(true);
    setError(null);
    try {
      await orderSpaces(ids);
      changed();
    } catch (err) {
      setError(message(err, 'השמירה נכשלה'));
      load();
    } finally {
      setBusy(false);
    }
  }
  const dropSpot = (e: React.DragEvent<HTMLTableRowElement>, id: string) => {
    const rect = e.currentTarget.getBoundingClientRect();
    return { id, after: e.clientY > rect.top + rect.height / 2 };
  };

  /** Stays in each space, in every plan (a space with any cannot be deleted). */
  const counts = useMemo(() => {
    const result = new Map<string, number>();
    for (const stay of stays) result.set(stay.spaceId, (result.get(stay.spaceId) ?? 0) + 1);
    return result;
  }, [stays]);

  async function run(action: () => Promise<unknown>) {
    setBusy(true);
    setError(null);
    try {
      await action();
      changed();
    } catch (err) {
      setError(message(err, 'השמירה נכשלה'));
    } finally {
      setBusy(false);
    }
  }

  function addNew() {
    const unitId = unitTree(units)[0]?.unit.id ?? '';
    setDraft({ name: '', unitId, classification: newClassification(units, unitId), active: true });
  }

  return (
    <div className="panel">
      <header>
        <h2>מרחבים</h2>
        <button type="button" className="primary" onClick={addNew}>
          מרחב חדש
        </button>
      </header>
      <DraftOwners units={units} settings={settings} stays={stays} onChanged={changed} />
      <p className="hint">
        מרחבים הם השורות בגרף "תעסוקה". הם נפרדים מ"מיקומים" של מופעים. הסיווג קובע אילו מסגרות אפשר לשבץ במרחב: מקומי – המסגרת
        האחראית ומה שמתחתיה; משותף – כל המסגרות תחת אותה מסגרת עליונה; ציבורי – כל המסגרות שניתנות לשיבוץ. גוררים שורה בידית{' '}
        <span className="hint-grip" aria-hidden="true">{GRIP}</span> כדי לקבוע את סדר השורות בגרף.
      </p>
      {error && <p className="error" role="alert">{error}</p>}
      <div className="table-wrap">
        <table ref={tableRef} className="spaces-table">
          <thead>
            <tr>
              <th className="ord-cell" aria-label="סדר" />
              <th>שם</th>
              <th>מסגרת אחראית</th>
              <th>סיווג</th>
              <th>מצב</th>
              <th>שיבוצים</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {spaces.map((space, index) => {
              const classification = classificationOf(space, units);
              const count = counts.get(space.id) ?? 0;
              const open = rowMessage?.id === space.id ? rowMessage.kind : null;
              const ids = spaces.map((one) => one.id);
              const rowClass = [
                space.active ? '' : 'inactive',
                dragged === space.id ? 'is-dragging' : '',
                dropAt?.id === space.id && dragged !== space.id ? (dropAt.after ? 'drop-after' : 'drop-before') : '',
                flashed === space.id ? 'is-flash' : '',
              ].filter(Boolean).join(' ');
              return [
                <tr
                  key={space.id}
                  className={rowClass || undefined}
                  draggable={grabbed === space.id}
                  onDragStart={(e) => {
                    if (grabbed !== space.id) return;
                    setDragged(space.id);
                    e.dataTransfer.effectAllowed = 'move';
                    e.dataTransfer.setData('text/plain', space.id);
                  }}
                  onDragOver={(e) => {
                    if (!dragged) return;
                    e.preventDefault();
                    const spot = dropSpot(e, space.id);
                    if (spot.id !== dropAt?.id || spot.after !== dropAt.after) setDropAt(spot);
                  }}
                  onDrop={(e) => {
                    if (!dragged) return;
                    e.preventDefault();
                    const spot = dropSpot(e, space.id);
                    const moving = dragged;
                    endDrag();
                    void saveOrder(movedIds(ids, moving, spot.id, spot.after), moving);
                  }}
                  onDragEnd={endDrag}
                >
                  <td className="ord-cell">
                    <button
                      type="button"
                      className="drag-handle"
                      data-handle={space.id}
                      title="גרירה לשינוי הסדר"
                      aria-label={`שינוי המקום של ${quotedSpace(space.name)} – גרירה, או חץ למעלה או למטה`}
                      aria-disabled={busy || undefined}
                      onMouseDown={() => !busy && setGrabbed(space.id)}
                      onKeyDown={(e) => {
                        const step = e.key === 'ArrowUp' ? -1 : e.key === 'ArrowDown' ? 1 : 0;
                        const target = ids[index + step];
                        if (!step) return;
                        e.preventDefault();
                        if (target && !busy) void saveOrder(movedIds(ids, space.id, target, step > 0), space.id, true);
                      }}
                    >
                      {GRIP}
                    </button>
                  </td>
                  <td>{space.name}</td>
                  <td>{unitName(unitsById, space.unitId)}</td>
                  <td><span className={chipClass(classification)}>{classification}</span></td>
                  <td>
                    <label className="switch">
                      <input
                        type="checkbox"
                        aria-label={`${space.name} פעיל`}
                        checked={space.active}
                        disabled={busy}
                        onChange={(e) => run(() => updateSpace(space.id, { active: e.target.checked }))}
                      />
                      <span className="knob" />
                      {space.active ? 'פעיל' : 'לא פעיל'}
                    </label>
                  </td>
                  <td className="num">{count}</td>
                  <td className="row-actions">
                    <button
                      type="button"
                      onClick={() => setDraft({ id: space.id, name: space.name, unitId: space.unitId, classification, active: space.active })}
                    >
                      עריכה
                    </button>{' '}
                    <button
                      type="button"
                      className={count ? 'btn-soft-disabled' : 'danger-outline'}
                      aria-disabled={count ? true : undefined}
                      title={count ? 'יש בו שיבוצים' : undefined}
                      disabled={busy}
                      onClick={() => setRowMessage(open ? null : { id: space.id, kind: count ? 'in-use' : 'confirm' })}
                    >
                      מחיקה
                    </button>
                  </td>
                </tr>,
                open && (
                  <tr key={`${space.id}-message`} className="row-msg">
                    <td colSpan={7}>
                      {open === 'in-use' ? (
                        <>
                          {spaceInUse(count)}{' '}
                          <button type="button" className="link" onClick={() => setRowMessage(null)}>סגירה</button>
                        </>
                      ) : (
                        <>
                          למחוק את המרחב {quotedSpace(space.name)}?{' '}
                          <button
                            type="button"
                            className="danger"
                            disabled={busy}
                            onClick={() => run(async () => {
                              await deleteSpace(space.id);
                              setRowMessage(null);
                            })}
                          >
                            כן, למחוק
                          </button>{' '}
                          <button type="button" onClick={() => setRowMessage(null)}>ביטול</button>
                        </>
                      )}
                    </td>
                  </tr>
                ),
              ];
            })}
          </tbody>
        </table>
      </div>
      {spaces.length === 0 && <p className="hint">אין עדיין מרחבים.</p>}

      {draft && (
        <SpaceDialog
          draft={draft}
          units={units}
          unitsById={unitsById}
          onClose={() => setDraft(null)}
          onDone={() => {
            setDraft(null);
            changed();
          }}
        />
      )}
    </div>
  );
}

/** "בעלי הטיוטות": the top מסגרות that own drafts B and C; a change asks first (the draft's stays pass with it). */
function DraftOwners({ units, settings, stays, onChanged }: { units: Unit[]; settings: SiteSettings; stays: Stay[]; onChanged: () => void }) {
  const tops = useMemo(() => unitTree(units).filter(({ depth }) => depth === 0).map(({ unit }) => unit), [units]);
  const owners = settings.draftOwners ?? {};
  // A draft whose owner is gone is shown with none (an administrator's draft only).
  const current = (plan: 'B' | 'C') => (tops.some((unit) => unit.id === owners[plan]) ? owners[plan]! : '');
  const [ask, setAsk] = useState<{ plan: 'B' | 'C'; to: string } | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  async function confirm() {
    if (!ask) return;
    setBusy(true);
    setError(null);
    try {
      await saveDraftOwners({ [ask.plan]: ask.to });
      setAsk(null);
      onChanged();
    } catch (err) {
      setError(message(err, 'השמירה נכשלה'));
    } finally {
      setBusy(false);
    }
  }

  const select = (plan: 'B' | 'C') => {
    const other = current(plan === 'B' ? 'C' : 'B');
    return (
      <label className="own-row">
        {planName(plan)} שייכת ל:
        <select
          value={ask?.plan === plan ? ask.to : current(plan)}
          disabled={busy}
          onChange={(e) => {
            setError(null);
            setAsk(e.target.value === current(plan) ? null : { plan, to: e.target.value });
          }}
        >
          <option value="">ללא (רק מנהל המערכת)</option>
          {tops.map((unit) => (
            <option key={unit.id} value={unit.id} disabled={unit.id === other}>
              {unit.name}
            </option>
          ))}
        </select>
      </label>
    );
  };

  return (
    <div className="own-box">
      {ask && (
        <div className="confirm-line amber own-ask" role="alert">
          <p>{ownerChangeText(ask.plan, stays.filter((stay) => stay.plan === ask.plan).length, ask.to ? (units.find((unit) => unit.id === ask.to)?.name ?? '') : '')}</p>
          <div>
            <button type="button" className="primary" disabled={busy} onClick={confirm}>אישור</button>
            <button type="button" disabled={busy} onClick={() => setAsk(null)}>ביטול</button>
          </div>
        </div>
      )}
      <b>בעלי הטיוטות</b>
      <span className="muted">טיוטה א' – של מנהל המערכת.</span>
      {select('B')}
      {select('C')}
      <span className="hint">העורכים של המסגרת הזו ושל המסגרות שמתחתיה עורכים את הטיוטה, כל אחד את המסגרות שמתחתיו.</span>
      {error && <p className="error own-ask" role="alert">{error}</p>}
    </div>
  );
}

function SpaceDialog({ draft, units, unitsById, onClose, onDone }: {
  draft: SpaceDraft;
  units: Unit[];
  unitsById: Map<string, Unit>;
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;
  const tree = useMemo(() => unitTree(units), [units]);
  // The מסגרת it has now, even if gone since.
  const current = form.unitId && !unitsById.has(form.unitId) ? form.unitId : '';
  const unitLabel = unitName(unitsById, form.unitId);
  const topLabel = topUnitOf(unitsById, form.unitId)?.name ?? unitLabel;
  // A top מסגרת has no "מקומי" (as in "מיקומים").
  const offered = classificationChoices(units, form.unitId);

  function chooseUnit(unitId: string) {
    const classification = !id ? newClassification(units, unitId) : classificationOf({ unitId, classification: form.classification }, units);
    setForm({ ...form, unitId, classification });
  }

  // Narrowed (another classification or responsible מסגרת): the stays from today on of מסגרות it
  // would no longer let in - a warning listing them; they stay as they are.
  const [narrowed, setNarrowed] = useState<Stay[]>([]);
  const changedAccess = !!id && (form.unitId !== draft.unitId || form.classification !== draft.classification);
  useEffect(() => {
    setNarrowed([]);
    if (!id || !changedAccess || !form.unitId) return;
    let live = true;
    const timer = window.setTimeout(() => {
      fetchSpaceNarrowing(id, { unitId: form.unitId, classification: form.classification })
        .then(({ stays }) => live && setNarrowed(stays), () => undefined);
    }, 200);
    return () => {
      live = false;
      window.clearTimeout(timer);
    };
  }, [id, changedAccess, form.unitId, form.classification]);
  const warning = narrowed.length ? spaceNarrowingWarning(form.classification, draft.name, narrowed.length, form.classification !== draft.classification) : null;

  return (
    <EditDialog
      title={id ? 'עריכת מרחב' : 'מרחב חדש'}
      saveLabel={warning ? 'שמירה בכל זאת' : undefined}
      onSave={() => {
        const input = { name: form.name, unitId: form.unitId, classification: form.classification, active: form.active };
        return id ? updateSpace(id, input) : createSpace(input);
      }}
      dirty={JSON.stringify(form) !== JSON.stringify(draft)}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם המרחב
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      <label>
        מסגרת אחראית
        <select value={form.unitId} onChange={(e) => chooseUnit(e.target.value)} required>
          {!form.unitId && <option value="" disabled>יש לבחור מסגרת</option>}
          {current && <option value={current} disabled>{unitName(unitsById, current)}</option>}
          {tree.map(({ unit, depth }) => (
            <option key={unit.id} value={unit.id}>
              {'   '.repeat(depth) + unit.name}
            </option>
          ))}
        </select>
      </label>
      {form.unitId && (
        <div className="start-as">
          <fieldset className="choices audience-choices">
            <legend>סיווג – מי אפשר לשבץ במרחב</legend>
            {offered.map((classification) => (
              <label key={classification} className="checkbox">
                <input
                  type="radio"
                  name="space-classification"
                  checked={form.classification === classification}
                  onChange={() => setForm({ ...form, classification })}
                />
                {classification} <span className="audience-of">({spaceClassHint(classification, unitLabel, topLabel)})</span>
              </label>
            ))}
          </fieldset>
        </div>
      )}
      <label className="checkbox">
        <input type="checkbox" checked={form.active} onChange={(e) => setForm({ ...form, active: e.target.checked })} />
        פעיל – אפשר לשבץ בו
      </label>
      {warning && (
        <div className="color-warning" role="alert">
          <p className="color-warning-title">{warning.title}</p>
          <p>{warning.text}</p>
          <ul>
            {narrowed.map((stay) => (
              <li key={stay.id}>{`${unitName(unitsById, stay.unitId)} · ${showDateRange(stay.start, stay.end)}${planSuffix(stay.plan)}`}</li>
            ))}
          </ul>
        </div>
      )}
    </EditDialog>
  );
}
