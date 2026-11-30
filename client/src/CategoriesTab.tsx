import { useMemo, useState } from 'react';
import { createCategory, deleteCategory, FILE_ONLY, updateCategory, updateSettings } from './api';
import { safeColor } from './colors';
import { ColorField, DEFAULT_COLOR, EditDialog } from './EditDialog';
import { ColorPicker } from './ColorPicker';
import { nearestTableColor } from './palette';
import type { Category, Unit } from './types';
import { unitTree } from './units';
import { occupancyCategory } from './stayEvents';

type CategoryDraft = Omit<Category, 'id'> & { id?: string };

/** A new category's colour: in the SharePoint version, the colour of the table nearest the usual one. */
const NEW_CATEGORY_COLOR = FILE_ONLY ? nearestTableColor(DEFAULT_COLOR)!.color : DEFAULT_COLOR;


/**
 * SharePoint version: whose events may use the category, as a tag in the list - nothing for a
 * category of every מסגרת (or one whose מסגרת is gone, which counts as every מסגרת).
 */
function ownerTag(category: Category, units: Unit[]) {
  const owner = units.find((unit) => unit.id === category.ownerUnit);
  if (!owner) return null;
  return category.ownerScope === 'tree' ? `${owner.name} והמסגרות שמתחתיה` : `רק ${owner.name}`;
}

export function CategoriesTab({ categories, units, occupancyColor, onChanged }: {
  categories: Category[];
  units: Unit[];
  /** SharePoint version: the chosen colour of "תעסוקה" (settings.occupancyColor); absent - the default. */
  occupancyColor?: string;
  onChanged: () => void;
}) {
  const [draft, setDraft] = useState<CategoryDraft | null>(null);
  // SharePoint version: the fixed category "תעסוקה" (the stays in the calendar) - its colour only.
  const occupancy = occupancyCategory(occupancyColor);
  const [editOccupancy, setEditOccupancy] = useState(false);

  return (
    <div className="panel">
      <header>
        <h2>קטגוריות</h2>
        <button type="button" className="primary" onClick={() => setDraft({ name: '', color: NEW_CATEGORY_COLOR, edgesOnly: false, colorsDay: false })}>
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
                  {FILE_ONLY && ownerTag(category, units) && <small className="tag">{ownerTag(category, units)}</small>}
                  {FILE_ONLY && category.needsLocation && <small className="tag">מחייבת מיקום</small>}
                </td>
                <td>
                  <button type="button" onClick={() => setDraft(category)}>עריכה</button>
                </td>
              </tr>
            ))}
            {/* The fixed "תעסוקה" last: always "רק תחילה וסיום", never renamed nor deleted. */}
            {FILE_ONLY && (
              <tr className="fixed-category">
                <td>
                  <span className="swatch" style={{ background: safeColor(occupancy.color) }} />
                  {occupancy.name}
                  <small className="tag">רק תחילה וסיום</small>
                  <small className="tag">קבועה</small>
                </td>
                <td>
                  <button type="button" onClick={() => setEditOccupancy(true)}>עריכה</button>
                </td>
              </tr>
            )}
          </tbody>
        </table>
      </div>

      {editOccupancy && (
        <OccupancyColorDialog
          color={occupancy.color}
          onClose={() => setEditOccupancy(false)}
          onDone={() => {
            setEditOccupancy(false);
            onChanged();
          }}
        />
      )}
      {draft && (
        <CategoryDialog
          draft={draft}
          units={units}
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

/**
 * SharePoint version: "תעסוקה" - only its colour is chosen here (saved in the settings); its name
 * is fixed, it is always "רק תחילה וסיום", and it cannot be deleted.
 */
function OccupancyColorDialog({ color, onClose, onDone }: { color: string; onClose: () => void; onDone: () => void }) {
  const [picked, setPicked] = useState(color);
  return (
    <EditDialog
      title="עריכת תעסוקה"
      onSave={() => updateSettings({ occupancyColor: picked })}
      dirty={picked !== color}
      onClose={onClose}
      onDone={onDone}
    >
      <ColorPicker name="תעסוקה" value={picked} onPick={(next) => next && setPicked(next)} />
      <p className="field-hint">
        בקטגוריה הזו מוצגים השיבוצים של התוכנית המאושרת, בלוח החודשי ובלוח השבועי. בלוח החודשי, שיבוץ של 4 ימים
        או יותר מוצג רק ביום הראשון וביום האחרון. השם קבוע ואי אפשר למחוק את הקטגוריה; אפשר רק לבחור לה צבע.
      </p>
    </EditDialog>
  );
}

function CategoryDialog({ draft, units, onClose, onDone }: {
  draft: CategoryDraft;
  units: Unit[];
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;
  const tree = useMemo(() => unitTree(units), [units]);
  // A מסגרת that no longer exists counts as none: every מסגרת may use the category.
  const ownerUnit = units.some((unit) => unit.id === form.ownerUnit) ? form.ownerUnit! : '';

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
      {/* SharePoint version: any colour of the table - categories may share one. */}
      {FILE_ONLY ? (
        <ColorPicker name={form.name || 'הקטגוריה'} value={form.color || null} onPick={(color) => color && setForm({ ...form, color })} />
      ) : (
        <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />
      )}
      <label className="checkbox">
        <input
          type="checkbox"
          checked={form.edgesOnly}
          onChange={(e) => setForm({ ...form, edgesOnly: e.target.checked })}
        />
        בלוח החודשי להציג רק תחילה וסיום
      </label>
      <p className="field-hint">
        מופע של 4 ימים או יותר בקטגוריה הזו יופיע בלוח החודשי רק ביום הראשון ("תחילת …") וביום האחרון
        ("סיום …"); מופע קצר יותר מוצג כרגיל. בגרף השנתי הוא מוצג לכל אורכו.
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
      {FILE_ONLY && (
        <>
          <label className="checkbox">
            <input
              type="checkbox"
              checked={form.needsLocation === true}
              onChange={(e) => setForm({ ...form, needsLocation: e.target.checked })}
            />
            מחייבת מיקום
          </label>
          <p className="field-hint">
            מופע בקטגוריה הזו חייב מיקום: מהרשימה (עם שעות, באישור המסגרת האחראית עליו) או מיקום אחר. מופעים קיימים
            בלי מיקום נשארים כמו שהם.
          </p>
          <label>
            זמינה למסגרת
            <select
              value={ownerUnit}
              onChange={(e) => setForm({ ...form, ownerUnit: e.target.value, ownerScope: form.ownerScope ?? 'self' })}
            >
              <option value="">כל המסגרות</option>
              {tree.map(({ unit, depth }) => (
                <option key={unit.id} value={unit.id}>
                  {'   '.repeat(depth) + unit.name}
                </option>
              ))}
            </select>
          </label>
          {ownerUnit && (
            <fieldset className="choices">
              <legend>באילו מסגרות</legend>
              <label className="checkbox">
                <input type="radio" checked={form.ownerScope !== 'tree'} onChange={() => setForm({ ...form, ownerScope: 'self' })} />
                רק המסגרת
              </label>
              <label className="checkbox">
                <input type="radio" checked={form.ownerScope === 'tree'} onChange={() => setForm({ ...form, ownerScope: 'tree' })} />
                המסגרת והמסגרות שמתחתיה
              </label>
            </fieldset>
          )}
          <p className="field-hint">
            {!ownerUnit
              ? 'כל השכבות והמסגרות יכולות להשתמש בקטגוריה הזו.'
              : `רק מופעים של המסגרת הזו${form.ownerScope === 'tree' ? ' ושל המסגרות שמתחתיה' : ''} יוכלו לקבל את הקטגוריה. מופעים שכבר יש להם אותה נשארים איתה. בשכבות היא לא תופיע.`}
          </p>
        </>
      )}
    </EditDialog>
  );
}
