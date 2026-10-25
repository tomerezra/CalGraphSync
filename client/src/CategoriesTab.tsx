import { useState } from 'react';
import { createCategory, deleteCategory, updateCategory } from './api';
import { safeColor } from './colors';
import { ColorField, DEFAULT_COLOR, EditDialog } from './EditDialog';
import type { Category } from './types';

type CategoryDraft = Omit<Category, 'id'> & { id?: string };


export function CategoriesTab({ categories, onChanged }: { categories: Category[]; onChanged: () => void }) {
  const [draft, setDraft] = useState<CategoryDraft | null>(null);

  return (
    <div className="panel">
      <header>
        <h2>קטגוריות</h2>
        <button type="button" className="primary" onClick={() => setDraft({ name: '', color: DEFAULT_COLOR, edgesOnly: false, colorsDay: false })}>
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
                </td>
                <td>
                  <button type="button" onClick={() => setDraft(category)}>עריכה</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {draft && (
        <CategoryDialog
          draft={draft}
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

function CategoryDialog({ draft, onClose, onDone }: {
  draft: CategoryDraft;
  onClose: () => void;
  onDone: () => void;
}) {
  const [form, setForm] = useState(draft);
  const id = draft.id;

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
      <ColorField value={form.color} onChange={(color) => setForm({ ...form, color })} />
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
    </EditDialog>
  );
}
