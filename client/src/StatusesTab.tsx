import { useState } from 'react';
import { createStatus, deleteStatus, updateStatus } from './api';
import { EditDialog } from './EditDialog';
import type { Status } from './types';

type StatusDraft = { id?: string; name: string; strike: boolean; order: string };

export function StatusesTab({ statuses, onChanged }: { statuses: Status[]; onChanged: () => void }) {
  const [draft, setDraft] = useState<StatusDraft | null>(null);

  return (
    <div className="panel">
      <header>
        <h2>סטטוסים</h2>
        <button type="button" className="primary" onClick={() => setDraft({ name: '', strike: false, order: '' })}>
          סטטוס חדש
        </button>
      </header>
      <p className="hint">הסטטוס הראשון ברשימה הוא זה שמופע חדש מקבל.</p>
      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              <th>שם</th>
              <th>סדר תצוגה</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {statuses.map((status, index) => (
              <tr key={status.id}>
                <td>
                  <span style={status.strike ? { textDecoration: 'line-through' } : undefined}>{status.name}</span>
                  {index === 0 && <small className="tag">ברירת מחדל</small>}
                  {status.strike && <small className="tag">מוצג עם קו חוצה</small>}
                </td>
                <td>{status.order ?? ''}</td>
                <td>
                  <button type="button" onClick={() => setDraft({ ...status, order: String(status.order ?? '') })}>
                    עריכה
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {draft && (
        <StatusDialog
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

function StatusDialog({ draft, onClose, onDone }: { draft: StatusDraft; onClose: () => void; onDone: () => void }) {
  const [form, setForm] = useState(draft);
  const id = draft.id;

  return (
    <EditDialog
      title={id ? `עריכת ${draft.name}` : 'סטטוס חדש'}
      onSave={() => (id ? updateStatus(id, form) : createStatus(form))}
      onDelete={id ? () => deleteStatus(id) : undefined}
      dirty={JSON.stringify(form) !== JSON.stringify(draft)}
      onClose={onClose}
      onDone={onDone}
    >
      <label>
        שם
        <input value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} required />
      </label>
      {id && draft.name !== form.name && (
        <p className="field-hint">שינוי השם יעדכן את כל המופעים שהסטטוס שלהם הוא "{draft.name}".</p>
      )}
      <label>
        סדר תצוגה
        <input
          type="number"
          value={form.order}
          placeholder="אחרון"
          onChange={(e) => setForm({ ...form, order: e.target.value })}
        />
      </label>
      <label className="checkbox">
        <input type="checkbox" checked={form.strike} onChange={(e) => setForm({ ...form, strike: e.target.checked })} />
        מופעים בסטטוס הזה מוצגים עם קו חוצה
      </label>
    </EditDialog>
  );
}
