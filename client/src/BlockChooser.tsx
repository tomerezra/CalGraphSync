// The event form's "חסימת התאריכים להוספת מופעים": choosing which units cannot add events while the event lasts.
import { useState } from 'react';
import { unitName } from './orphans';
import type { Unit } from './types';

interface BlockChooserProps {
  tree: { unit: Unit; depth: number }[];
  chosen: string[];
  fixed: string[];
  unitsById: Map<string, Unit>;
  /** The top units, when the user may block the whole organisation; null otherwise. */
  everyone: string[] | null;
  /** The units directly beneath the event's unit that the user may block. */
  below: string[];
  onChange: (ids: string[]) => void;
}

/** Choosing which units cannot add events while this one lasts. */
export function BlockChooser({ tree, chosen, fixed, unitsById, everyone, below, onChange }: BlockChooserProps) {
  const [open, setOpen] = useState(chosen.length > 0);
  // Units covered because a unit above them is chosen.
  const implied = new Set<string>();
  for (const { unit } of tree) if (chosen.includes(unit.parentId) || implied.has(unit.parentId)) implied.add(unit.id);

  const toggle = (id: string) => onChange(chosen.includes(id) ? chosen.filter((other) => other !== id) : [...chosen, id]);
  // Replaces the user's own choices, keeping what was set from above.
  const choose = (ids: string[]) => onChange([...fixed, ...ids.filter((id) => !fixed.includes(id))]);
  const same = (ids: string[]) => ids.length > 0 && ids.length === chosen.length && ids.every((id) => chosen.includes(id));

  return (
    <div className="block-chooser">
      <label className="checkbox">
        <input
          type="checkbox"
          checked={open}
          onChange={(e) => {
            setOpen(e.target.checked);
            // Switching on starts from the usual choice: everything beneath the event's unit.
            choose(e.target.checked ? below : []);
          }}
        />
        חסימת התאריכים להוספת מופעים
      </label>
      {open && (
        <div className="block-panel">
          <p className="field-hint">
            בתאריכים של המופע, עורכים של המסגרות המסומנות (ושל המסגרות שמתחתיהן) לא יוכלו להוסיף מופעים.
            מנהל מערכת אינו נחסם.
          </p>
          <div className="block-shortcuts">
            {below.length > 0 && (
              <button type="button" aria-pressed={same(below)} onClick={() => choose(below)}>
                המסגרות שמתחת למסגרת המופע
              </button>
            )}
            {everyone && (
              <button type="button" aria-pressed={same(everyone)} onClick={() => choose(everyone)}>
                כל הארגון
              </button>
            )}
            <button type="button" onClick={() => choose([])}>ניקוי</button>
          </div>
          <div className="block-tree">
            {tree.map(({ unit, depth }) => (
              <label key={unit.id} style={{ paddingInlineStart: 4 + depth * 18 }}>
                <input
                  type="checkbox"
                  checked={chosen.includes(unit.id) || implied.has(unit.id)}
                  disabled={implied.has(unit.id)}
                  onChange={() => toggle(unit.id)}
                />
                {unit.name}
              </label>
            ))}
          </div>
          {fixed.length > 0 && (
            <p className="field-hint">
              נקבע על ידי דרג גבוה יותר ואינו ניתן לשינוי כאן: {fixed.map((id) => unitName(unitsById, id)).join(', ')}
            </p>
          )}
          {chosen.length === 0 && <p className="field-hint">לא נבחרו מסגרות, ולכן אין חסימה.</p>}
        </div>
      )}
    </div>
  );
}
