import { type ColorOwner, freeColors, NO_FREE_COLOR } from './palette';
import type { Layer, Unit } from './types';

// The colour of a layer or a top unit (SharePoint version): one of the colour table that nobody
// else has (see palette.ts). Units further down show their top unit's (AutoColorField). To be
// replaced by the table-shaped colour picker.

export function PaletteField({ value, onChange, units, layers, owner, id }: {
  value: string;
  onChange: (color: string) => void;
  units: Unit[];
  layers: Layer[];
  owner: ColorOwner;
  /** The layer or unit being edited (absent for a new one): its own colour is free to it. */
  id?: string;
}) {
  const free = freeColors(units, layers, owner, id);
  return (
    <fieldset className="choices palette-field">
      <legend>צבע</legend>
      {free.length === 0 ? (
        <p className="error" role="alert">{NO_FREE_COLOR}</p>
      ) : (
        <div className="palette-choices">
          {free.map((entry) => {
            const chosen = entry.color === value.toLowerCase();
            return (
              <button
                key={entry.color}
                type="button"
                className={chosen ? 'palette-choice chosen' : 'palette-choice'}
                aria-pressed={chosen}
                onClick={() => onChange(entry.color)}
              >
                <span className="swatch" style={{ background: entry.color }} />
                {entry.name}
              </button>
            );
          })}
        </div>
      )}
      {free.length > 0 && (
      <p className="field-hint">מוצגים רק צבעים פנויים (שאינם של מסגרת עליונה או של שכבה אחרת).</p>
      )}
    </fieldset>
  );
}

/** A unit beneath the top level: its colour is given, not chosen. */
export function AutoColorField({ color }: { color: string }) {
  return (
    <div className="auto-color">
      <span>צבע</span>
      <span className="field-hint">
        <span className="swatch" style={{ background: color }} />
        נקבע אוטומטית לפי המסגרת העליונה
      </span>
    </div>
  );
}
