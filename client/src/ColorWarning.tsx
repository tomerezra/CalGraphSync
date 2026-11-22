import { safeColor } from './colors';
import { tableEntry } from './palette';
import { clearWarningLine, clearWarningTitle } from './unitColors';

/**
 * The warning before a system administrator's colour that clears editors' choices (SharePoint
 * version, user, 22.11): in the page, not a browser dialog - how many units and which go back to
 * the colour of the unit above, the colour before and after, and "המשך" / "ביטול".
 */
export function ColorWarning({ count, topName, from, to, names, onContinue, onCancel }: {
  count: number;
  /** The top unit whose colour changes, when every unit cleared is beneath it. */
  topName?: string;
  from: string;
  to: string;
  names: string[];
  onContinue: () => void;
  onCancel: () => void;
}) {
  const sample = (color: string) => (
    <span className="color-warning-sample">
      <span className="swatch" style={{ background: safeColor(color) }} />
      {tableEntry(color)?.name ?? (color || 'ללא')}
    </span>
  );
  return (
    <div className="color-warning" role="alert">
      <p className="color-warning-title">{clearWarningTitle(count, topName)}</p>
      <p className="color-warning-change">
        {sample(from)} ← {sample(to)}
      </p>
      <ul>
        {names.map((name, index) => <li key={index}>{clearWarningLine(name)}</li>)}
      </ul>
      <div className="color-warning-actions">
        <button type="button" className="primary" onClick={onContinue}>המשך</button>
        <button type="button" onClick={onCancel}>ביטול</button>
      </div>
    </div>
  );
}
