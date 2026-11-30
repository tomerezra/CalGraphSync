import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { safeColor } from './colors';
import { type PickerCell, pickerCells, pickerStatus, sameAsAbove, tableEntry } from './palette';

// The colour picker of the SharePoint version (user, 18.11: "בחירת צבעים כמו באופיס"): a button with
// the colour chosen now, opening a small window with the colour table (see palette.ts). A taken
// colour is grey with a line and cannot be chosen; the colour of the unit above has a ring, and
// "כמו המסגרת שמעל" (when there is a unit above) takes away the colour of one's own.

const WIDTH = 286;
const GAP = 4;
const MARGIN = 8;

export function ColorPicker({ label = 'צבע', name, value, onPick, taken = new Map(), parent, disabled = false, swatch }: {
  /** The field's label. */
  label?: string;
  /** What is being coloured, for the window's title ("צבע של <name>"). */
  name: string;
  /** The colour chosen now; null for none of its own (the colour of the unit above). */
  value: string | null;
  /** A colour of the table, or null for "כמו המסגרת שמעל". */
  onPick: (color: string | null) => void;
  /** The colours that cannot be chosen, with who holds each. */
  taken?: Map<string, string>;
  /** The unit above: its name and colour as seen (offers "כמו המסגרת שמעל"). */
  parent?: { name: string; color: string };
  disabled?: boolean;
  /**
   * Drawn as a colour square with a caption beside it (the "צבע" column of the units' tab, see
   * UnitsTab) instead of a labelled field: the colour shown and the caption.
   */
  swatch?: { color: string; caption: string };
}) {
  const [open, setOpen] = useState(false);
  const trigger = useRef<HTMLButtonElement>(null);
  const current = value ? tableEntry(value) : undefined;
  const shown = value ?? parent?.color ?? '';

  return (
    <div className={swatch ? 'unit-color' : 'color-picker-field'}>
      {!swatch && <span className="color-picker-label">{label}</span>}
      {swatch ? (
        <button
          ref={trigger}
          type="button"
          className="unit-color-swatch"
          aria-label={`${label} של ${name}${swatch.caption ? `: ${swatch.caption}` : ''}`}
          aria-haspopup="dialog"
          aria-expanded={open}
          disabled={disabled}
          onClick={() => setOpen(!open)}
        >
          <span style={{ background: safeColor(swatch.color) }} />
        </button>
      ) : (
        <button
          ref={trigger}
          type="button"
          className="color-picker-trigger"
          aria-haspopup="dialog"
          aria-expanded={open}
          disabled={disabled}
          onClick={() => setOpen(!open)}
        >
          <span className="swatch" style={{ background: safeColor(shown) }} />
          {value ? (current?.name ?? value) : parent ? sameAsAbove(parent.name) : 'ללא'}
        </button>
      )}
      {swatch?.caption && <span className="unit-color-caption">{swatch.caption}</span>}
      {open && (
        <ColorPopover
          anchor={trigger.current}
          name={name}
          value={value}
          taken={taken}
          parent={parent}
          onPick={(color) => {
            setOpen(false);
            onPick(color);
            trigger.current?.focus();
          }}
          onClose={() => {
            setOpen(false);
            trigger.current?.focus();
          }}
        />
      )}
    </div>
  );
}

function ColorPopover({ anchor, name, value, taken, parent, onPick, onClose }: {
  anchor: HTMLElement | null;
  name: string;
  value: string | null;
  taken: Map<string, string>;
  parent?: { name: string; color: string };
  onPick: (color: string | null) => void;
  onClose: () => void;
}) {
  const box = useRef<HTMLDivElement>(null);
  const [place, setPlace] = useState<{ top: number; left: number } | null>(null);
  const [hovered, setHovered] = useState<PickerCell | null>(null);
  const rows = useMemo(() => pickerCells(value, taken, parent), [value, taken, parent]);

  // Under the button, at its (right) edge - or above it when there is no room below.
  useLayoutEffect(() => {
    if (!anchor || !box.current) return;
    const rect = anchor.getBoundingClientRect();
    const height = box.current.offsetHeight;
    const below = rect.bottom + GAP;
    const top = below + height > window.innerHeight - MARGIN && rect.top - GAP - height >= MARGIN ? rect.top - GAP - height : below;
    const left = Math.min(Math.max(MARGIN, rect.right - WIDTH), window.innerWidth - WIDTH - MARGIN);
    setPlace({ top, left });
  }, [anchor]);

  // Closed by a click outside it, Escape, or scrolling.
  useEffect(() => {
    const outside = (event: MouseEvent) => {
      const target = event.target as Node;
      if (box.current?.contains(target) || anchor?.contains(target)) return;
      onClose();
    };
    const key = (event: KeyboardEvent) => {
      if (event.key !== 'Escape') return;
      event.preventDefault();
      event.stopPropagation();
      onClose();
    };
    const scroll = (event: Event) => {
      if (box.current?.contains(event.target as Node)) return;
      onClose();
    };
    document.addEventListener('mousedown', outside, true);
    document.addEventListener('keydown', key, true);
    window.addEventListener('scroll', scroll, true);
    return () => {
      document.removeEventListener('mousedown', outside, true);
      document.removeEventListener('keydown', key, true);
      window.removeEventListener('scroll', scroll, true);
    };
  }, [anchor, onClose]);

  // The first chosen (or free) colour has the keyboard.
  useEffect(() => {
    box.current?.querySelector<HTMLElement>('[aria-pressed="true"], .color-cell:not([aria-disabled="true"])')?.focus();
  }, []);

  const status = pickerStatus(hovered, value, parent);
  // The sample beside the status line: grey for a taken colour, else the colour it speaks of.
  const statusColor = hovered ? (hovered.holder ? '#e4e7eb' : hovered.color) : safeColor(value ?? parent?.color ?? '');
  const cellButton = (cell: PickerCell) => (
    <button
      key={cell.color}
      type="button"
      className={`color-cell${cell.holder ? ' taken' : ''}${cell.selected ? ' selected' : ''}${cell.parentColor ? ' parent-color' : ''}`}
      style={cell.holder ? undefined : { background: cell.color, color: cell.text }}
      title={cell.holder ? `${cell.name} – תפוס: ${cell.holder}` : cell.name}
      aria-label={cell.name}
      aria-pressed={cell.selected}
      aria-disabled={cell.holder ? true : undefined}
      onMouseEnter={() => setHovered(cell)}
      onMouseLeave={() => setHovered(null)}
      onFocus={() => setHovered(cell)}
      onBlur={() => setHovered(null)}
      onClick={() => !cell.holder && onPick(cell.color)}
    />
  );

  return (
    <div
      ref={box}
      className="color-popover"
      role="dialog"
      aria-label={`צבע של ${name}`}
      style={place ? { top: place.top, left: place.left } : { visibility: 'hidden', top: 0, left: 0 }}
    >
      <div className="color-popover-title">
        <span>צבע של {name}</span>
        <button type="button" className="close" aria-label="סגירה" onClick={onClose}>×</button>
      </div>
      {parent && (
        <button
          type="button"
          className={value ? 'color-same-as-above' : 'color-same-as-above selected'}
          aria-pressed={!value}
          onClick={() => onPick(null)}
        >
          <span className="swatch" style={{ background: safeColor(parent.color) }} />
          {sameAsAbove(parent.name)}
        </button>
      )}
      {rows.map((row, index) => (
        <div key={index}>
          {row.label && <div className="color-row-label">{row.label}</div>}
          <div className="color-grid" style={{ gridTemplateColumns: `repeat(${row.cells.length}, 18px)` }}>{row.cells.map(cellButton)}</div>
        </div>
      ))}
      <div className="color-status" aria-live="polite">
        {status.length > 0 && <span className="swatch" style={{ background: statusColor }} />}
        <div>
          {status.map((line, index) => <div key={line}>{index === 0 ? <StatusName line={line} /> : line}</div>)}
        </div>
      </div>
    </div>
  );
}

/** The status line's first line: the colour's name in bold, then what it is ("– פנוי"...). */
function StatusName({ line }: { line: string }) {
  const at = line.lastIndexOf(' – ');
  if (at < 0) return <>{line}</>;
  return (
    <>
      <b>{line.slice(0, at)}</b>
      {line.slice(at)}
    </>
  );
}
