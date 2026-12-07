// The filter panel (SharePoint version): a button in the filter bar ("מסגרת 30/38 ▾") that opens a
// wide panel under it, a column per group, while the rest of the page is dimmed and locked. The
// ticks change a draft only: "אישור" (or Enter) applies it, "ביטול" (or Esc) leaves the filter as it
// was, and a click outside the panel does nothing. Esc and Enter are a deliberate exception to the
// site's rule that windows do not close on Esc (the user's 19.11 decision). General: what it shows
// comes from `columns` (see filterPanelModel.ts), so any list can use it.
import { Fragment, useEffect, useLayoutEffect, useRef, useState } from 'react';
import {
  type Anchor,
  GROUP_COLUMN_WIDTH,
  NOTHING_TO_LIST,
  type PanelColumn,
  type PanelRow,
  panelLayout,
  panelPosition,
  rowTitle,
  summaryLine,
  topButtons,
  type TriState,
} from './filterPanelModel';

interface Props<T> {
  /** The button's word, e.g. "מסגרת". */
  label: string;
  /** The panel's title, e.g. "סינון לפי מסגרת". */
  title: string;
  /** The filter as it is applied now; the panel starts from it each time it opens. */
  value: T;
  /** How many are shown out of how many, for the button and the summary. */
  counts: (value: T) => { shown: number; total: number };
  /** The summary line, e.g. "מוצגות 30 מתוך 38 מסגרות". */
  summary: (shown: number, total: number) => string;
  /** "סמן הכל" (true) or "נקה הכל" (false) applied to the draft. */
  setAll: (show: boolean, draft: T) => T;
  /** The columns for the draft; a click hands its new draft to `change`. */
  columns: (draft: T, change: (next: T) => void) => PanelColumn[];
  /** "אישור": called only when the draft differs from `value`. */
  onConfirm: (value: T) => void;
  /** A column's width when there is room (see panelLayout). */
  columnWidth?: number;
  /** Added to the amber summary when nothing is shown (see summaryLine). */
  nothingNote?: string;
  /** An extra class on the button's wrapper (where it sits). */
  className?: string;
  /**
   * Whether the button looks "active" (the filter differs from its start); without it, whenever
   * something is hidden. "סיווג" starts with two of its four ticks clear, and is not active then.
   */
  active?: (value: T) => boolean;
}

/** A box that is ticked, clear, or a dash when only some of what it stands for is shown. */
function TriBox({ state, onChange }: { state: TriState; onChange: () => void }) {
  return (
    <input
      type="checkbox"
      checked={state === 'on'}
      ref={(box) => {
        if (box) box.indeterminate = state === 'mixed';
      }}
      onChange={onChange}
    />
  );
}

function Rows({ rows }: { rows: PanelRow[] }) {
  return rows.map((row) => (
    <Fragment key={row.key}>
      <label className={row.bold ? 'filter-panel-row bold' : 'filter-panel-row'} title={rowTitle(row)}>
        <TriBox state={row.state} onChange={row.onToggle} />
        {row.swatch && <span className="filter-panel-swatch" style={{ background: row.swatch }} />}
        <span className="filter-panel-name">{row.label}</span>
        {row.suffix && <span className="filter-panel-own">{row.suffix}</span>}
      </label>
      {row.children && (
        <div className="filter-panel-sub">
          <Rows rows={row.children} />
        </div>
      )}
    </Fragment>
  ));
}

export function FilterPanel<T>({
  label, title, value, counts, summary, setAll, columns, onConfirm, columnWidth = GROUP_COLUMN_WIDTH, nothingNote, className, active,
}: Props<T>) {
  // The draft while the panel is open; null while it is closed.
  const [draft, setDraft] = useState<T | null>(null);
  const open = draft !== null;
  const button = useRef<HTMLButtonElement>(null);
  const ok = useRef<HTMLButtonElement>(null);
  const box = useRef<HTMLDivElement>(null);
  const [place, setPlace] = useState<{ anchor: Anchor; width: number; height: number; rtl: boolean } | null>(null);

  // Where the button is, and the window's size: on opening, and again whenever the window changes.
  function measure() {
    const box = button.current;
    if (!box) return;
    const { left, right, bottom } = box.getBoundingClientRect();
    setPlace({ anchor: { left, right, bottom }, width: window.innerWidth, height: window.innerHeight, rtl: getComputedStyle(box).direction === 'rtl' });
  }

  function close() {
    setDraft(null);
    button.current?.focus();
  }

  function confirm() {
    if (draft !== null && JSON.stringify(draft) !== JSON.stringify(value)) onConfirm(draft);
    close();
  }

  // While open: the page behind does not scroll, "אישור" has the focus, and Enter / Esc are ours.
  // The button is measured again once the page is locked (its scroll bar gone, the page may shift),
  // before the panel is first painted.
  useLayoutEffect(() => {
    if (!open) return;
    const root = document.documentElement;
    const before = [root.style.overflow, document.body.style.overflow];
    root.style.overflow = 'hidden';
    document.body.style.overflow = 'hidden';
    measure();
    ok.current?.focus();
    window.addEventListener('resize', measure);
    return () => {
      [root.style.overflow, document.body.style.overflow] = before;
      window.removeEventListener('resize', measure);
    };
  }, [open]);

  useEffect(() => {
    if (!open) return;
    const keys = (e: KeyboardEvent) => {
      if (e.key === 'Tab') {
        // The page behind is locked, so Tab goes round the panel's own boxes and buttons only.
        const stops = [...(box.current?.querySelectorAll<HTMLElement>('input:not(:disabled), button:not(:disabled)') ?? [])];
        if (!stops.length) return;
        const at = stops.indexOf(document.activeElement as HTMLElement);
        const next = at < 0 ? (e.shiftKey ? stops.length - 1 : 0) : (at + (e.shiftKey ? -1 : 1) + stops.length) % stops.length;
        e.preventDefault();
        stops[next].focus();
      } else if (e.key === 'Escape') {
        e.preventDefault();
        e.stopPropagation();
        close();
      } else if (e.key === 'Enter' && !(e.target instanceof HTMLButtonElement)) {
        // On a focused button Enter presses that button (on "אישור" that is the same thing).
        e.preventDefault();
        e.stopPropagation();
        confirm();
      }
    };
    window.addEventListener('keydown', keys, true);
    return () => window.removeEventListener('keydown', keys, true);
  });

  const { shown, total } = counts(value);
  const hidden = active ? active(value) : shown < total;

  let panel = null;
  if (draft !== null && place) {
    const cols = columns(draft, setDraft);
    const { width, narrow } = panelLayout(cols.length, columnWidth, place.width);
    const { left, top, maxHeight } = panelPosition(place.anchor, width, place, place.rtl);
    const now = counts(draft);
    const line = summaryLine(summary(now.shown, now.total), now.shown, now.total, nothingNote);
    const can = topButtons(now.shown, now.total);
    // Nothing to list: no columns, or only plain lists without items.
    const nothing = cols.every((col) => !col.head && col.rows.length === 0);
    panel = (
      <>
        <div className="filter-dim" aria-hidden="true" />
        <div
          ref={box}
          className={narrow ? 'filter-panel narrow' : 'filter-panel'}
          role="dialog"
          aria-modal="true"
          aria-label={title}
          style={{ left, top, width, maxHeight }}
        >
          <div className="filter-panel-head">
            <h3>{title}</h3>
            <span className={line.warn ? 'filter-panel-summary warn' : 'filter-panel-summary'}>{line.text}</span>
            <div className="filter-panel-all">
              <button type="button" disabled={!can.selectAll} onClick={() => setDraft(setAll(true, draft))}>
                סמן הכל
              </button>
              <button type="button" disabled={!can.clearAll} onClick={() => setDraft(setAll(false, draft))}>
                נקה הכל
              </button>
            </div>
          </div>
          <div className="filter-panel-body">
            {nothing ? (
              <p className="filter-panel-empty">{NOTHING_TO_LIST}</p>
            ) : (
              <div className="filter-panel-columns" style={{ gridTemplateColumns: `repeat(${Math.max(1, cols.length)}, minmax(0, 1fr))` }}>
                {cols.map((col) => (
                  <div key={col.key} className={col.head ? 'filter-panel-column' : 'filter-panel-column bare'}>
                    {col.head && (
                      <label
                        className="filter-panel-col-head"
                        title={col.head.name}
                        style={col.head.color ? { boxShadow: `inset 0 3px 0 ${col.head.color}` } : undefined}
                      >
                        <TriBox state={col.head.state} onChange={col.head.onToggle} />
                        {col.head.color && <span className="filter-panel-swatch" style={{ background: col.head.color }} />}
                        <span className="filter-panel-name">{col.head.name}</span>
                        <span className="filter-panel-count">
                          <bdi dir="ltr">
                            {col.head.shown}/{col.head.total}
                          </bdi>
                        </span>
                      </label>
                    )}
                    <div className="filter-panel-rows">
                      {col.rows.length > 0 ? <Rows rows={col.rows} /> : col.head && <p className="filter-panel-empty">{col.empty ?? NOTHING_TO_LIST}</p>}
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>
          <div className="filter-panel-foot">
            <button ref={ok} type="button" className="primary" onClick={confirm}>
              אישור
            </button>
            <button type="button" onClick={close}>
              ביטול
            </button>
            <span className="filter-panel-hint">
              <kbd>Enter</kbd> אישור · <kbd>Esc</kbd> ביטול · לחיצה מחוץ לחלון לא סוגרת אותו
            </span>
          </div>
        </div>
      </>
    );
  }

  return (
    <div className={['filter-panel-wrap', open && 'open', className].filter(Boolean).join(' ')}>
      <button
        ref={button}
        type="button"
        className={hidden ? 'filter-panel-button active' : 'filter-panel-button'}
        aria-haspopup="dialog"
        aria-expanded={open}
        onClick={() => {
          // While open, the button is outside the panel: a click on it does nothing.
          if (open) return;
          measure();
          setDraft(value);
        }}
      >
        {label}
        <span className={hidden ? 'filter-panel-ratio pill' : 'filter-panel-ratio'} dir="ltr">
          {shown}/{total}
        </span>
      </button>
      {panel}
    </div>
  );
}
