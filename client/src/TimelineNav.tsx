// The navigation and the header shared by the views: the drawn arrow, the "previous / next / היום"
// buttons (the yearly graph, the occupancy graph, the list and the places board), and the header rows
// and lines of the two graphs (the yearly graph and the occupancy graph). Drawing only; the cells and
// their divisions are worked out in timelineRows.ts.
import { type HeadCell, weekLabel, type WeekCell } from './timelineRows';

// Drawn rather than typed: arrow characters get mirrored inside right-to-left text.
export function Chevron({ direction }: { direction: 'left' | 'right' }) {
  return (
    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="3" aria-hidden="true">
      <path d={direction === 'right' ? 'M9 5l7 7-7 7' : 'M15 5l-7 7 7 7'} strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

/** "הקודם", "הבא" and "היום", each view with its own names for the first two (read by screen readers). */
export function PeriodNav({ prevLabel, nextLabel, onPrev, onNext, onToday }: {
  prevLabel: string;
  nextLabel: string;
  onPrev: () => void;
  onNext: () => void;
  onToday: () => void;
}) {
  return (
    // Right-to-left: "previous" is on the right and points right.
    <div className="yt-nav">
      <button type="button" aria-label={prevLabel} onClick={onPrev}>
        <Chevron direction="right" />
      </button>
      <button type="button" aria-label={nextLabel} onClick={onNext}>
        <Chevron direction="left" />
      </button>
      <button type="button" onClick={onToday}>היום</button>
    </div>
  );
}

/**
 * The two header rows of a graph: the header cells (months, or days in the month view) under `label`,
 * and the week row. With `onWeekClick` (the yearly graph) a click marks a week down the whole graph
 * and a click on the marked week unmarks it; without it (the occupancy graph) the weeks are text only.
 */
export function GraphHead({ label, cells, weeks, zoom, percent, markedWeek = null, onWeekClick }: {
  label: string;
  cells: HeadCell[];
  weeks: WeekCell[];
  zoom: 'year' | 'quarter' | 'month';
  percent: (days: number) => string;
  markedWeek?: string | null;
  onWeekClick?: (sunday: string) => void;
}) {
  return (
    <>
      <div className="yt-row yt-head">
        <div className="yt-label">{label}</div>
        <div className="yt-track">
          {cells.map((cell, index) => (
            <div key={index} className="yt-cell" style={{ width: percent(cell.days) }}>
              {cell.label}
            </div>
          ))}
        </div>
      </div>
      <div className="yt-row yt-head yt-weeks">
        <div className="yt-label">שבוע</div>
        <div className="yt-track">
          {weeks.map((week) => {
            if (!onWeekClick) {
              return <div key={week.start} className="yt-cell yt-week" style={{ width: percent(week.days) }}>{weekLabel(week, zoom)}</div>;
            }
            const isMarked = week.sunday === markedWeek;
            const action = isMarked ? `ביטול סימון שבוע ${week.number}` : `סימון שבוע ${week.number}`;
            return (
              <button
                key={week.start}
                type="button"
                className={isMarked ? 'yt-cell yt-week is-marked' : 'yt-cell yt-week'}
                style={{ width: percent(week.days) }}
                aria-pressed={isMarked}
                aria-label={action}
                title={action}
                onClick={() => onWeekClick(week.sunday)}
              >
                {/* The marked week shows its number even where the year view skips it. */}
                {isMarked && week.days >= 3 ? week.number : weekLabel(week, zoom)}
              </button>
            );
          })}
        </div>
      </div>
    </>
  );
}

/**
 * The lines every graph draws over its tracks (inside `.yt-lines`, after its own shading): the
 * divisions between header cells, and today (when it is in the period on screen).
 */
export function GraphLines({ boundaries, todayOffset, totalDays, percent }: {
  boundaries: number[];
  todayOffset: number;
  totalDays: number;
  percent: (days: number) => string;
}) {
  return (
    <>
      {boundaries.map((offset) => (
        <span key={offset} className="yt-line" style={{ insetInlineStart: percent(offset) }} />
      ))}
      {todayOffset >= 0 && todayOffset < totalDays && (
        <span className="yt-today" style={{ insetInlineStart: percent(todayOffset + 0.5) }} />
      )}
    </>
  );
}
