import type React from 'react';
import { useEffect, useMemo, useState } from 'react';
import { fetchEvents } from './api';
import { safeColor, textColorOn } from './colors';
import { addDays, formatDate, shiftMonth, toIsoDate, weekNumberOfRow } from './dates';
import { currentMonth, type Filters, type Zoom } from './filters';
import { useHoverCard } from './HoverCard';
import { cardContent, type OnScreen, onScreen } from './legend';
import { isRecent, RECENT_DAYS } from './RecentChanges';
import { type CalendarEvent, type Category, type ColorBy, HOLIDAYS, type Layer, type Status, type Unit } from './types';
import { chartUnits, labelColumnWidth } from './timelineLabels';
import { unitPath } from './units';

let canvas: CanvasRenderingContext2D | null | undefined;

/** The width (px) of a label's name as the page draws it (the page's font; bold for a holidays layer). */
function measureText(text: string, bold: boolean) {
  if (canvas === undefined) canvas = document.createElement('canvas').getContext('2d');
  if (!canvas) return text.length * 8;
  const style = getComputedStyle(document.body);
  canvas.font = `${bold ? 600 : 400} ${style.fontSize} ${style.fontFamily}`;
  return canvas.measureText(text).width;
}

interface Props {
  units: Unit[];
  unitsById: Map<string, Unit>;
  categories: Map<string, Category>;
  layers: Layer[];
  statuses: Status[];
  colorBy: ColorBy;
  filters: Filters;
  /** The month the view is anchored on (YYYY-MM): its year, its quarter, or the month itself. */
  month: string;
  zoom: Zoom;
  onMonthChange: (month: string) => void;
  onZoomChange: (zoom: Zoom) => void;
  /** Site setting: keep the rows of the top units in view while scrolling down. */
  pinTopUnits: boolean;
  /** Changes whenever events were modified, to load them again. */
  refreshKey: number;
  onSelect: (event: CalendarEvent) => void;
  onError: (message: string | null) => void;
  /** What the period on screen has bars (and holidays) of, for the legend. */
  onScreenChange: (shown: OnScreen) => void;
}

const ZOOMS: { value: Zoom; label: string; months: number }[] = [
  { value: 'year', label: 'שנה', months: 12 },
  { value: 'quarter', label: 'רבעון', months: 3 },
  { value: 'month', label: 'חודש', months: 1 },
];

const LANE_HEIGHT = 24;
const HEAD_ROW = 30;
const DAY_MS = 86_400_000;

const monthName = new Intl.DateTimeFormat('he-IL', { month: 'long', timeZone: 'UTC' });
const pad = (n: number) => String(n).padStart(2, '0');
/** Days since the epoch for a YYYY-MM-DD date. */
const dayNumber = (isoDate: string) => Date.parse(isoDate) / DAY_MS;
const daysInMonth = (year: number, month: number) => new Date(Date.UTC(year, month, 0)).getUTCDate();

/** The period on screen and the header cells that divide it. */
function period(month: string, zoom: Zoom) {
  const [year, m] = month.split('-').map(Number);
  const count = ZOOMS.find((z) => z.value === zoom)!.months;
  const first = zoom === 'year' ? 1 : zoom === 'quarter' ? m - ((m - 1) % 3) : m;
  const months = Array.from({ length: count }, (_, i) => first + i);
  const last = months[count - 1];
  const from = `${year}-${pad(first)}-01`;
  const to = `${year}-${pad(last)}-${pad(daysInMonth(year, last))}`;

  const cells =
    zoom === 'month'
      ? Array.from({ length: daysInMonth(year, m) }, (_, i) => ({ label: String(i + 1), days: 1 }))
      : months.map((mm) => ({
          label: monthName.format(new Date(Date.UTC(year, mm - 1, 1))),
          days: daysInMonth(year, mm),
        }));

  const title =
    zoom === 'year'
      ? String(year)
      : zoom === 'quarter'
        ? `רבעון ${Math.ceil(m / 3)}, ${year}`
        : `${monthName.format(new Date(Date.UTC(year, m - 1, 1)))} ${year}`;

  // Week numbers are shown when a week is wide enough to read: in the quarter and month views.
  // Each cell is one calendar week (Sunday to Saturday), cut where the period begins or ends.
  const weeks: { label: string; days: number }[] = [];
  if (zoom !== 'year') {
    for (let day = from; day <= to; ) {
      const [yy, mm, dd] = day.split('-').map(Number);
      const weekday = new Date(Date.UTC(yy, mm - 1, dd)).getUTCDay();
      const saturday = addDays(day, 6 - weekday);
      const last = saturday < to ? saturday : to;
      weeks.push({ label: String(weekNumberOfRow(addDays(day, -weekday))), days: dayNumber(last) - dayNumber(day) + 1 });
      day = addDays(last, 1);
    }
  }

  return { from, to, cells, weeks, title, totalDays: dayNumber(to) - dayNumber(from) + 1 };
}

// Drawn rather than typed: arrow characters get mirrored inside right-to-left text.
export function Chevron({ direction }: { direction: 'left' | 'right' }) {
  return (
    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="3" aria-hidden="true">
      <path d={direction === 'right' ? 'M9 5l7 7-7 7' : 'M15 5l-7 7 7 7'} strokeLinecap="round" strokeLinejoin="round" />
    </svg>
  );
}

/** Stacks overlapping events of one row into lanes. Returns each event's lane and the lane count. */
function assignLanes(events: CalendarEvent[]) {
  const sorted = [...events].sort(
    (a, b) => a.startDate.localeCompare(b.startDate) || b.endDate.localeCompare(a.endDate),
  );
  const laneEnds: string[] = [];
  const placed = sorted.map((event) => {
    let lane = laneEnds.findIndex((end) => end < event.startDate);
    if (lane === -1) lane = laneEnds.length;
    laneEnds[lane] = event.endDate;
    return { event, lane };
  });
  return { placed, lanes: Math.max(1, laneEnds.length) };
}

export function YearTimeline({
  units, unitsById, categories, layers, statuses, colorBy, filters, month, zoom,
  onMonthChange, onZoomChange, pinTopUnits, refreshKey, onSelect, onError, onScreenChange,
}: Props) {
  const hoverCard = useHoverCard();
  const [events, setEvents] = useState<CalendarEvent[]>([]);
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const { from, to, cells, weeks, title, totalDays } = useMemo(() => period(month, zoom), [month, zoom]);
  const struck = useMemo(() => new Set(statuses.filter((s) => s.strike).map((s) => s.name)), [statuses]);

  useEffect(() => {
    let cancelled = false;
    fetchEvents(from, to, filters, true).then(
      (loaded) => {
        if (cancelled) return;
        setEvents(loaded);
        onError(null);
      },
      (error) => {
        if (cancelled) return;
        setEvents([]);
        onError(error instanceof Error ? error.message : 'טעינת המופעים נכשלה');
      },
    );
    return () => {
      cancelled = true;
    };
  }, [from, to, filters, refreshKey, onError]);

  // One row per visible unit. A collapsed unit also shows the events of everything beneath it,
  // so collapsing never hides events.
  // The units listed under the filters, collapsed or not (the label column is sized by them all).
  const listedUnits = useMemo(
    () => chartUnits(units, { units: filters.units, hideUnits: filters.hideUnits, unitsExact: filters.unitsExact }),
    [units, filters.units, filters.hideUnits, filters.unitsExact],
  );

  const rows = useMemo(() => {
    const { tree, shown } = listedUnits;
    const hasChildren = new Set(units.map((unit) => unit.parentId));

    // For each unit, the row its events are drawn in: itself, or its topmost collapsed ancestor.
    const rowOf = new Map<string, string>();
    for (const { unit } of tree) {
      const parentRow = rowOf.get(unit.parentId);
      const hiddenUnder =
        parentRow !== undefined && (parentRow !== unit.parentId || (collapsed.has(unit.parentId) && shown.has(unit.parentId)))
          ? parentRow
          : null;
      rowOf.set(unit.id, hiddenUnder ?? unit.id);
    }

    const byRow = new Map<string, CalendarEvent[]>();
    for (const event of events) {
      const row = rowOf.get(event.unitId);
      if (row) byRow.set(row, [...(byRow.get(row) ?? []), event]);
    }

    const minDepth = Math.min(...tree.filter(({ unit }) => shown.has(unit.id)).map((r) => r.depth));
    return tree
      .filter(({ unit }) => shown.has(unit.id) && rowOf.get(unit.id) === unit.id)
      .map(({ unit, depth }) => ({
        unit,
        // A top unit: one with no unit above it.
        top: depth === 0,
        depth: depth - minDepth,
        expandable: hasChildren.has(unit.id),
        ...assignLanes(byRow.get(unit.id) ?? []),
      }));
  }, [units, events, collapsed, listedUnits]);

  // The layers in view: all of them but those unticked in the filter.
  const layersById = useMemo(() => new Map(layers.map((layer) => [layer.id, layer])), [layers]);
  const shownLayers = layers.filter(
    (layer) => (!filters.layers.length || filters.layers.includes(layer.id)) && !filters.hideLayers.includes(layer.id),
  );
  const holidays = events.filter((event) => layersById.get(event.layerId)?.kind === HOLIDAYS);

  // One row per layer, above the units, in the layers' order: a holidays layer lists its days by
  // name; any other layer has its events as bars.
  const layerRows = useMemo(
    () => shownLayers.map((layer) => ({ layer, ...assignLanes(layer.kind === HOLIDAYS ? [] : events.filter((event) => event.layerId === layer.id)) })),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [events, layers, filters.layers, filters.hideLayers],
  );

  // The text is larger on wide screens (--text-scale in styles.css, from 1800px and from 2400px):
  // crossing one of those widths measures the labels again.
  const [textScaleStep, setTextScaleStep] = useState(0);
  useEffect(() => {
    const queries = ['(min-width: 1800px)', '(min-width: 2400px)'].map((query) => window.matchMedia(query));
    const changed = () => setTextScaleStep((step) => step + 1);
    for (const query of queries) query.addEventListener('change', changed);
    return () => {
      for (const query of queries) query.removeEventListener('change', changed);
    };
  }, []);

  // The label column fits the longest label of every row the graph can show under the filters, so
  // collapsing or expanding a unit never changes it.
  const labelWidth = useMemo(
    () =>
      labelColumnWidth(
        [
          ...listedUnits.listed.map(({ unit, depth }) => ({ name: unit.name, depth, icon: !!unit.icon })),
          ...shownLayers.map((layer) => ({ name: layer.name, depth: 0, icon: !!layer.icon, bold: layer.kind === HOLIDAYS })),
        ],
        measureText,
      ),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [listedUnits, layers, filters.layers, filters.hideLayers, textScaleStep],
  );

  // The legend lists what is drawn: the bars in the rows (a collapsed row keeps the colours of the
  // units beneath it), the bars of the layers, and the holidays.
  const shown = useMemo(
    () =>
      onScreen(
        [
          ...rows.flatMap((r) => r.placed.map((p) => p.event)),
          ...layerRows.flatMap((r) => r.placed.map((p) => p.event)),
          ...events.filter((event) => layersById.get(event.layerId)?.kind === HOLIDAYS),
        ],
        from,
        to,
      ),
    [rows, layerRows, events, layersById, from, to],
  );
  useEffect(() => onScreenChange(shown), [shown, onScreenChange]);
  const showCard = (event: CalendarEvent, element: Element) =>
    hoverCard.show(
      cardContent(event, { units: unitsById, categories, layers: layersById }, { recent: isRecent(event.updatedAt), recentDays: RECENT_DAYS }),
      element,
    );

  const today = toIsoDate(new Date());
  const startDay = dayNumber(from);
  const percent = (days: number) => `${(days / totalDays) * 100}%`;
  const todayOffset = dayNumber(today) - startDay;

  function toggle(unitId: string) {
    setCollapsed((current) => {
      const next = new Set(current);
      if (!next.delete(unitId)) next.add(unitId);
      return next;
    });
  }

  function bar({ event, lane }: { event: CalendarEvent; lane: number }) {
    const layer = layersById.get(event.layerId);
    // An event of a layer is in its layer's colour where the others have their unit's, and in its
    // category's when coloured by category.
    const color = safeColor(
      colorBy === 'category' ? categories.get(event.categoryId)?.color : layer ? layer.color : unitsById.get(event.unitId)?.color,
    );
    // Clipped to the period on screen.
    const start = Math.max(dayNumber(event.startDate), startDay);
    const end = Math.min(dayNumber(event.endDate), startDay + totalDays - 1);
    const recent = isRecent(event.updatedAt);
    const classes = ['yt-event'];
    if (event.endDate < today) classes.push('is-past');
    if (struck.has(event.status)) classes.push('is-cancelled');
    if (recent) classes.push('is-recent');
    if (event.blockedUnits) classes.push('is-blocking');
    if (event.locked) classes.push('is-locked');

    const dates =
      event.startDate === event.endDate
        ? formatDate(event.startDate)
        : `${formatDate(event.startDate)} עד ${formatDate(event.endDate)}`;
    // For screen readers only; what the eye sees on hover is the card (useHoverCard), so there is
    // no native title to show the same words twice.
    const summary = [
      event.title,
      [dates, event.startTime].filter(Boolean).join(', '),
      layer ? layer.name : unitPath(unitsById, event.unitId),
      event.status,
      event.blockedUnits ? 'חוסם הוספת מופעים במסגרות שנבחרו' : '',
      event.locked ? 'נעול על ידי מנהל מערכת' : '',
      event.internal ? 'מופע פנימי' : '',
    ].filter(Boolean).join('\n');

    // A one-day event is a point - except when zoomed into a month, where a day is wide enough.
    const isPoint = event.startDate === event.endDate && zoom !== 'month';
    if (isPoint) classes.push('yt-point');

    return (
      <button
        key={event.id}
        type="button"
        className={classes.join(' ')}
        aria-label={summary}
        onClick={() => onSelect(event)}
        onMouseEnter={(e) => showCard(event, e.currentTarget)}
        onMouseLeave={(e) => hoverCard.hide(e.currentTarget)}
        style={{
          top: lane * LANE_HEIGHT + 4,
          insetInlineStart: percent(isPoint ? start - startDay + 0.5 : start - startDay),
          width: isPoint ? undefined : percent(end - start + 1),
          background: color,
          color: textColorOn(color),
        }}
      >
        {/* The marks stand before (to the right of) the name. */}
        {!isPoint && recent && <span className="recent-mark" />}
        {!isPoint && event.locked && <span className="lock-mark" />}
        {!isPoint && event.blockedUnits && <span className="noentry-mark" />}
        {!isPoint && event.internal && <span className="internal-mark" />}
        {!isPoint && event.title}
      </button>
    );
  }

  // Day offsets of the divisions between header cells.
  const boundaries: number[] = [];
  cells.slice(0, -1).reduce((offset, cell) => {
    boundaries.push(offset + cell.days);
    return offset + cell.days;
  }, 0);

  const pinned = pinTopUnits ? rows.filter((r) => r.top) : [];
  const rest = pinTopUnits ? rows.filter((r) => !r.top) : rows;

  const row = ({ unit, depth, expandable, placed, lanes }: (typeof rows)[number]) => (
    <div key={unit.id} className="yt-row">
      <div className="yt-label" style={{ paddingInlineStart: 8 + depth * 16 }}>
        {expandable ? (
          <button
            type="button"
            className="yt-toggle"
            aria-expanded={!collapsed.has(unit.id)}
            aria-label={collapsed.has(unit.id) ? `הרחבת ${unit.name}` : `קיפול ${unit.name}`}
            onClick={() => toggle(unit.id)}
          >
            {collapsed.has(unit.id) ? '◂' : '▾'}
          </button>
        ) : (
          <span className="yt-toggle" />
        )}
        <span className="swatch" style={{ background: safeColor(unit.color) }} />
        {unit.icon && <img className="unit-icon" src={unit.icon} alt="" />}
        <span className="yt-name" title={unit.name}>{unit.name}</span>
      </div>
      <div className="yt-track" style={{ height: lanes * LANE_HEIGHT + 8 }}>
        {placed.map(bar)}
      </div>
    </div>
  );

  const span = (event: CalendarEvent) => {
    const start = Math.max(dayNumber(event.startDate), startDay);
    const end = Math.min(dayNumber(event.endDate), startDay + totalDays - 1);
    return { insetInlineStart: percent(start - startDay), width: percent(end - start + 1) };
  };

  const layerRow = ({ layer, placed, lanes }: (typeof layerRows)[number]) =>
    layer.kind === HOLIDAYS ? (
      // Each holiday is also a shaded column down the whole graph (see `lines`).
      <div key={layer.id} className="yt-row yt-holidays">
        <div className="yt-label">
          <span className="yt-toggle" />
          <span className="swatch holiday-swatch" style={{ ['--layer-color' as string]: safeColor(layer.color) }} />
          {layer.icon && <img className="unit-icon" src={layer.icon} alt="" />}
          <span className="yt-name" title={layer.name}>{layer.name}</span>
        </div>
        <div className="yt-track">
          {holidays
            .filter((event) => event.layerId === layer.id)
            .map((event) => (
              <button
                key={event.id}
                type="button"
                className={event.endDate < today ? 'yt-holiday-name is-past' : 'yt-holiday-name'}
                onClick={() => onSelect(event)}
                onMouseEnter={(e) => showCard(event, e.currentTarget)}
                onMouseLeave={(e) => hoverCard.hide(e.currentTarget)}
                style={{ ...span(event), ['--layer-color' as string]: safeColor(layer.color) }}
              >
                {event.title}
              </button>
            ))}
        </div>
      </div>
    ) : (
      <div key={layer.id} className="yt-row">
        <div className="yt-label">
          <span className="yt-toggle" />
          <span className="swatch" style={{ background: safeColor(layer.color) }} />
          {layer.icon && <img className="unit-icon" src={layer.icon} alt="" />}
          <span className="yt-name" title={layer.name}>{layer.name}</span>
        </div>
        <div className="yt-track" style={{ height: lanes * LANE_HEIGHT + 8 }}>
          {placed.map(bar)}
        </div>
      </div>
    );

  // Vertical lines over the tracks: the header divisions, the holidays (shaded), and today.
  const lines = (
    <div className="yt-lines" aria-hidden="true">
      {holidays.map((event) => (
        <span
          key={event.id}
          className={event.endDate < today ? 'yt-holiday is-past' : 'yt-holiday'}
          style={{ ...span(event), background: `${safeColor(layersById.get(event.layerId)?.color)}2e` }}
        />
      ))}
      {boundaries.map((offset) => (
        <span key={offset} className="yt-line" style={{ insetInlineStart: percent(offset) }} />
      ))}
      {todayOffset >= 0 && todayOffset < totalDays && (
        <span className="yt-today" style={{ insetInlineStart: percent(todayOffset + 0.5) }} />
      )}
    </div>
  );

  const step = ZOOMS.find((z) => z.value === zoom)!.months;

  return (
    <div className="yt">
      <div className="yt-toolbar">
        {/* Right-to-left: "previous" is on the right and points right. */}
        <div className="yt-nav">
          <button type="button" aria-label="הקודם" onClick={() => onMonthChange(shiftMonth(month, -step))}>
            <Chevron direction="right" />
          </button>
          <button type="button" aria-label="הבא" onClick={() => onMonthChange(shiftMonth(month, step))}>
            <Chevron direction="left" />
          </button>
          <button type="button" onClick={() => onMonthChange(currentMonth())}>היום</button>
        </div>
        <h2>{title}</h2>
        <div className="segmented" role="group" aria-label="טווח תצוגה">
          {ZOOMS.map((z) => (
            <button key={z.value} type="button" aria-pressed={zoom === z.value} onClick={() => onZoomChange(z.value)}>
              {z.label}
            </button>
          ))}
        </div>
      </div>

      <div className="yt-scroll">
        <div
          className={`yt-grid yt-zoom-${zoom}`}
          style={{
            '--head-height': `${HEAD_ROW * (weeks.length ? 2 : 1)}px`,
            '--label-width': `${labelWidth}px`,
          } as React.CSSProperties}
        >
          {/* The header - and, when the site is set so, the top units - stay in view while scrolling. */}
          <div className="yt-pinned">
            <div className="yt-row yt-head">
              <div className="yt-label">מסגרת</div>
              <div className="yt-track">
                {cells.map((cell, index) => (
                  <div key={index} className="yt-cell" style={{ width: percent(cell.days) }}>
                    {cell.label}
                  </div>
                ))}
              </div>
            </div>
            {weeks.length > 0 && (
              <div className="yt-row yt-head yt-weeks">
                <div className="yt-label">שבוע</div>
                <div className="yt-track">
                  {weeks.map((week, index) => (
                    <div key={index} className="yt-cell" style={{ width: percent(week.days) }}>
                      {/* A week cut short at the edge of the period has no room for its number. */}
                      {week.days >= 3 || zoom === 'month' ? week.label : ''}
                    </div>
                  ))}
                </div>
              </div>
            )}
            {/* The layers, above the units - here when the top units are kept in view too. */}
            {pinned.length > 0 && layerRows.map(layerRow)}
            {pinned.map(row)}
            {pinned.length > 0 && lines}
          </div>

          <div className="yt-rest">
            {pinned.length === 0 && layerRows.map(layerRow)}
            {rest.map(row)}
            {lines}
          </div>
        </div>
      </div>

      <p className="yt-empty">
        {rows.length === 0
          ? 'אין מסגרות להצגה.'
          : 'בגרף מופיעים רק מופעים שסומנו "הצגה בגרף השנתי". כל המופעים מופיעים בלוח החודשי.'}
      </p>
      {hoverCard.card}
    </div>
  );
}
