import type React from 'react';
import { type ReactNode, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { fetchEvents } from './api';
import { safeColor, textColorOn } from './colors';
import { DAY_MS, shiftMonth, showDateRange, toIsoDate } from './dates';
import { currentMonth, type Filters, type Zoom } from './filters';
import { message } from './helpers';
import { useHoverCard } from './HoverCard';
import { cardContent, type OnScreen, onScreen } from './legend';
import { isRecent, RECENT_DAYS } from './RecentChanges';
import { type CalendarEvent, type Category, type ColorBy, HOLIDAYS, type Layer, type Status, type Unit } from './types';
import { chartUnits, labelColumnWidth } from './timelineLabels';
import { ownerLabel } from './orphans';
import { periodWeeks, readPins, rowOfUnits, splitPinned, toggleWeekMark, togglePin, weekLabel } from './timelineRows';
import { IconImage } from './IconField';
import { audienceMark } from './audience';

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
  /** The user logged in, null for a visitor: whose frozen rows this browser keeps. */
  userId: string | null | undefined;
  /** Changes whenever events were modified, to load them again. */
  refreshKey: number;
  onSelect: (event: CalendarEvent) => void;
  onError: (message: string | null) => void;
  /** What the period on screen has bars (and holidays) of, for the legend. */
  onScreenChange: (shown: OnScreen) => void;
  /** SharePoint version: the switch "מופעים | תעסוקה", before the arrows (see OccupancyGraph). */
  modeSwitch?: ReactNode;
}

const ZOOMS: { value: Zoom; label: string; months: number }[] = [
  { value: 'year', label: 'שנה', months: 12 },
  { value: 'quarter', label: 'רבעון', months: 3 },
  { value: 'month', label: 'חודש', months: 1 },
];

const LANE_HEIGHT = 24;
const HEAD_ROW = 30;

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

  // The week row, in every view: one cell per calendar week (Sunday to Saturday), cut where the
  // period begins or ends.
  const weeks = periodWeeks(from, to);

  return { from, to, cells, weeks, title, totalDays: dayNumber(to) - dayNumber(from) + 1 };
}

/** A pushpin, for the button that freezes a row at the top of the graph. */
function PinIcon() {
  return (
    <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" aria-hidden="true">
      <path d="M12 17v5" strokeLinecap="round" />
      <path
        d="M5 17h14v-1.8a2 2 0 0 0-1.1-1.8l-1.8-.9A2 2 0 0 1 15 10.8V6h1a2 2 0 0 0 0-4H8a2 2 0 0 0 0 4h1v4.8a2 2 0 0 1-1.1 1.7l-1.8.9A2 2 0 0 0 5 15.2Z"
        strokeLinejoin="round"
      />
    </svg>
  );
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
  onMonthChange, onZoomChange, userId, refreshKey, onSelect, onError, onScreenChange, modeSwitch,
}: Props) {
  const hoverCard = useHoverCard();
  const [events, setEvents] = useState<CalendarEvent[]>([]);
  const [collapsed, setCollapsed] = useState<Set<string>>(new Set());
  const { from, to, cells, weeks, title, totalDays } = useMemo(() => period(month, zoom), [month, zoom]);
  const struck = useMemo(() => new Set(statuses.filter((s) => s.strike).map((s) => s.name)), [statuses]);

  // The rows (layers and units) this user keeps frozen at the top, kept in this browser.
  const [pins, setPins] = useState<Set<string>>(() => readPins(userId));
  useEffect(() => setPins(readPins(userId)), [userId]);
  const flipPin = (id: string) => setPins((current) => togglePin(userId, current, id));

  // The week marked by a click in the week row, for the period it was marked in: another period
  // shows no mark. Not kept.
  const [mark, setMark] = useState<{ period: string; sunday: string } | null>(null);
  const markedWeek = mark && mark.period === `${from}/${to}` ? mark.sunday : null;
  const clickWeek = (sunday: string) => {
    const next = toggleWeekMark(markedWeek, sunday);
    setMark(next ? { period: `${from}/${to}`, sunday: next } : null);
  };

  // The frozen rows scroll inside their own block once they would take more than about half of
  // the graph's visible height, so the other rows can still be reached.
  const scrollRef = useRef<HTMLDivElement>(null);
  const [visibleHeight, setVisibleHeight] = useState(0);
  useEffect(() => {
    const element = scrollRef.current;
    if (!element) return;
    const measure = () => setVisibleHeight(element.clientHeight);
    measure();
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(measure);
    observer.observe(element);
    return () => observer.disconnect();
  }, []);

  // When the frozen rows scroll on their own, their scroll bar takes width from their tracks; the
  // other rows leave the same room (--pin-gutter), so the months, bars and lines stay aligned.
  const pinnedRef = useRef<HTMLDivElement>(null);
  const [gutter, setGutter] = useState(0);
  useLayoutEffect(() => {
    const element = pinnedRef.current;
    setGutter(element ? element.offsetWidth - element.clientWidth : 0);
  });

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
        onError(message(error, 'טעינת המופעים נכשלה'));
      },
    );
    return () => {
      cancelled = true;
    };
  }, [from, to, filters, refreshKey, onError]);

  // One row per visible unit. A collapsed unit also shows the events of everything beneath it,
  // so collapsing never hides events. A unit whose own events are hidden is still a row (a heading)
  // while units beneath it are: its own events are not fetched, so it has no bars of its own.
  // The units listed under the filters, collapsed or not (the label column is sized by them all).
  const listedUnits = useMemo(
    () => chartUnits(units, { units: filters.units, hideUnits: filters.hideUnits, hideOwn: filters.hideOwn, unitsExact: filters.unitsExact }),
    [units, filters.units, filters.hideUnits, filters.hideOwn, filters.unitsExact],
  );

  const rows = useMemo(() => {
    const { tree, shown } = listedUnits;
    const hasChildren = new Set(units.map((unit) => unit.parentId));

    // For each unit, the row its events are drawn in: itself, or its topmost collapsed ancestor.
    const rowOf = rowOfUnits(tree, shown, collapsed);

    const byRow = new Map<string, CalendarEvent[]>();
    for (const event of events) {
      const row = rowOf.get(event.unitId);
      if (!row) continue;
      const list = byRow.get(row);
      if (list) list.push(event);
      else byRow.set(row, [event]);
    }

    const minDepth = Math.min(...tree.filter(({ unit }) => shown.has(unit.id)).map((r) => r.depth));
    return tree
      .filter(({ unit }) => shown.has(unit.id) && rowOf.get(unit.id) === unit.id)
      .map(({ unit, depth }) => ({
        unit,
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
    // "מקומי" or "משותף" (SharePoint version; "פנימי" in the server version) - see audienceMark.
    const audience = audienceMark(event, unitsById);
    const classes = ['yt-event'];
    if (event.endDate < today) classes.push('is-past');
    if (struck.has(event.status)) classes.push('is-cancelled');
    if (recent) classes.push('is-recent');
    if (event.blockedUnits) classes.push('is-blocking');
    if (event.locked) classes.push('is-locked');

    const dates = showDateRange(event.startDate, event.endDate);
    // For screen readers only; what the eye sees on hover is the card (useHoverCard), so there is
    // no native title to show the same words twice.
    const summary = [
      event.title,
      [dates, event.startTime].filter(Boolean).join(', '),
      ownerLabel(event, unitsById, layersById),
      event.status,
      event.blockedUnits ? 'חוסם הוספת מופעים במסגרות שנבחרו' : '',
      event.locked ? 'נעול על ידי מנהל מערכת' : '',
      audience?.label ?? '',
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
        {!isPoint && audience && <span className={audience.className} />}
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

  // The frozen rows and the rest, each in the usual order (layers first, units in tree order).
  const pinnedUnits = splitPinned(rows, pins, (r) => r.unit.id);
  const pinnedLayers = splitPinned(layerRows, pins, (r) => r.layer.id);
  const anyPinned = pinnedUnits.pinned.length + pinnedLayers.pinned.length > 0;
  const pinnedMax = visibleHeight ? Math.max(LANE_HEIGHT * 3, Math.round(visibleHeight / 2) - HEAD_ROW * 2) : undefined;

  // The button at the end of a label that freezes the row at the top, or lets it scroll again.
  const pinButton = (id: string, name: string) => {
    const pinned = pins.has(id);
    const action = pinned ? 'ביטול הקפאה' : 'הקפאת השורה למעלה';
    return (
      <button
        type="button"
        className={pinned ? 'yt-pin is-pinned' : 'yt-pin'}
        aria-pressed={pinned}
        aria-label={`${action}: ${name}`}
        title={action}
        onClick={() => flipPin(id)}
      >
        <PinIcon />
      </button>
    );
  };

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
        {unit.icon && <IconImage className="unit-icon" src={unit.icon} />}
        <span className="yt-name" title={unit.name}>{unit.name}</span>
        {pinButton(unit.id, unit.name)}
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
          {layer.icon && <IconImage className="unit-icon" src={layer.icon} />}
          <span className="yt-name" title={layer.name}>{layer.name}</span>
          {pinButton(layer.id, layer.name)}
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
          {layer.icon && <IconImage className="unit-icon" src={layer.icon} />}
          <span className="yt-name" title={layer.name}>{layer.name}</span>
          {pinButton(layer.id, layer.name)}
        </div>
        <div className="yt-track" style={{ height: lanes * LANE_HEIGHT + 8 }}>
          {placed.map(bar)}
        </div>
      </div>
    );

  // The marked week, clipped to the period like its cell.
  const marked = weeks.find((week) => week.sunday === markedWeek);

  // Vertical lines over the tracks: the header divisions, the holidays (shaded), the marked week
  // (shaded) and today.
  const lines = (
    <div className="yt-lines" aria-hidden="true">
      {marked && (
        <span
          className="yt-week-mark"
          style={{ insetInlineStart: percent(dayNumber(marked.start) - startDay), width: percent(marked.days) }}
        />
      )}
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
        <div className="yt-start">
          {modeSwitch}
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

      <div className="yt-scroll" ref={scrollRef}>
        <div
          className={`yt-grid yt-zoom-${zoom}`}
          style={{ '--label-width': `${labelWidth}px`, '--pin-gutter': `${gutter}px` } as React.CSSProperties}
        >
          {/* The header, the week row and the rows this user froze stay in view while scrolling. */}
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
            <div className="yt-row yt-head yt-weeks">
              <div className="yt-label">שבוע</div>
              <div className="yt-track">
                {/* A click marks the week down the whole graph; a click on the marked week unmarks it. */}
                {weeks.map((week) => {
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
                      onClick={() => clickWeek(week.sunday)}
                    >
                      {/* The marked week shows its number even where the year view skips it. */}
                      {isMarked && week.days >= 3 ? week.number : weekLabel(week, zoom)}
                    </button>
                  );
                })}
              </div>
            </div>
            {anyPinned && (
              <div className="yt-pinned-rows" ref={pinnedRef} style={{ maxHeight: pinnedMax }}>
                <div className="yt-block">
                  {pinnedLayers.pinned.map(layerRow)}
                  {pinnedUnits.pinned.map(row)}
                  {lines}
                </div>
              </div>
            )}
          </div>

          <div className="yt-rest yt-block">
            {pinnedLayers.rest.map(layerRow)}
            {pinnedUnits.rest.map(row)}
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
