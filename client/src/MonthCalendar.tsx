import type { EventInput, EventSourceFuncArg } from '@fullcalendar/core';
import heLocale from '@fullcalendar/core/locales/he';
import dayGridPlugin from '@fullcalendar/daygrid';
import interactionPlugin from '@fullcalendar/interaction';
import FullCalendar from '@fullcalendar/react';
import { type ReactNode, useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal, flushSync } from 'react-dom';
import { FILE_ONLY, fetchBlockingEvents, fetchEvents, fetchSpaces, fetchStays } from './api';
import { safeColor, textColorOn } from './colors';
import { addDays, DAY_MS, isoOfParts, toIsoDate, weekNumberOfRow } from './dates';
import type { Filters } from './filters';
import { message } from './helpers';
import { useHoverCard } from './HoverCard';
import { EventIcon, RoundEventIcon } from './IconField';
import { cardContent, drawnAsEdges, eventIcon, NOTHING_ON_SCREEN, type OnScreen, onScreen } from './legend';
import { dayPieces } from './dayTint';
import { fitMonth, unfitMonth } from './printFit';
import { fullScreenAction, isTyping } from './fullScreen';
import { coversCellTop, grewDown, placeBox } from './moreBox';
import { dayMaxEventsFor } from './printHeader';
import { isRecent, RECENT_DAYS } from './RecentChanges';
import { type CalendarEvent, type Category, type ColorBy, HOLIDAYS, type Layer, type Status, type Unit, type User } from './types';
import { blockersFor } from './units';
import { blockerPlace } from './files/rules.ts';
import { moreLabel, weekFit, weekItems, weekStarts } from './weekColumn';
import { audienceMark } from './audience';
import { dayDate, dayName } from './locationWeek';
import { barHours, longFormDisplay, monthOfWeek, showLongForm, weekOfMonth, weekTitle } from './weekView';
import {
  calendarCard, isStayEvent, OCCUPANCY_CATEGORY, OCCUPANCY_CATEGORY_ID, printedOnScreen, showStays, stayDisplay, stayEvents,
} from './stayEvents';

interface Props {
  units: Map<string, Unit>;
  categories: Map<string, Category>;
  layers: Map<string, Layer>;
  statuses: Status[];
  colorBy: ColorBy;
  filters: Filters;
  /** The month to open on, YYYY-MM; changed from outside (a row of the search), the view moves to it. */
  initialMonth: string;
  onMonthChange: (month: string) => void;
  /**
   * SharePoint version: the week shown (its Sunday), the "שבוע" of the "חודש | שבוע" switch; null
   * shows the month. Changed from outside (a row of the search), the view moves to it.
   */
  week: string | null;
  onWeekChange: (week: string | null) => void;
  /** The logged-in user, if any: an editor sees the days blocked for them. */
  user: User | null;
  /** Whether the current user may change the event (always false for a viewer). */
  canEditEvent: (event: CalendarEvent) => boolean;
  /** Whether the current user may add events at all. */
  canCreate: boolean;
  /** Changes whenever events were modified, to make the calendar load them again. */
  refreshKey: number;
  onSelect: (event: CalendarEvent) => void;
  /**
   * A day was clicked, or a range of days dragged over (both dates inclusive). `blockedNotice` says
   * why the days are blocked for the user, when they are: the event can then only be asked for.
   */
  onCreate: (startDate: string, endDate: string, blockedNotice?: string) => void;
  /** An event was dragged or stretched. Rejecting puts it back where it was. */
  onMove: (event: CalendarEvent, startDate: string, endDate: string) => Promise<void>;
  onError: (message: string | null) => void;
  /** What the days on screen have events of, for the legend. */
  onScreenChange: (shown: OnScreen) => void;
  /**
   * SharePoint version, the month only: the full-screen mode is on (fullScreen.ts). The calendar
   * offers "⛶ מסך מלא" beside "חודש | שבוע", and in the mode answers ← → (the months) and Esc (leave).
   */
  fullScreen?: boolean;
  onFullScreenChange?: (on: boolean) => void;
}

/**
 * An event of a "first and last day only" category (training courses and the like) is not drawn
 * across all its days when it lasts 4 days or more (drawnAsEdges): it appears on its first day as
 * "תחילת …" and on its last as "סיום …". A shorter one is a normal bar. The yearly graph still
 * shows it in full.
 */
function edgeInputs(event: CalendarEvent, color: string, today: string, struck: Set<string>, units: Map<string, Unit>, inWeek: boolean): EventInput[] {
  const marker = (suffix: string, label: string, date: string): EventInput => ({
    // Not drawn in the week view, which draws the training as one bar (see LONG_FORM).
    display: longFormDisplay('edges', inWeek),
    id: `${event.id}:${suffix}`,
    title: `${label} ${event.title}`,
    allDay: true,
    start: date,
    backgroundColor: color,
    borderColor: color,
    textColor: textColorOn(color),
    classNames: stateClasses(event, date, today, struck, units),
    // Moved through the event's card, not by dragging one of its two ends.
    editable: false,
    extendedProps: { source: event, rank: 1, longForm: 'edges' },
  });
  return [marker('start', 'תחילת', event.startDate), marker('end', 'סיום', event.endDate)];
}

/** `struck` holds the names of the statuses that are shown struck through. */
function stateClasses(event: CalendarEvent, lastDay: string, today: string, struck: Set<string>, units: Map<string, Unit>) {
  const classNames = [];
  if (lastDay < today) classNames.push('is-past');
  if (struck.has(event.status)) classNames.push('is-cancelled');
  // Added or changed lately; the mark goes away by itself once the change is old.
  if (isRecent(event.updatedAt)) classNames.push('is-recent');
  if (event.blockedUnits) classNames.push('is-blocking');
  if (event.locked) classNames.push('is-locked');
  // "מקומי" (one person) or "משותף" (two people) - see audienceMark.
  const audience = audienceMark(event, units)?.className;
  if (audience === 'internal-mark') classNames.push('is-internal');
  if (audience === 'parent-mark') classNames.push('is-parent-audience');
  return classNames;
}

/**
 * A day of a holidays layer is tinted in the layer's colour. Its name is not drawn as an event: it
 * is written at the top of the cell, beside the day's number (see `dayCellContent`). One piece per
 * day on the grid (`from`..`to`), so that every day is tinted whole (see dayTint.ts).
 */
function holidayTint(event: CalendarEvent, color: string, today: string, from: string, to: string): EventInput[] {
  return dayPieces(`${event.id}:tint`, event.startDate, event.endDate, from, to).map((piece) => ({
    ...piece, allDay: true,
    display: 'background', backgroundColor: `${color}33`,
    // A holiday that is over is dimmed, like any event.
    classNames: event.endDate < today ? ['holiday-day', 'is-past'] : ['holiday-day'],
  }));
}

/** The holidays of each day (YYYY-MM-DD) - every day of a holiday of several days. */
function holidaysByDay(holidays: CalendarEvent[]) {
  const byDay = new Map<string, CalendarEvent[]>();
  for (const holiday of holidays) {
    for (let day = holiday.startDate; day <= holiday.endDate; day = addDays(day, 1)) {
      byDay.set(day, [...(byDay.get(day) ?? []), holiday]);
    }
  }
  return byDay;
}

function toInput(event: CalendarEvent, color: string, today: string, editable: boolean, struck: Set<string>, units: Map<string, Unit>): EventInput {
  const allDay = !event.startTime;
  const classNames = stateClasses(event, event.endDate, today, struck, units);
  return {
    id: event.id,
    title: event.title,
    allDay,
    start: allDay ? event.startDate : `${event.startDate}T${event.startTime}`,
    // FullCalendar treats the end of an all-day event as exclusive.
    end: allDay ? addDays(event.endDate, 1) : `${event.endDate}T${event.endTime || '23:59'}`,
    backgroundColor: color,
    borderColor: color,
    textColor: textColorOn(color),
    classNames,
    editable,
    extendedProps: { source: event, rank: 1 },
  };
}

/** An event in the week column: a "תחילת/סיום" event, drawn like a bar with its colour and marks. */
interface ColumnItem {
  /** The event's own dates and title, for choosing and ordering the items of each week. */
  startDate: string;
  endDate: string;
  title: string;
  source: CalendarEvent;
  color: string;
  classNames: string[];
}

/**
 * What an event bar shows: the icon of its unit or layer, then its marks - changed lately, locked,
 * blocking, internal (or shown to the whole group) - before (to the right of) its name. The same in the days and the week column.
 * In the week view, an event with hours also shows them ("08:30–16:00") just before its name.
 */
function BarContent({ title, color, marks, icon, hours = '' }: { title: string; color: string; marks: string[]; icon: string; hours?: string }) {
  return (
    // The colour is kept here too, for print: light, with a thin strip at the side (styles.css).
    <div className="fc-event-main-frame" style={{ ['--event-color' as string]: color }}>
      <div className="fc-event-title-container">
        <div className="fc-event-title fc-sticky">
          {/* On a white circle (styles.css, .bar-icon); a bar without an icon has no circle. */}
          {icon && (
            <span className="bar-icon">
              <RoundEventIcon src={icon} />
            </span>
          )}
          {marks.includes('is-recent') && <span className="recent-mark" />}
          {marks.includes('is-locked') && <span className="lock-mark" />}
          {marks.includes('is-blocking') && <span className="noentry-mark" />}
          {marks.includes('is-internal') && <span className="internal-mark" />}
          {marks.includes('is-parent-audience') && <span className="parent-mark" />}
          {hours && (
            <bdi dir="ltr" className="bar-hours">
              {hours}
            </bdi>
          )}
          {title}
        </div>
      </div>
    </div>
  );
}

/** How a week-column item is drawn and what it does: built in MonthCalendar, used by WeekCell and the "+N" list. */
type DrawItem = (item: ColumnItem) => ReactNode;

/**
 * The cell of the week column at the start of one week row: the week's number, then the long events
 * that run in the week. The row has a fixed height on screen: what does not fit goes to "+N נוספים".
 * On paper every item is shown and the row grows to hold them.
 */
function WeekCell({ number, items, printing, open, draw, onMore }: {
  number: number;
  items: ColumnItem[];
  printing: boolean;
  /** Its "+N" box is open: the link is hidden meanwhile (styles.css). */
  open: boolean;
  draw: DrawItem;
  /** "+N" was pressed: the items from `fit` on are the ones that did not fit. */
  onMore: (fit: number, byKeyboard: boolean) => void;
}) {
  const box = useRef<HTMLDivElement>(null);
  const list = useRef<HTMLDivElement>(null);
  const [room, setRoom] = useState({ available: 0, itemHeight: 0, moreHeight: 0 });
  const measure = useCallback(() => {
    const boxElement = box.current;
    const listElement = list.current;
    if (!boxElement || !listElement) return;
    const first = listElement.querySelector<HTMLElement>(':scope > .fc-daygrid-event-harness');
    const more = listElement.querySelector<HTMLElement>(':scope > .fc-more-link');
    const available = boxElement.clientHeight - listElement.offsetTop - 2;
    setRoom((current) => {
      // The heights of an item (with the gap above it, --bar-gap) and of the "+N" link (with its 2px
      // gap) are learnt from drawn ones, and then kept.
      const itemHeight = first ? first.offsetHeight + (parseFloat(getComputedStyle(first).marginTop) || 0) : current.itemHeight;
      const moreHeight = more ? more.offsetHeight + 2 : current.moreHeight;
      return current.available === available && current.itemHeight === itemHeight && current.moreHeight === moreHeight
        ? current
        : { available, itemHeight, moreHeight };
    });
  }, []);
  // After every drawing (the items changed), and whenever the row changes size.
  useLayoutEffect(measure);
  useEffect(() => {
    const element = box.current;
    if (!element) return;
    const observer = new ResizeObserver(measure);
    observer.observe(element);
    return () => observer.disconnect();
  }, [measure]);

  const fit = printing ? items.length : weekFit(items.length, room.available, room.itemHeight, room.moreHeight || room.itemHeight);
  return (
    <div ref={box} className="week-box">
      <div className="week-num">{number}</div>
      <div ref={list} className="week-items">
        {items.slice(0, fit).map(draw)}
        {fit < items.length && (
          <a
            className="fc-daygrid-more-link fc-more-link"
            tabIndex={0}
            role="button"
            aria-expanded={open}
            onClick={() => onMore(fit, false)}
            onKeyDown={(e) => e.key === 'Enter' && onMore(fit, true)}
          >
            {moreLabel(items.length - fit)}
          </a>
        )}
      </div>
    </div>
  );
}

/**
 * Places an open "+N" box over its cell (see placeBox): as wide as the cell (a half-width Friday or
 * Saturday: as wide as a regular day of its week, growing towards the middle), from its "+N" link
 * down - or up from the cell's bottom in the bottom week row - within the weeks of the calendar.
 * When it then covers the top of the cell (`cellTop`, the day's number and holiday's name) and the
 * day has a holiday, its name is written in the box's first row (`show-holiday`, styles.css).
 */
function placeOver(box: HTMLElement, cell: Element, link: Element, cellTop: Element | null, withHoliday: boolean) {
  const grid = cell.closest('.fc-daygrid-body');
  if (!grid) return;
  const rows = grid.querySelectorAll('tr[role="row"]');
  const lastRow = cell.closest('tr') === rows[rows.length - 1];
  const cellRect = cell.getBoundingClientRect();
  const linkRect = link.getBoundingClientRect();
  const gridRect = grid.getBoundingClientRect();
  const narrow = cell.matches('.fc-day-fri, .fc-day-sat');
  const regular = narrow ? cell.closest('tr')?.querySelector('td.fc-day:not(.fc-day-fri):not(.fc-day-sat)') : null;
  const minWidth = regular ? regular.getBoundingClientRect().width : 0;
  const measure = () => {
    box.style.height = '';
    box.style.width = `${Math.min(Math.max(cellRect.width, minWidth), gridRect.width)}px`;
    return box.getBoundingClientRect().height;
  };
  box.classList.remove('show-holiday');
  let place = placeBox(cellRect, linkRect, gridRect, measure(), lastRow, minWidth);
  if (withHoliday && cellTop && coversCellTop(place, cellTop.getBoundingClientRect().bottom)) {
    box.classList.add('show-holiday');
    place = placeBox(cellRect, linkRect, gridRect, measure(), lastRow, minWidth);
  }
  // Opened downwards from its "+N", the box reads as the cell grown: no top border (styles.css).
  box.classList.toggle('more-down', grewDown(place, linkRect));
  const origin = (box.offsetParent ?? document.body).getBoundingClientRect();
  Object.assign(box.style, {
    top: `${place.top - origin.top}px`,
    left: `${place.left - origin.left}px`,
    right: 'auto',
    width: `${place.width}px`,
    height: place.scroll ? `${place.height}px` : '',
  });
}

/** The button at the bottom of an open "+N" box that closes it. */
const LessButton = ({ onClick }: { onClick: () => void }) => (
  <button type="button" className="more-less" onClick={onClick}>
    פחות
  </button>
);

/** Whether a window (an event's details, a form) is open over the page. */
const dialogOpen = () => document.querySelector('dialog[open]') !== null;

/** FullCalendar's views: the month, and one week (the "שבוע" of the switch). */
const MONTH_VIEW = 'dayGridMonth';
const WEEK_VIEW = 'dayGridWeek';

export function MonthCalendar({
  units, categories, layers, statuses, colorBy, filters, initialMonth, onMonthChange, week, onWeekChange,
  user, canEditEvent, canCreate, refreshKey, onSelect, onCreate, onMove, onError, onScreenChange,
  fullScreen = false, onFullScreenChange,
}: Props) {
  const hoverCard = useHoverCard();
  // "תעסוקה" (SharePoint version): given among the categories in its chosen colour (App), else the default.
  const occupancy = categories.get(OCCUPANCY_CATEGORY_ID) ?? OCCUPANCY_CATEGORY;
  // The categories, "תעסוקה" too: the stays' hover card names it.
  const allCategories = FILE_ONLY && !categories.has(OCCUPANCY_CATEGORY_ID) ? new Map([...categories, [OCCUPANCY_CATEGORY_ID, occupancy]]) : categories;
  const showCard = (event: CalendarEvent, element: Element) =>
    hoverCard.show(calendarCard(event, cardContent(event, { units, categories: allCategories, layers }, { recent: isRecent(event.updatedAt), recentDays: RECENT_DAYS })), element);
  // The events currently blocking this user, to refuse a click on a blocked day right away.
  const blockers = useRef<CalendarEvent[]>([]);
  // The holidays in view, written at the top of their days.
  const [holidays, setHolidays] = useState<Map<string, CalendarEvent[]>>(new Map());
  const wrapper = useRef<HTMLDivElement>(null);
  const calendar = useRef<FullCalendar>(null);
  // The week column: its events, the first day (a Sunday) of every row on screen, and the week
  // whose "+N" box is open (its items from `fit` on are those that did not fit in the cell).
  const [columnItems, setColumnItems] = useState<ColumnItem[]>([]);
  const [sundays, setSundays] = useState<string[]>([]);
  const [openWeek, setOpenWeek] = useState<{ sunday: string; fit: number; byKeyboard: boolean } | null>(null);
  const weekBox = useRef<HTMLDivElement>(null);

  // FullCalendar has no option for an extra column, so a cell is placed at the start of every week
  // row (and of the header row) of its table. Each cell is made once per week and kept, and its
  // content is drawn into it by React (a portal). FullCalendar may draw a row again (a new month,
  // new events, a new size), which can drop or reuse the row: the cells are put back each time the
  // table changes, and the calendar is then asked to measure itself again.
  const cells = useRef(new Map<string, HTMLTableCellElement>());
  const headCell = useRef<HTMLTableCellElement | null>(null);
  const cellFor = (sunday: string) => {
    let cell = cells.current.get(sunday);
    if (!cell) {
      cell = document.createElement('td');
      cell.className = 'week-cell';
      cells.current.set(sunday, cell);
    }
    return cell;
  };
  const attachWeekCells = useCallback(() => {
    const root = wrapper.current;
    if (!root) return false;
    let changed = false;
    if (!headCell.current) {
      const head = document.createElement('th');
      head.className = 'week-head fc-col-header-cell';
      head.innerHTML = '<div class="fc-scrollgrid-sync-inner"><span class="fc-col-header-cell-cushion">שבוע</span></div>';
      headCell.current = head;
    }
    const headRow = root.querySelector('.fc-col-header tr');
    if (headRow && headRow.firstElementChild !== headCell.current) {
      headRow.prepend(headCell.current);
      changed = true;
    }
    for (const row of root.querySelectorAll('.fc-daygrid-body tr[role="row"]')) {
      const sunday = row.querySelector('td[data-date]')?.getAttribute('data-date');
      if (!sunday) continue;
      const cell = cellFor(sunday);
      // A row reused for another week keeps the cell of the week it showed before.
      for (const other of row.querySelectorAll(':scope > td.week-cell')) if (other !== cell) other.remove();
      if (row.firstElementChild !== cell) {
        row.prepend(cell);
        changed = true;
      }
    }
    return changed;
  }, []);
  const placeWeekCells = useCallback(() => {
    if (attachWeekCells()) calendar.current?.getApi().updateSize();
  }, [attachWeekCells]);
  useLayoutEffect(() => {
    const root = wrapper.current;
    if (!root) return;
    placeWeekCells();
    // Any change in the table (FullCalendar drawing it again) puts the cells back before it is shown.
    const observer = new MutationObserver(placeWeekCells);
    observer.observe(root, { childList: true, subtree: true });
    // The month view fills the window's height: when the space for it changes (the window, the
    // legend above it), the calendar measures itself again and the weeks share the new height.
    const resize = new ResizeObserver(() => calendar.current?.getApi().updateSize());
    resize.observe(root);
    return () => {
      observer.disconnect();
      resize.disconnect();
    };
  }, [placeWeekCells]);

  // The "+N" box of a day (moreBox.ts). FullCalendar's own window is used, so that a bar can still
  // be dragged out of it to another day; it is changed as soon as it appears: only the bars that did
  // not fit are left in it, the day's tint is copied under them, a "פחות" button is added, and it is
  // placed over the cell. `opening` is what pressing "+N" said about the box about to open.
  const opening = useRef<{ day: string; hidden: Set<string>; focus: string | null } | null>(null);
  const openDay = useRef<{ box: HTMLElement; day: string; hidden: Set<string> } | null>(null);
  const [dayBox, setDayBox] = useState<{ box: HTMLElement; foot: HTMLElement; day: string; focus: string | null } | null>(null);
  // Esc or "פחות" give the focus back to the day's "+N".
  const returnFocus = useRef<string | null>(null);
  // An event opened from the box. FullCalendar closes its window on any press or Esc, also in the
  // event's details: the box then opens again once every window is closed - unless the calendar
  // was loaded again meanwhile (a save), which closes it.
  const clickedInBox = useRef<string | null>(null);
  const reopen = useRef<{ day: string; key: number; eventId: string | null } | null>(null);
  const reopenFocus = useRef<string | null>(null);
  const waiting = useRef(0);
  const currentKey = useRef(refreshKey);
  currentKey.current = refreshKey;
  const moreLinkOf = (day: string) =>
    wrapper.current?.querySelector<HTMLElement>(`.fc-daygrid-day[data-date="${day}"] .fc-daygrid-more-link`) ?? null;
  const closeDayBox = () => wrapper.current?.querySelector<HTMLElement>('.fc-more-popover .fc-popover-close')?.click();
  const closeWeek = (sunday: string, focusLink: boolean) => {
    setOpenWeek(null);
    if (focusLink) requestAnimationFrame(() => cellFor(sunday).querySelector<HTMLElement>('.fc-more-link')?.focus());
  };
  const closeBoxes = () => {
    closeDayBox();
    setOpenWeek(null);
  };
  const closeBoxesRef = useRef(closeBoxes);
  closeBoxesRef.current = closeBoxes;

  useEffect(() => {
    const root = wrapper.current;
    if (!root) return;
    const hideShown = (box: HTMLElement, hidden: Set<string>) => {
      for (const harness of box.querySelectorAll<HTMLElement>('.fc-popover-body > .fc-daygrid-event-harness')) {
        const id = harness.querySelector<HTMLElement>('.fc-event')?.dataset.eventId ?? '';
        harness.hidden = !hidden.has(id);
      }
    };
    const waitForWindows = () => {
      window.clearInterval(waiting.current);
      waiting.current = window.setInterval(() => {
        if (dialogOpen()) return;
        window.clearInterval(waiting.current);
        const again = reopen.current;
        reopen.current = null;
        if (!again || again.key !== currentKey.current) return;
        reopenFocus.current = again.eventId;
        moreLinkOf(again.day)?.click();
        reopenFocus.current = null;
      }, 150);
    };
    const watch = () => {
      const box = root.querySelector<HTMLElement>('.fc-more-popover');
      const open = openDay.current;
      if (open && box === open.box) {
        // FullCalendar may draw its window again: the bars already in the day stay out of it.
        hideShown(box, open.hidden);
        return;
      }
      if (open) {
        openDay.current = null;
        setDayBox(null);
        if (dialogOpen()) {
          reopen.current = { day: open.day, key: currentKey.current, eventId: clickedInBox.current };
          waitForWindows();
        } else if (returnFocus.current === open.day) moreLinkOf(open.day)?.focus();
        returnFocus.current = null;
      }
      if (!box) return;
      const info = opening.current;
      opening.current = null;
      clickedInBox.current = null;
      if (!info) return;
      box.classList.add('more-box');
      hideShown(box, info.hidden);
      // The day's tint under the bars: today's colour, and its holiday, category and blocked-dates pieces.
      const cell = root.querySelector(`.fc-daygrid-day[data-date="${info.day}"]`);
      const tint = document.createElement('div');
      tint.className = 'more-tint';
      if (cell) {
        tint.style.backgroundColor = getComputedStyle(cell).backgroundColor;
        for (const piece of cell.querySelectorAll('.fc-daygrid-day-bg .fc-daygrid-bg-harness')) {
          if (piece.querySelector('.fc-bg-event')) tint.append(piece.cloneNode(true));
        }
      }
      box.prepend(tint);
      const foot = document.createElement('div');
      foot.className = 'more-foot';
      box.append(foot);
      openDay.current = { box, day: info.day, hidden: info.hidden };
      setDayBox({ box, foot, day: info.day, focus: info.focus });
    };
    const observer = new MutationObserver(watch);
    observer.observe(root, { childList: true, subtree: true });
    // Esc closes the box (FullCalendar's own key), and gives the focus back to "+N". While a window
    // is open the box opens again after it (above).
    const key = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !dialogOpen() && openDay.current) returnFocus.current = openDay.current.day;
    };
    document.addEventListener('keydown', key, true);
    // A new size moves the cells: the boxes close.
    const resize = () => closeBoxesRef.current();
    window.addEventListener('resize', resize);
    return () => {
      observer.disconnect();
      document.removeEventListener('keydown', key, true);
      window.removeEventListener('resize', resize);
      window.clearInterval(waiting.current);
    };
  }, []);

  // Placed once it is drawn with its "פחות" button; opened from the keyboard, the focus goes to its first bar.
  useLayoutEffect(() => {
    const root = wrapper.current;
    if (!dayBox || !root) return;
    const cell = root.querySelector(`.fc-daygrid-day[data-date="${dayBox.day}"]`);
    if (!cell) return;
    const { box } = dayBox;
    placeOver(box, cell, moreLinkOf(dayBox.day) ?? cell, cell.querySelector('.fc-daygrid-day-top'), !!box.querySelector('.box-holiday'));
    const target =
      dayBox.focus === 'first'
        ? box.querySelector<HTMLElement>('.fc-daygrid-event-harness:not([hidden]) .fc-event')
        : dayBox.focus
          ? box.querySelector<HTMLElement>(`.fc-event[data-event-id="${CSS.escape(dayBox.focus)}"]`)
          : null;
    target?.focus();
  }, [dayBox]);

  // The week column's box, the same way (its items are drawn here, not by FullCalendar).
  useLayoutEffect(() => {
    const box = weekBox.current;
    if (!openWeek || !box) return;
    const cell = cellFor(openWeek.sunday);
    placeOver(box, cell, cell.querySelector('.fc-more-link') ?? cell, null, false);
    if (openWeek.byKeyboard) box.querySelector<HTMLElement>('.fc-event')?.focus();
  }, [openWeek]);

  // A month or week chosen outside the calendar (a row of the search across all dates), or the
  // "חודש | שבוע" switch: the view moves to it. The calendar's own moves come back here as the same
  // month or week, and change nothing. On the switch, the events already loaded change their
  // drawing in the same step (showLongForm), so the new view never shows the other one's - before
  // anything is drawn (a layout effect).
  const weekMode = useRef(!!week);
  useLayoutEffect(() => {
    const api = calendar.current?.getApi();
    if (!api) return;
    const inWeek = !!week;
    const switched = weekMode.current !== inWeek;
    weekMode.current = inWeek;
    // One drawing for both changes (the calendar's own `batchRendering`, missing from its types).
    (api as unknown as { batchRendering: (change: () => void) => void }).batchRendering(() => {
      if (switched) showLongForm(api.getEvents(), inWeek);
      if (week) {
        if (api.view.type !== WEEK_VIEW || toIsoDate(api.view.currentStart) !== week) api.changeView(WEEK_VIEW, week);
      } else if (api.view.type !== MONTH_VIEW) api.changeView(MONTH_VIEW, `${initialMonth}-01`);
      else if (toIsoDate(api.view.currentStart).slice(0, 7) !== initialMonth) api.gotoDate(`${initialMonth}-01`);
    });
  }, [initialMonth, week]);

  // A save (or anyone's change) loads the calendar again: an open box closes.
  useEffect(() => {
    reopen.current = null;
    closeBoxesRef.current();
  }, [refreshKey]);

  // The week column's box closes on a press outside it, and with Esc (focus back to its "+N") - but
  // not while a window opened from it is in front.
  useEffect(() => {
    if (!openWeek) return;
    const press = (e: Event) => {
      if (dialogOpen()) return;
      if (!(e.target as Element).closest?.('.week-popover, .week-cell .fc-more-link')) setOpenWeek(null);
    };
    const key = (e: KeyboardEvent) => e.key === 'Escape' && !dialogOpen() && closeWeek(openWeek.sunday, true);
    document.addEventListener('pointerdown', press, true);
    document.addEventListener('keydown', key);
    return () => {
      document.removeEventListener('pointerdown', press, true);
      document.removeEventListener('keydown', key);
    };
  }, [openWeek]);

  // The full-screen mode (fullScreen.ts): → the previous month, ← the next (right-to-left, like the
  // arrow buttons), Esc leaves - not while a window is open or the focus is in a field, and Esc
  // closes an open "+N" box first. Heard before the calendar's own keys (capture on the window), so
  // the state of the boxes is read before Esc closes them. Leaving gives the focus back to
  // "⛶ מסך מלא" when it would otherwise be lost (its own button is gone).
  const onFullScreenChangeRef = useRef(onFullScreenChange);
  onFullScreenChangeRef.current = onFullScreenChange;
  const wasFullScreen = useRef(fullScreen);
  useEffect(() => {
    const left = wasFullScreen.current && !fullScreen;
    wasFullScreen.current = fullScreen;
    if (left && (!document.activeElement || document.activeElement === document.body)) {
      wrapper.current?.querySelector<HTMLElement>('.fc-fullScreen-button')?.focus();
    }
    if (!fullScreen) return;
    const key = (e: KeyboardEvent) => {
      const action = fullScreenAction({
        key: e.key,
        modified: e.ctrlKey || e.altKey || e.metaKey || e.shiftKey,
        dialogOpen: dialogOpen(),
        typing: isTyping(e.target),
        boxOpen: !!wrapper.current?.querySelector('.fc-more-popover') || !!document.querySelector('.week-popover'),
      });
      if (!action) return;
      e.preventDefault();
      if (action === 'exit') return onFullScreenChangeRef.current?.(false);
      const api = calendar.current?.getApi();
      if (action === 'prev') api?.prev();
      else api?.next();
    };
    window.addEventListener('keydown', key, true);
    return () => window.removeEventListener('keydown', key, true);
  }, [fullScreen]);

  // Print (SharePoint version): the calendar places its events by measuring the screen, so it is
  // laid out again at about the width of a landscape A4 page before printing, and back after.
  // On paper every event of a day is shown: there is no "+1 נוספים" to press - but no stay ("תעסוקה"
  // is never printed, see stayDisplay; many stays shrank the month to nothing). The whole month fits
  // one page: scaled down when it would run over (printFit.ts).
  const [printing, setPrinting] = useState(false);
  // Read by the loading (which may run while printing) and the legend: the stays are never printed
  // (stayDisplay), and the legend then leaves out "תעסוקה" (printedOnScreen).
  const printingRef = useRef(false);
  const lastOnScreen = useRef<OnScreen>(NOTHING_ON_SCREEN);
  const onScreenChangeRef = useRef(onScreenChange);
  onScreenChangeRef.current = onScreenChange;
  useEffect(() => {
    const relayout = () => {
      // The week column is printed too: its cells must be in place before the page is laid out.
      attachWeekCells();
      calendar.current?.getApi().updateSize();
      attachWeekCells();
    };
    const layout = (forPrint: boolean) => () => {
      const app = wrapper.current?.closest<HTMLElement>('.app');
      if (!forPrint && app) unfitMonth(app);
      printingRef.current = forPrint;
      closeDayBox();
      flushSync(() => {
        setPrinting(forPrint);
        setOpenWeek(null);
        onScreenChangeRef.current(printedOnScreen(lastOnScreen.current, forPrint));
      });
      // The stays leave the paper (and come back after), before the page is laid out and measured.
      const api = calendar.current?.getApi();
      if (api) {
        (api as unknown as { batchRendering: (change: () => void) => void }).batchRendering(() =>
          showStays(api.getEvents(), weekMode.current, forPrint),
        );
      }
      wrapper.current?.classList.toggle('month-for-print', forPrint);
      relayout();
      // SharePoint version only, where the page's size and margins are set (App.tsx).
      if (forPrint && app && FILE_ONLY) fitMonth(app, relayout);
    };
    const before = layout(true);
    const after = layout(false);
    window.addEventListener('beforeprint', before);
    window.addEventListener('afterprint', after);
    return () => {
      window.removeEventListener('beforeprint', before);
      window.removeEventListener('afterprint', after);
    };
  }, [attachWeekCells]);

  // Pressing a holiday's name opens it - and must not also start choosing days for a new event,
  // which the calendar does on the press itself. So the press stops before it reaches the calendar.
  // The same anywhere in a day's "+N" box but on its bars (which can still be dragged out of it).
  useEffect(() => {
    const element = wrapper.current;
    if (!element) return;
    const stop = (e: Event) => {
      const target = e.target as Element;
      if (target.closest?.('.day-holiday') || (target.closest?.('.fc-more-popover') && !target.closest('.fc-event'))) {
        e.stopPropagation();
      }
    };
    element.addEventListener('mousedown', stop, true);
    element.addEventListener('touchstart', stop, true);
    return () => {
      element.removeEventListener('mousedown', stop, true);
      element.removeEventListener('touchstart', stop, true);
    };
  }, []);

  const loadEvents = useCallback(
    async ({ start, end }: EventSourceFuncArg) => {
      try {
        const [loaded, blocking, stays, spaces] = await Promise.all([
          fetchEvents(toIsoDate(start), toIsoDate(end), filters),
          // Asked for apart from the filters: a blocked day is blocked whatever is being shown.
          user ? fetchBlockingEvents(toIsoDate(start), toIsoDate(end)) : [],
          // SharePoint version, "תעסוקה": the approved plan's stays only (never a draft), shown to
          // everyone, visitors too.
          FILE_ONLY ? fetchStays('approved') : [],
          FILE_ONLY ? fetchSpaces() : [],
        ]);
        onError(null);
        const today = toIsoDate(new Date());
        blockers.current = blockersFor(user, units, blocking);
        const struck = new Set(statuses.filter((status) => status.strike).map((status) => status.name));
        setHolidays(holidaysByDay(loaded.filter((event) => layers.get(event.layerId)?.kind === HOLIDAYS)));
        // The days the grid shows (FullCalendar's end is the day after the last one).
        // An event drawn as "תחילת"/"סיום" is also in the week column of every week it runs in, so
        // every event that runs on any day of the grid is on screen.
        const from = toIsoDate(start);
        const to = toIsoDate(end);
        // The week view draws a long training as one bar across its days, the month as "תחילת"/"סיום"
        // with the training in the week column. Both drawings are made, the other one hidden
        // (display 'none'), and the switch shows the right one at once (see showLongForm).
        const inWeek = weekMode.current;
        // The stays as read-only events of the pseudo-category "תעסוקה" (stayEvents.ts), after the filters.
        const staysShown = stayEvents(stays, [...units.values()], spaces, filters, from, addDays(to, -1));
        const events: CalendarEvent[] = [...loaded, ...staysShown];
        // The legend: the events' מסגרות, layers and categories - a stay adds "תעסוקה" only (its colour is not its מסגרת's).
        const shown = onScreen(loaded, from, addDays(to, -1));
        if (staysShown.length) shown.categories.add(OCCUPANCY_CATEGORY_ID);
        lastOnScreen.current = shown;
        onScreenChange(printedOnScreen(shown, printingRef.current));

        const columnItems: ColumnItem[] = [];
        const inputs = events.flatMap((event) => {
          const stay = isStayEvent(event);
          const category = stay ? occupancy : categories.get(event.categoryId);
          const layer = layers.get(event.layerId);
          if (layer?.kind === HOLIDAYS) return holidayTint(event, safeColor(layer.color), today, from, to);
          // An event of any other layer looks like any event: in its layer's colour where the others
          // have their unit's, and in its category's when coloured by category. A stay: always in
          // the one colour of "תעסוקה".
          const color = safeColor(
            stay ? occupancy.color : colorBy === 'category' ? category?.color : layer ? layer.color : units.get(event.unitId)?.color,
          );
          // A stay is never dragged nor stretched (it is changed in the occupancy graph, in a draft).
          const editable = !stay && canEditEvent(event);
          if (!drawnAsEdges(event, category)) return [toInput(event, color, today, editable, struck, units)];
          columnItems.push({ startDate: event.startDate, endDate: event.endDate, title: event.title, source: event, color, classNames: stateClasses(event, event.endDate, today, struck, units) });
          // Both drawings, the one of the other view hidden: switching shows the right one at once.
          const bar: EventInput = {
            ...toInput(event, color, today, editable, struck, units),
            display: longFormDisplay('bar', inWeek),
            extendedProps: { source: event, rank: 1, longForm: 'bar' },
          };
          return [bar, ...edgeInputs(event, color, today, struck, units, inWeek)];
        })
          // A stay is hidden on paper: when loaded while printing, it starts hidden (see stayDisplay).
          .map((input) =>
            isStayEvent(input.extendedProps?.source)
              ? { ...input, display: stayDisplay(input.extendedProps?.longForm, inWeek, printingRef.current) }
              : input,
          );
        setColumnItems(columnItems);
        // A day with an event of a "colours the day" category (a holiday) is tinted in its colour.
        // These tints and the blocked dates are drawn one piece per day, as the holidays (dayTint.ts).
        const tintedDays = events.flatMap((event): EventInput[] => {
          const category = categories.get(event.categoryId);
          if (!category?.colorsDay) return [];
          return dayPieces(`${event.id}:tint`, event.startDate, event.endDate, from, to).map((piece) => ({
            ...piece,
            allDay: true,
            display: 'background',
            backgroundColor: safeColor(category.color),
            classNames: ['tinted-day'],
          }));
        });
        const blockedDays = blockers.current.flatMap((event): EventInput[] =>
          dayPieces(`${event.id}:blocked`, event.startDate, event.endDate, from, to).map((piece) => ({
            ...piece,
            allDay: true,
            display: 'background',
            classNames: ['blocked-days'],
          })),
        );
        return [...inputs, ...tintedDays, ...blockedDays];
      } catch (error) {
        onError(message(error, 'טעינת המופעים נכשלה'));
        lastOnScreen.current = NOTHING_ON_SCREEN;
        onScreenChange(NOTHING_ON_SCREEN);
        setColumnItems([]);
        return [];
      }
    },
    // refreshKey is not read, but a new function makes FullCalendar fetch again.
    [units, categories, layers, statuses, colorBy, filters, user, canEditEvent, refreshKey, onError, onScreenChange],
  );

  const drawItem: DrawItem = (item) => {
    const { source } = item;
    return (
      <div key={source.id} className="fc-daygrid-event-harness">
        <a
          className={['fc-event', 'fc-event-start', 'fc-event-end', 'fc-daygrid-event', 'fc-daygrid-block-event', 'fc-h-event', ...item.classNames].join(' ')}
          style={{ backgroundColor: item.color, borderColor: item.color }}
          tabIndex={0}
          role="button"
          onClick={() => onSelect(source)}
          onKeyDown={(e) => e.key === 'Enter' && onSelect(source)}
          onMouseEnter={(e) => showCard(source, e.currentTarget)}
          onMouseLeave={(e) => hoverCard.hide(e.currentTarget)}
        >
          <div className="fc-event-main" style={{ color: textColorOn(item.color) }}>
            <BarContent title={source.title} color={item.color} marks={item.classNames} icon={eventIcon(source, { units, layers })} />
          </div>
        </a>
      </div>
    );
  };
  // The week view's column shows the number only (its trainings are bars across the days).
  // On paper without the stays (never printed, see stayDisplay).
  const itemsOf = (sunday: string) => (week ? [] : weekItems(columnItems, sunday, (item) => !(printing && isStayEvent(item.source))));

  // The week's days beside its title, smaller (styles.css, .is-week .fc-toolbar-title::after).
  const weekStyle = week ? { ['--week-range' as string]: JSON.stringify(weekTitle(week).range) } : undefined;
  return (
    <div ref={wrapper} className={week ? 'month-view is-week' : 'month-view'} style={weekStyle}>
    <FullCalendar
      ref={calendar}
      plugins={[dayGridPlugin, interactionPlugin]}
      initialView={week ? WEEK_VIEW : MONTH_VIEW}
      initialDate={week ?? `${initialMonth}-01`}
      datesSet={({ view }) => {
        const first = toIsoDate(view.currentStart);
        if (view.type === WEEK_VIEW) {
          // The arrows and "היום" move by a week; the other views keep the month of its Sunday.
          onWeekChange(first);
          onMonthChange(monthOfWeek(first));
        } else onMonthChange(first.slice(0, 7));
        setSundays(weekStarts(toIsoDate(view.activeStart), toIsoDate(view.activeEnd)));
        closeBoxes();
      }}
      // "חודש | שבוע" beside the arrows and "היום" (SharePoint version). The buttons carry the views'
      // own names, so the one on screen is shown pressed. From the month: the week of today in
      // today's month, else the week of the month's 1st; back: the month of the week's Sunday.
      customButtons={{
        [MONTH_VIEW]: { text: 'חודש', click: () => onWeekChange(null) },
        [WEEK_VIEW]: { text: 'שבוע', click: () => !week && onWeekChange(weekOfMonth(initialMonth)) },
        // The full-screen mode, the month only (fullScreen.ts).
        fullScreen: { text: '⛶ מסך מלא', hint: 'הלוח על כל המסך. מעבר בין חודשים בחיצים ← →, יציאה ב־Esc', click: () => onFullScreenChange?.(true) },
      }}
      views={{
        [WEEK_VIEW]: {
          // "שבוע 49"; its days are written beside it (weekStyle above).
          titleFormat: ({ start }) => weekTitle(isoOfParts(start.year, start.month + 1, start.day)).name,
          // The day's name and date; today's head is tinted (styles.css).
          dayHeaderContent: ({ date }) => `${dayName(toIsoDate(date))} ${dayDate(toIsoDate(date))}`,
        },
      }}
      locale={heLocale}
      direction="rtl"
      firstDay={0}
      // On screen the month fills the window's height, and its weeks share it equally and never
      // grow: what does not fit in a day goes to "+N נוספים". On paper the weeks grow to hold all.
      height={printing ? 'auto' : '100%'}
      // The day's number, and the name of a holiday on that day centred beside it. In the day's "+N"
      // box (which has no day number) the holiday's name, shown only when the box covers the cell's
      // top (opened upwards, see placeOver).
      dayCellContent={({ date, dayNumberText }) => {
        const day = toIsoDate(date);
        const names = holidays.get(day) ?? [];
        const holidayButton = (holiday: CalendarEvent) => (
          <button
            key={holiday.id}
            type="button"
            className={holiday.endDate < toIsoDate(new Date()) ? 'is-past' : undefined}
            onClick={() => onSelect(holiday)}
            onMouseEnter={(e) => showCard(holiday, e.currentTarget)}
            onMouseLeave={(e) => hoverCard.hide(e.currentTarget)}
          >
            <EventIcon src={eventIcon(holiday, { units, layers })} />
            {holiday.title}
          </button>
        );
        // The week has no day numbers (its heads carry the dates): the holiday's name alone.
        // Decided by the `week` prop, not the view FullCalendar passes (still the month's on the first
        // drawing right after the switch).
        // An empty span, not null: null would let FullCalendar write the day's number.
        if (week) return names.length > 0 ? <span className="day-holiday">{names.map(holidayButton)}</span> : <span />;
        if (!dayNumberText) return names.length > 0 ? <span className="box-holiday">{names.map(holidayButton)}</span> : null;
        return (
          <>
            {names.length > 0 && <span className="day-holiday">{names.map(holidayButton)}</span>}
            {dayNumberText}
          </>
        );
      }}
      headerToolbar={{
        start: FILE_ONLY ? `prev,next today ${MONTH_VIEW},${WEEK_VIEW}` : 'prev,next today',
        center: 'title',
        end: FILE_ONLY && !week && onFullScreenChange ? 'fullScreen' : '',
      }}
      // The week shows every event of its days: crowded, it scrolls under its fixed day heads.
      dayMaxEvents={week ? false : dayMaxEventsFor(printing)}
      // "+N" opens the day's own box (see the "+N" box above), with only what did not fit.
      moreLinkClick={({ date, hiddenSegs, jsEvent }) => {
        closeDayBox();
        setOpenWeek(null);
        const focus = reopenFocus.current ?? (jsEvent.type === 'keydown' ? 'first' : null);
        opening.current = { day: toIsoDate(date), hidden: new Set(hiddenSegs.map((seg) => seg.event.id)), focus };
        return 'popover';
      }}
      // Read by the "+N" box, to leave out the bars already shown in the day.
      eventDidMount={({ event, el }) => {
        el.dataset.eventId = event.id;
      }}
      // Holidays first (rank 0), then as FullCalendar orders by default.
      eventOrder={['rank', 'start', '-duration', 'allDay', 'title']}
      fixedWeekCount={false}
      // Hours are shown in the event card only; the grid stays uncluttered.
      displayEventTime={false}
      // Every event is a filled bar, whether or not it has hours.
      eventDisplay="block"
      events={loadEvents}
      // The icon and marks, then the name ("תחילת …"/"סיום …" included).
      eventContent={({ event }) => {
        if (event.display === 'background') return true;
        const source: CalendarEvent | undefined = event.extendedProps.source;
        return (
          <BarContent
            title={event.title}
            color={event.backgroundColor}
            marks={event.classNames}
            icon={source ? eventIcon(source, { units, layers }) : ''}
            // In the week, an event's hours before its name.
            hours={week && source ? barHours(source) : ''}
          />
        );
      }}
      eventClick={({ event, el }) => {
        if (el.closest('.fc-more-popover')) clickedInBox.current = event.id;
        onSelect(event.extendedProps.source);
      }}
      // The hover card, also for the events in the "+N" box.
      eventMouseEnter={({ event, el }) => {
        if (event.display !== 'background' && event.extendedProps.source) showCard(event.extendedProps.source, el);
      }}
      eventMouseLeave={({ el }) => hoverCard.hide(el)}
      selectable={canCreate}
      select={({ start, end, view }) => {
        view.calendar.unselect();
        const first = toIsoDate(start);
        const last = addDays(toIsoDate(end), -1);
        const inDates = blockers.current.filter((event) => event.startDate <= last && event.endDate >= first);
        // A block from a layer is named first, as the save names it (its request goes to an administrator).
        const blocker = inDates.find((event) => event.layerId) ?? inDates[0];
        if (blocker) {
          // Worded as the save words it (a deleted owner: "מסגרת שנמחקה" / "שכבה שנמחקה").
          const place = blockerPlace({ units: [...units.values()], layers: [...layers.values()] }, blocker);
          return onCreate(first, last, `התאריכים חסומים להוספת מופעים בגלל "${blocker.title}" (${place}).`);
        }
        onCreate(first, last);
      }}
      eventDrop={({ event, revert }) => {
        const source: CalendarEvent = event.extendedProps.source;
        const days = Math.round(
          (Date.parse(event.startStr.slice(0, 10)) - Date.parse(source.startDate)) / DAY_MS,
        );
        onMove(source, addDays(source.startDate, days), addDays(source.endDate, days)).catch(revert);
      }}
      eventResize={({ event, endDelta, revert }) => {
        const source: CalendarEvent = event.extendedProps.source;
        onMove(source, source.startDate, addDays(source.endDate, endDelta.days)).catch(revert);
      }}
    />
    {/* The week column: Outlook-style week numbers (Israeli settings) - weeks run Sunday to Saturday and week 1 holds January 1. */}
    {sundays.map((sunday) =>
      createPortal(
        <WeekCell
          number={weekNumberOfRow(sunday)}
          items={itemsOf(sunday)}
          printing={printing}
          open={openWeek?.sunday === sunday}
          draw={drawItem}
          onMore={(fit, byKeyboard) => {
            closeDayBox();
            setOpenWeek({ sunday, fit, byKeyboard });
          }}
        />,
        cellFor(sunday),
        sunday,
      ),
    )}
    {openWeek && (
      // Drawn like the days' "+N" box, with only the items that did not fit (placed by placeOver).
      <div className="fc fc-theme-standard fc-direction-rtl week-popover-layer">
        <div ref={weekBox} className="fc-popover more-box week-popover">
          <div className="fc-popover-body">{itemsOf(openWeek.sunday).slice(openWeek.fit).map(drawItem)}</div>
          <div className="more-foot">
            <LessButton onClick={() => closeWeek(openWeek.sunday, true)} />
          </div>
        </div>
      </div>
    )}
    {dayBox &&
      createPortal(
        <LessButton
          onClick={() => {
            returnFocus.current = dayBox.day;
            closeDayBox();
          }}
        />,
        dayBox.foot,
      )}
    {hoverCard.card}
    </div>
  );
}
