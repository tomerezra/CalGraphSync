// SharePoint version, "תעסוקה": the occupancy graph inside "גרף שנתי" (the switch "מופעים | תעסוקה").
// One row per space, a year at a time; the bars are the stays of the plan chosen - the approved plan
// (read only for everyone) or a draft (logged-in users only). In a draft the user may edit, the
// stays are changed by gestures: "+" for a new stay, dragging the border between two bars (a
// handover), an end of a bar, or a bar to another row; each drag ends in a confirm line. What may be
// saved is checked by stayChangeProblem (occupancyRules.ts), the same check the site makes on saving.
import type React from 'react';
import { type ReactNode, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  approveDraftPlan, copyIntoDraft, createStay, deleteStay, fetchOccupancyColumns, fetchSpaces, fetchStays, handOverStays, type OccupancyColumn,
  resetDraftPlan, updateStay,
} from './api';
import { topUnitOf } from './audience';
import { safeColor, textColorOn } from './colors';
import { confirmClose } from './closing';
import { DateField } from './DateField';
import { addDays, israelIsoDate, shiftMonth, showDateRange } from './dates';
import { currentMonth } from './filters';
import { message } from './helpers';
import { Modal } from './Modal';
import { DELETED_UNIT } from './orphans';
import { classificationAllows } from './locationRules';
import {
  APPROVED, clashText, compareToApproved, copiedReadOnly, DRAFT_LETTER, DRAFTS, draftOwner, durationChoices, type DurationKind, END_BEFORE_START, freeUnits,
  type Hole, holes, idsOnce, isDraft, mayEditPlan, mergePlan, NO_DRAFT_OWNER, sameDraft, nextStay, occupancyColorsOf, planMarks, planName, POSH_COLORS, POSH_LABEL, POSH_TEXT,
  type PoshLight, poshLightsOf, quotedSpace, placeableUnits, placementProblem, shortDate,
  spaceNameOf, STARTS_BEFORE_TODAY, stayChangeProblem, stayUnitName, timeProblem,
} from './occupancyRules';
import {
  applyGesture, approveBlock, approveNotes, borderDate, boundaryAt, changeItems, compareSummary, compareView, copiedNote, copiedSources, dayAt, dayNumber, daysOf, daysText,
  type DraftAsk, draftAskText, draftDoneText, draftTools, editChanged, editProblem, editUnits, endDate, type Gesture, holeKey, holesText, mergeDoneText, mergeWindowText,
  movePlacement, newStayAnchor, newStayChosen, newStayStart, pastYearProblem, planLabel, planUpdated, type PlusSpot, plusSpots, rowStays, savedElsewhereText, skipReason,
  spanOf, stackedMarks, startDate, stayRange, staysCount, yearPeriod,
} from './occupancyGraph';
import { periodWeeks, weekLabel } from './timelineRows';
import { ADMIN, type Draft, type Plan, type SiteSettings, type Space, type Stay, type Unit, type User } from './types';
import { Chevron } from './YearTimeline';

export type GraphMode = 'events' | 'occupancy';

/** The switch "מופעים | תעסוקה" of the yearly graph, before its arrows. */
export function GraphModeSwitch({ mode, onChange }: { mode: GraphMode; onChange: (mode: GraphMode) => void }) {
  return (
    <div className="segmented mode-seg" role="group" aria-label="מה מוצג בגרף">
      <button type="button" aria-pressed={mode === 'events'} onClick={() => onChange('events')}>מופעים</button>
      <button type="button" aria-pressed={mode === 'occupancy'} onClick={() => onChange('occupancy')}>תעסוקה</button>
    </div>
  );
}

/** "הצגת חגים" is on unless this user turned it off in this browser. */
const holidaysKey = (userId: string | undefined) => `occupancy-holidays:${userId ?? 'guest'}`;
function readShowHolidays(userId: string | undefined) {
  try {
    return localStorage.getItem(holidaysKey(userId)) !== '0';
  } catch {
    return true;
  }
}

/** "רגיל | פו״ש": "רגיל" unless this user chose "פו״ש" in this browser (kept as "הצגת חגים" is). */
const poshKey = (userId: string | undefined) => `occupancy-posh:${userId ?? 'guest'}`;
function readPosh(userId: string | undefined) {
  try {
    return localStorage.getItem(poshKey(userId)) === '1';
  } catch {
    return false;
  }
}

/** The three lights of "פו״ש", in the order of the legend. */
const POSH_LIGHTS: PoshLight[] = ['green', 'orange', 'red'];

const MONTH_NAME = new Intl.DateTimeFormat('he-IL', { month: 'long', timeZone: 'UTC' });
const EMPTY_COLUMNS = { holidays: [] as OccupancyColumn[], marked: [] as OccupancyColumn[] };

type Bubble =
  | { kind: 'details'; stayId: string; asking: boolean }
  | {
    kind: 'new'; spaceId: string; prevId: string | null;
    /**
     * The day the bubble stands at, fixed when it opens (the "+" pressed): choosing a date or a length
     * does not move it. `opened` tells one opening from the next (see placeBubble).
     */
    anchor: string; opened: number;
    /** The first day: the day after the previous stay, or picked ('' until then; `pickFrom` - the earliest offered). */
    start: string; pickFrom: string | null;
    unitId: string; length: DurationKind | 'other' | ''; end: string;
  }
  | { kind: 'confirm'; gesture: Gesture }
  /** "עריכה" in a stay's details: its מסגרת and days as chosen so far. */
  | { kind: 'edit'; stayId: string; unitId: string; start: string; end: string }
  | { kind: 'blocked'; text: string; spaceId: string; start: string; end: string };

interface Drag {
  kind: 'border' | 'end' | 'start' | 'move';
  stayId: string;
  secondId?: string;
  track: DOMRect;
  x0: number;
  y0: number;
  moved: boolean;
  gesture: Gesture | null;
  problem: string;
  /** The problem is that a stay would start after the year on screen: letting go shows "אי אפשר". */
  pastYear: boolean;
}

interface Tip {
  x: number;
  y: number;
  content: ReactNode;
  bad?: boolean;
}

interface Props {
  /** The מסגרות as this viewer sees their colours (the stripe of a row is its top מסגרת's site colour). */
  units: Unit[];
  settings: SiteSettings;
  user: User | null;
  /** The month the graph is anchored on (YYYY-MM): its year is shown. */
  month: string;
  onMonthChange: (month: string) => void;
  refreshKey: number;
  /** The switch "מופעים | תעסוקה", shown first in the toolbar. */
  modeSwitch: ReactNode;
  /**
   * "פתח בתעסוקה" in a stay's details in the calendar: the graph shows the approved plan and opens
   * that stay's details, flashing it (`key` changes with every press).
   */
  focus?: { stayId: string; key: number } | null;
  onError: (message: string | null) => void;
  /** A draft was approved: the calendar and "שינויים אחרונים" are to be loaded again. */
  onChanged?: () => void;
}

/** The chip of a line in the approve window's list of changes. */
const CHANGE_CHIP = { add: 'חדש', chg: 'שונה', del: 'נמחק' } as const;

export function OccupancyGraph({ units, settings, user, month, onMonthChange, refreshKey, modeSwitch, focus = null, onError, onChanged }: Props) {
  const year = Number(month.slice(0, 4));
  const { from, to, totalDays } = useMemo(() => yearPeriod(year), [year]);
  const today = israelIsoDate(Date.now());
  const who = useMemo(() => (user ? { role: user.role, unitId: user.unitId } : null), [user]);
  const admin = user?.role === ADMIN;

  const [spaces, setSpaces] = useState<Space[]>([]);
  const [stays, setStays] = useState<Stay[]>([]);
  const [columns, setColumns] = useState(EMPTY_COLUMNS);
  const [plan, setPlan] = useState<Plan>(APPROVED);
  const [reloadKey, setReloadKey] = useState(0);
  // The draft row: each draft remembers its own "השוואה למאושרת"; a whole-draft action waiting for
  // its confirm line, or the approve window; what the last action said.
  const [compare, setCompare] = useState<Partial<Record<Draft, boolean>>>({});
  const [ask, setAsk] = useState<DraftAsk | null>(null);
  const [approveOpen, setApproveOpen] = useState(false);
  const [planError, setPlanError] = useState<string | null>(null);
  const [done, setDone] = useState<{ plan: Plan; text: string } | null>(null);
  const [holeFlash, setHoleFlash] = useState<string | null>(null);
  /** The copy window of another draft's part (see mergeWindow); `all` - the whole list of copies shown. */
  const [mergeOpen, setMergeOpen] = useState<{ from: Draft; all: boolean } | null>(null);
  /** Another plan on screen: what was asked or said about the previous one goes. */
  const choosePlan = (next: Plan) => {
    setPlan(next);
    setAsk(null);
    setApproveOpen(false);
    setMergeOpen(null);
    setPlanError(null);
    setDone(null);
  };
  // A visitor sees the approved plan only.
  useEffect(() => {
    if (!user && plan !== APPROVED) setPlan(APPROVED);
  }, [user, plan]);

  useEffect(() => {
    let cancelled = false;
    Promise.all([fetchSpaces(), fetchStays()]).then(
      ([loadedSpaces, loadedStays]) => {
        if (cancelled) return;
        setSpaces(loadedSpaces);
        setStays(loadedStays);
        onError(null);
      },
      (error) => !cancelled && onError(message(error, 'טעינת התעסוקה נכשלה')),
    );
    return () => {
      cancelled = true;
    };
  }, [refreshKey, reloadKey, user?.id, onError]);

  useEffect(() => {
    let cancelled = false;
    fetchOccupancyColumns(from, to).then((loaded) => !cancelled && setColumns(loaded), () => !cancelled && setColumns(EMPTY_COLUMNS));
    return () => {
      cancelled = true;
    };
  }, [from, to, refreshKey]);

  const [showHolidays, setShowHolidays] = useState(() => readShowHolidays(user?.id));
  useEffect(() => setShowHolidays(readShowHolidays(user?.id)), [user?.id]);
  const [posh, setPosh] = useState(() => readPosh(user?.id));
  useEffect(() => setPosh(readPosh(user?.id)), [user?.id]);
  function choosePosh(next: boolean) {
    setPosh(next);
    try {
      localStorage.setItem(poshKey(user?.id), next ? '1' : '0');
    } catch {
      // A convenience of this browser only.
    }
  }

  function flipHolidays() {
    const next = !showHolidays;
    setShowHolidays(next);
    try {
      localStorage.setItem(holidaysKey(user?.id), next ? '1' : '0');
    } catch {
      // A convenience of this browser only.
    }
  }

  const rules = useMemo(() => ({ units, spaces, settings }), [units, spaces, settings]);
  const editable = mayEditPlan(who, units, settings, plan);
  const placeable = useMemo(() => placeableUnits(who, units, settings, plan), [who, units, settings, plan]);
  const planStays = useMemo(() => stays.filter((stay) => stay.plan === plan), [stays, plan]);
  const unitName = (stay: Pick<Stay, 'unitId' | 'unitName'>) => stayUnitName(stay, units);
  const spaceName = (spaceId: string) => spaceNameOf(spaces, spaceId);
  // The colour of each מסגרת, worked out once per list of מסגרות (not on every drawing).
  const colorTable = useMemo(() => {
    const colorsOf = occupancyColorsOf(units);
    const known = new Map<string, string>();
    return (unitId: string) => {
      let color = known.get(unitId);
      if (color === undefined) {
        color = safeColor(colorsOf(unitId));
        known.set(unitId, color);
      }
      return color;
    };
  }, [units]);
  const colorOf = colorTable;
  // "פו״ש": the light of a stay by the space's responsible מסגרת and the placed one.
  const lightOf = useMemo(() => poshLightsOf(units), [units]);
  const spaceLight = (stay: Pick<Stay, 'spaceId' | 'unitId'>) => lightOf(spaceById.get(stay.spaceId)?.unitId ?? '', stay.unitId);

  // ---------- what may be changed ----------

  const spaceById = useMemo(() => {
    const byId = new Map<string, Space>();
    for (const space of spaces) if (!byId.has(space.id)) byId.set(space.id, space);
    return byId;
  }, [spaces]);
  const spaceOf = (stay: Stay) => spaceById.get(stay.spaceId);
  /** Whether the user may change a stay at all (its plan, its מסגרת, an active space; the past - an administrator). */
  const mayChange = (stay: Stay) =>
    editable && !copiedReadOnly(stay, who) && !!spaceOf(stay)?.active && placementProblem(who, rules, stay, stay) === '' && (admin || stay.end >= today);
  // The answer for each stay of the plan, worked out once per change of the data or the user (not on every drawing).
  const changeable = useMemo(
    () => new Map(planStays.map((stay) => [stay, mayChange(stay)] as const)),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [planStays, editable, spaceById, who, rules, admin, today],
  );
  const canChange = (stay: Stay) => changeable.get(stay) ?? mayChange(stay);
  const canAddIn = (space: Space) => editable && space.active && [...placeable].some((id) => classificationAllows(space, id, units));

  /** Why a gesture cannot be saved, or "" (the same rules as the site's save, see stayChangeProblem). */
  function gestureProblem(gesture: Gesture) {
    const changes = applyGesture(planStays, gesture);
    if (!changes.length) return 'השיבוץ לא נמצא';
    if (gesture.type === 'border') {
      const [first, second] = changes.map((change) => change.before);
      if (gesture.date <= first.start || gesture.date > second.end) {
        return `יום ההחלפה צריך להיות בין ${shortDate(addDays(first.start, 1))} ל־${shortDate(second.end)}.`;
      }
    }
    if (changes.some(({ after }) => after.end < after.start)) return END_BEFORE_START;
    return stayChangeProblem(who, rules, stays, changes, today);
  }

  // ---------- the bubble, the drag, the hover card ----------

  const [bubble, setBubbleState] = useState<Bubble | null>(null);
  const [bubbleError, setBubbleError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const setBubble = (next: Bubble | null) => {
    setBubbleState(next);
    setBubbleError(null);
  };
  useEffect(() => setBubble(null), [plan, year]);
  const [drag, setDrag] = useState<Drag | null>(null);
  const dragRef = useRef<Drag | null>(null);
  const suppressClick = useRef(false);
  // The hover card is drawn by GraphTip alone: showing or moving it does not draw the graph again.
  // Mouse moves over a bar are gathered to one update per frame.
  const tipControl = useRef<((tip: Tip | null) => void) | null>(null);
  const hoverFrame = useRef(0);
  const hoverNext = useRef<Tip | null>(null);
  const setTip = (next: Tip | null) => {
    if (hoverFrame.current) cancelAnimationFrame(hoverFrame.current);
    hoverFrame.current = 0;
    hoverNext.current = null;
    tipControl.current?.(next);
  };
  const [flash, setFlash] = useState<string | null>(null);
  useEffect(() => {
    if (!flash) return;
    const timer = setTimeout(() => setFlash(null), 2800);
    return () => clearTimeout(timer);
  }, [flash]);

  const rootRef = useRef<HTMLDivElement>(null);
  const bubbleRef = useRef<HTMLDivElement>(null);

  // "פתח בתעסוקה" (see `focus`): the approved plan, then - once the stays are loaded - the stay's
  // details and its flash, scrolled into view. Each press once.
  const focusDone = useRef<number | null>(null);
  useEffect(() => {
    if (focus && focusDone.current !== focus.key) setPlan(APPROVED);
  }, [focus]);
  useEffect(() => {
    if (!focus || focusDone.current === focus.key || plan !== APPROVED) return;
    const stay = stays.find((one) => one.id === focus.stayId && one.plan === APPROVED);
    if (!stay) return;
    focusDone.current = focus.key;
    setFlash(stay.id);
    setBubble({ kind: 'details', stayId: stay.id, asking: false });
    requestAnimationFrame(() =>
      rootRef.current?.querySelector(`[data-stay="${CSS.escape(stay.id)}"]`)?.scrollIntoView({ block: 'center', inline: 'center' }));
  }, [focus, stays, plan]);

  // What the graph shows: the stays, or the change being dragged or waiting for "אישור".
  const shownGesture = drag?.moved ? drag.gesture : bubble?.kind === 'confirm' ? bubble.gesture : null;
  // A drag that would start a stay after the year on screen leaves the stays drawn where they are, in
  // their normal look (they return there); instead, the row it cannot be done in is tinted red (noRoomSpace).
  const pastYearDrag = !!(drag?.moved && drag.pastYear);
  const preview = shownGesture && !pastYearDrag ? applyGesture(planStays, shownGesture) : [];
  const previewBad = shownGesture ? (drag?.moved ? !!drag.problem : !!gestureProblem(shownGesture)) : false;
  const shownStays = planStays.map((stay) => preview.find((change) => change.before.id === stay.id)?.after ?? stay);
  const previewIds = new Set(preview.map((change) => change.before.id));

  /** Why a drag may not be kept since a stay would start after the year on screen (drags only). */
  const yearProblem = (gesture: Gesture) => pastYearProblem(planStays, gesture, to, spaceName);

  // The window listeners of a drag read the latest of everything through this - the drag's line too,
  // so it names the spaces and מסגרות as loaded now, not as on the first drawing.
  const live = useRef({ planStays, from, totalDays, gestureProblem, yearProblem, dragTip, plan, stays });
  live.current = { planStays, from, totalDays, gestureProblem, yearProblem, dragTip, plan, stays };

  const stayIndex = useMemo(() => {
    const byId = new Map<string, Stay>();
    for (const stay of planStays) if (!byId.has(stay.id)) byId.set(stay.id, stay);
    return byId;
  }, [planStays]);
  const stayById = (id: string) => stayIndex.get(id);
  // The row tinted red while a drag would start a stay after the year: the row a bar is moved to,
  // or the stay's own row for a border or a start.
  const noRoomSpace = pastYearDrag && drag?.gesture
    ? drag.gesture.type === 'move' ? drag.gesture.spaceId : stayById(drag.stayId)?.spaceId
    : undefined;

  function dragTip(current: Drag): ReactNode {
    if (current.problem) return current.problem;
    const gesture = current.gesture;
    if (!gesture) return 'גררו לשורה אחרת';
    const [first, second] = applyGesture(live.current.planStays, gesture).map((change) => change.after);
    if (gesture.type === 'border') {
      return <><b>החלפה</b>{unitName(first)} עד {shortDate(first.end)} · {unitName(second)} מ־{shortDate(second.start)}</>;
    }
    if (gesture.type === 'end') return `${unitName(first)} עד ${shortDate(first.end)} · ${daysText(daysOf(first))}`;
    if (gesture.type === 'start') return `${unitName(first)} מ־${shortDate(first.start)} · ${daysText(daysOf(first))}`;
    return `העברה ל${quotedSpace(spaceName(gesture.spaceId))} · ${shortDate(gesture.start)}–${shortDate(gesture.end)} · ${gesture.fitted ? 'ממלא את הרווח' : 'אחרי השיבוץ האחרון'}`;
  }

  function startDrag(e: React.PointerEvent, kind: Drag['kind'], stay: Stay, second?: Stay) {
    if (e.button !== 0) return;
    const track = (e.currentTarget as HTMLElement).closest('.yt-track');
    if (!track) return;
    dragRef.current = { kind, stayId: stay.id, secondId: second?.id, track: track.getBoundingClientRect(), x0: e.clientX, y0: e.clientY, moved: false, gesture: null, problem: '', pastYear: false };
    dragPointer.current = null;
    if (kind !== 'move') e.preventDefault();
  }

  // A drag follows the pointer once per frame (the last place it reached); letting go first catches up.
  const dragPointer = useRef<{ x: number; y: number } | null>(null);
  const dragFrame = useRef(0);

  useEffect(() => {
    function move(e: PointerEvent) {
      const current = dragRef.current;
      if (!current) return;
      if (!current.moved && Math.abs(e.clientX - current.x0) + Math.abs(e.clientY - current.y0) < 5) return;
      current.moved = true;
      dragPointer.current = { x: e.clientX, y: e.clientY };
      if (!dragFrame.current) {
        dragFrame.current = requestAnimationFrame(() => {
          dragFrame.current = 0;
          follow();
        });
      }
    }
    function follow() {
      const current = dragRef.current;
      const e = dragPointer.current && { clientX: dragPointer.current.x, clientY: dragPointer.current.y };
      if (!current || !e) return;
      const { planStays: list, from: first, totalDays: total, gestureProblem: check, yearProblem: pastYear, dragTip: tipOf } = live.current;
      const stay = list.find((candidate) => candidate.id === current.stayId);
      if (!stay) return;
      const row = list.filter((candidate) => candidate.spaceId === stay.spaceId).sort((a, b) => a.start.localeCompare(b.start));
      const boundary = boundaryAt(current.track, e.clientX, first, total);
      let gesture: Gesture | null = null;
      if (current.kind === 'border') {
        const second = list.find((candidate) => candidate.id === current.secondId);
        if (second) gesture = { type: 'border', first: stay.id, second: second.id, date: borderDate(stay, second, boundary) };
      } else if (current.kind === 'end') {
        gesture = { type: 'end', id: stay.id, end: endDate(stay, row, boundary) };
      } else if (current.kind === 'start') {
        gesture = { type: 'start', id: stay.id, start: startDate(stay, row, boundary) };
      } else {
        const rows = [...(rootRef.current?.querySelectorAll<HTMLElement>('.occ-row') ?? [])];
        const target = rows.find((element) => {
          const rect = element.getBoundingClientRect();
          return e.clientY >= rect.top && e.clientY < rect.bottom;
        });
        const spaceId = target?.dataset.space;
        if (spaceId && spaceId !== stay.spaceId) {
          const targetTrack = target!.querySelector('.yt-track')!.getBoundingClientRect();
          const targetRow = list.filter((candidate) => candidate.spaceId === spaceId).sort((a, b) => a.start.localeCompare(b.start));
          gesture = { type: 'move', id: stay.id, spaceId, ...movePlacement(stay, targetRow, dayAt(targetTrack, e.clientX, first, total)) };
        }
      }
      current.gesture = gesture;
      const problem = gesture ? check(gesture) : '';
      const yearText = gesture && !problem ? pastYear(gesture) : '';
      current.problem = problem || yearText;
      current.pastYear = !!yearText;
      setDrag({ ...current });
      setTip({ x: e.clientX, y: e.clientY, content: tipOf(current), bad: !!current.problem });
    }
    function up() {
      if (dragFrame.current) {
        cancelAnimationFrame(dragFrame.current);
        dragFrame.current = 0;
        follow();
      }
      const current = dragRef.current;
      dragRef.current = null;
      if (!current) return;
      setDrag(null);
      setTip(null);
      const stay = live.current.planStays.find((candidate) => candidate.id === current.stayId);
      if (!stay) return;
      if (!current.moved) {
        // A click on a border or an end: its date can be typed.
        if (current.kind === 'border' && current.secondId) {
          const second = live.current.planStays.find((candidate) => candidate.id === current.secondId);
          if (second) setBubble({ kind: 'confirm', gesture: { type: 'border', first: stay.id, second: second.id, date: second.start } });
        } else if (current.kind === 'end') setBubble({ kind: 'confirm', gesture: { type: 'end', id: stay.id, end: stay.end } });
        else if (current.kind === 'start') setBubble({ kind: 'confirm', gesture: { type: 'start', id: stay.id, start: stay.start } });
        // A plain click on a bar opens its details (onClick).
        return;
      }
      // The click that ends a drag opens nothing.
      suppressClick.current = true;
      setTimeout(() => {
        suppressClick.current = false;
      }, 0);
      if (!current.gesture) return;
      if (current.pastYear) {
        // A drag that would start a stay after the year (a move, a border or a start): the bubble
        // stands at the stay's own place, where it stays.
        setBubble({ kind: 'blocked', text: current.problem, spaceId: stay.spaceId, start: stay.start, end: stay.end });
        return;
      }
      if (current.kind === 'move' && current.problem) {
        const g = current.gesture as Extract<Gesture, { type: 'move' }>;
        setBubble({ kind: 'blocked', text: current.problem, spaceId: g.spaceId, start: g.start, end: g.end });
        return;
      }
      setBubble({ kind: 'confirm', gesture: current.gesture });
    }
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
    return () => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      if (dragFrame.current) cancelAnimationFrame(dragFrame.current);
      if (hoverFrame.current) cancelAnimationFrame(hoverFrame.current);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // A press outside the bubble, or Escape, closes it. A new-stay bubble in which something was already
  // chosen, or an edit bubble with a change, first asks "לסגור בלי לשמור?" (as a form does); "ביטול"
  // keeps it open with its choices.
  useEffect(() => {
    if (!bubble) return;
    const editing = bubble.kind === 'edit' ? stayIndex.get(bubble.stayId) : undefined;
    const asks = (bubble.kind === 'new' && newStayChosen(bubble)) || (bubble.kind === 'edit' && !!editing && editChanged(editing, bubble));
    /** Closes the bubble, asking first when it has choices; false when the user kept it. */
    const tryClose = () => {
      let closed = false;
      confirmClose(asks, () => {
        closed = true;
        setBubble(null);
      });
      return closed;
    };
    // Caught before the page's own handlers (capture). A press that raised the question is used up by
    // it, whatever the answer: it neither starts a drag (its release lands on the question, not on the
    // page) nor opens another bubble - its click is swallowed too. A press without a question goes on
    // as before (the bubble closes and the press does what it does).
    const outside = (e: PointerEvent) => {
      if (!bubbleRef.current || bubbleRef.current.contains(e.target as Node)) return;
      if (!asks) {
        setBubble(null);
        return;
      }
      tryClose();
      e.stopPropagation();
      e.preventDefault();
      const swallow = (click: MouseEvent) => {
        click.stopPropagation();
        click.preventDefault();
      };
      document.addEventListener('click', swallow, { capture: true, once: true });
      setTimeout(() => document.removeEventListener('click', swallow, { capture: true }), 500);
    };
    const escape = (e: KeyboardEvent) => {
      if (e.key === 'Escape') tryClose();
    };
    document.addEventListener('pointerdown', outside, { capture: true });
    document.addEventListener('keydown', escape);
    return () => {
      document.removeEventListener('pointerdown', outside, { capture: true });
      document.removeEventListener('keydown', escape);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [bubble]);

  // ---------- saving ----------

  async function save(action: () => Promise<unknown>, flashId?: string, saidAfter?: string) {
    setBusy(true);
    setBubbleError(null);
    try {
      const result = await action();
      setBubble(null);
      const id = flashId ?? (result && typeof result === 'object' && 'id' in result ? String((result as Stay).id) : null);
      if (id) setFlash(id);
      if (saidAfter) setDone({ plan, text: saidAfter });
      setReloadKey((key) => key + 1);
    } catch (error) {
      setBubbleError(message(error, 'השמירה נכשלה'));
      setReloadKey((key) => key + 1);
    } finally {
      setBusy(false);
    }
  }

  function saveGesture(gesture: Gesture) {
    if (gesture.type === 'border') {
      const first = stayById(gesture.first);
      const second = stayById(gesture.second);
      if (first && second) void save(() => handOverStays(first, second, gesture.date), second.id);
      return;
    }
    const [change] = applyGesture(planStays, gesture);
    if (!change) return;
    const { after, before } = change;
    void save(() => updateStay(before.id, { spaceId: after.spaceId, start: after.start, end: after.end, version: before.version }), before.id);
  }

  /**
   * Saves the edit bubble: the stay's מסגרת and days. The graph stays in its year; a stay no longer
   * in it is said to be in its own year ("השיבוץ נשמר – הוא מופיע בשנת 2028").
   */
  function saveEdit(stay: Stay, edit: Extract<Bubble, { kind: 'edit' }>) {
    setDone(null);
    const said = savedElsewhereText(edit, from, to) || 'השיבוץ עודכן.';
    void save(() => updateStay(stay.id, { unitId: edit.unitId, start: edit.start, end: edit.end, version: stay.version }), stay.id, said);
  }

  // ---------- the whole draft: compare, "איפוס", copy, approve ----------

  const tools = draftTools(who, units, settings, plan);
  const comparison = useMemo(() => (isDraft(plan) ? compareToApproved(stays, plan) : null), [stays, plan]);
  const compareOn = isDraft(plan) && tools.compare && !!compare[plan];
  const compared = compareOn && comparison ? compareView(comparison) : null;

  /**
   * Runs a whole-draft action, sending the marks of the plans as shown (the site refuses it, "עודכנה
   * בינתיים", when one changed since). Approved: the approved plan is shown, and the calendar loaded again.
   */
  async function runPlanAction(action: DraftAsk | 'approve') {
    if (!isDraft(plan)) return;
    const draft = plan;
    setBusy(true);
    setPlanError(null);
    setDone(null);
    try {
      let changed = true;
      if (action === 'approve') ({ changed } = await approveDraftPlan(draft, planMarks(stays, [draft, APPROVED])));
      else if (action === 'reset') await resetDraftPlan(draft, planMarks(stays, [draft]));
      else ({ changed } = await copyIntoDraft(draft, APPROVED, planMarks(stays, [draft, APPROVED])));
      setAsk(null);
      setApproveOpen(false);
      // An approval that changed nothing stays on the draft, and says so.
      const approved = action === 'approve' && changed;
      if (approved) {
        setPlan(APPROVED);
        onChanged?.();
      }
      setDone({ plan: approved ? APPROVED : draft, text: draftDoneText(action, draft, changed) });
    } catch (error) {
      setPlanError(message(error, 'הפעולה נכשלה'));
    } finally {
      setBusy(false);
      setReloadKey((key) => key + 1);
    }
  }

  /** "העתק מהמאושרת" into an empty draft replaces nothing: it is made at once, without a confirm line. */
  function openAsk(next: DraftAsk) {
    setDone(null);
    setPlanError(null);
    setMergeOpen(null);
    if (next === 'copy' && !planStays.length) void runPlanAction('copy');
    else setAsk(next);
  }

  /**
   * The copy of another draft's part into this one, as the screen's data would give it (the site
   * works it out again on saving, and refuses when either draft changed since): null with no owner.
   */
  const mergePreview = useMemo(() => {
    if (!mergeOpen || !isDraft(plan) || !draftOwner(settings, units, mergeOpen.from)) return null;
    return mergePlan(stays, units, settings, mergeOpen.from, plan, idsOnce(() => `(new)${Math.random()}`), { now: '', by: '' });
  }, [mergeOpen, plan, stays, units, settings]);

  function openMerge(from: Draft) {
    setAsk(null);
    setDone(null);
    setPlanError(null);
    setMergeOpen({ from, all: false });
  }

  /** "שילוב N שיבוצים" / "העתקה N שיבוצים" in the copy window. */
  async function runMerge(from: Draft) {
    if (!isDraft(plan)) return;
    const draft = plan;
    setBusy(true);
    setPlanError(null);
    setDone(null);
    try {
      const outcome = await copyIntoDraft(draft, from, planMarks(stays, [draft, from]));
      setMergeOpen(null);
      setDone({ plan: draft, text: mergeDoneText(from, draft, outcome) });
    } catch (error) {
      setPlanError(message(error, 'ההעתקה נכשלה'));
    } finally {
      setBusy(false);
      setReloadKey((key) => key + 1);
    }
  }

  /** The copy window's "הצגה בגרף": the stay a skipped one clashes with - its year, scrolled into view and flashed. */
  const [jumpTo, setJumpTo] = useState<string | null>(null);
  function jumpToStay(stay: Stay) {
    setMergeOpen(null);
    setPlanError(null);
    if (stay.end < from || stay.start > to) onMonthChange(stay.start.slice(0, 7));
    setFlash(stay.id);
    setJumpTo(stay.id);
  }
  useEffect(() => {
    if (!jumpTo) return;
    const element = rootRef.current?.querySelector(`.occ-bar[data-stay="${CSS.escape(jumpTo)}"]`);
    if (!element) return;
    element.scrollIntoView({ block: 'center', inline: 'center' });
    setJumpTo(null);
  });

  /** The approve window's "הצגה בגרף": the year of the gap, its mark scrolled into view and flashed. */
  function jumpToHole(hole: Hole) {
    setApproveOpen(false);
    if (hole.from.slice(0, 4) !== String(year)) onMonthChange(hole.from.slice(0, 7));
    setHoleFlash(holeKey(hole));
  }
  useEffect(() => {
    if (!holeFlash) return;
    rootRef.current?.querySelector(`.gap-mark[data-hole="${CSS.escape(holeFlash)}"]`)?.scrollIntoView({ block: 'center', inline: 'center' });
    const timer = setTimeout(() => setHoleFlash(null), 2800);
    return () => clearTimeout(timer);
  }, [holeFlash, year]);

  // ---------- drawing ----------

  const percent = (days: number) => `${(days / totalDays) * 100}%`;
  const offsetOf = (date: string) => dayNumber(date) - dayNumber(from);
  const inYear = (date: string) => date >= from && date <= addDays(to, 1);
  const barStyle = (stretch: { start: string; end: string }) => {
    const span = spanOf(stretch, from, totalDays);
    return span ? { insetInlineStart: `${span.start}%`, width: `calc(${span.width}% - 2px)` } : null;
  };

  const months = Array.from({ length: 12 }, (_, index) => {
    const days = new Date(Date.UTC(year, index + 1, 0)).getUTCDate();
    return { label: MONTH_NAME.format(new Date(Date.UTC(year, index, 1))), days };
  });
  const monthLines: number[] = [];
  months.slice(0, -1).reduce((offset, cell) => {
    monthLines.push(offset + cell.days);
    return offset + cell.days;
  }, 0);
  const weeks = useMemo(() => periodWeeks(from, to), [from, to]);
  const todayOffset = offsetOf(today);
  const holidays = showHolidays ? columns.holidays : [];
  const gapsOf = useMemo(() => holes(stays, plan), [stays, plan]);
  const stacked = useMemo(() => stackedMarks(compared?.ghosts ?? [], gapsOf), [compared, gapsOf]);

  function showBarCard(e: React.MouseEvent, stay: Stay) {
    if (dragRef.current) return;
    if (!hoverFrame.current) {
      hoverFrame.current = requestAnimationFrame(() => {
        hoverFrame.current = 0;
        const next = hoverNext.current;
        hoverNext.current = null;
        if (next && !dragRef.current) tipControl.current?.(next);
      });
    }
    hoverNext.current = {
      x: e.clientX,
      y: e.clientY,
      content: (
        <>
          <b>{unitName(stay)} · {spaceName(stay.spaceId)}</b>
          <div>{showDateRange(stay.start, stay.end)} · {daysText(daysOf(stay))}</div>
          {stay.copiedFrom && (
            <span className="tip-src">מ{planName(stay.copiedFrom)}{stay.plan === 'A' || admin ? '' : ' – קריאה בלבד'}</span>
          )}
          {posh && (
            <div className="posh-line">
              <i style={{ background: POSH_COLORS[spaceLight(stay)] }} />
              {POSH_LABEL[spaceLight(stay)]} · אחראית: {units.find((unit) => unit.id === spaceById.get(stay.spaceId)?.unitId)?.name ?? DELETED_UNIT}
            </div>
          )}
        </>
      ),
    };
  }

  const openedCount = useRef(0);
  function openPlus(space: Space, spot: PlusSpot) {
    const { start, pickFrom } = newStayStart(spot, today, admin);
    openedCount.current += 1;
    setBubble({
      kind: 'new', spaceId: space.id, prevId: spot.prev?.id ?? null, start: start ?? '', pickFrom: start ? null : pickFrom,
      unitId: '', length: '', end: '', anchor: newStayAnchor(spot, from, to), opened: openedCount.current,
    });
  }

  function row(space: Space) {
    const list = rowStays(shownStays, plan, space.id);
    const real = rowStays(planStays, plan, space.id);
    const owner = space.unitId;
    const stripe = safeColor(topUnitOf(units, owner)?.color ?? units.find((unit) => unit.id === owner)?.color);
    const ownerName = units.find((unit) => unit.id === owner)?.name ?? '';
    const topName = topUnitOf(units, owner)?.name ?? '';
    const extras: ReactNode[] = [];
    // The compare view: the approved place of a changed stay under the bars (dashed grey), and an
    // approved stay the draft has no copy of over them (a red dashed bar "נמחק").
    const under: ReactNode[] = [];
    for (const ghost of compared?.ghosts.filter((one) => one.stay.spaceId === space.id) ?? []) {
      const style = barStyle(ghost.stay);
      if (!style) continue;
      if (ghost.kind === 'was') under.push(<span key={`was${ghost.stay.id}`} className="cmp-ghost cmp-was" style={style} aria-hidden="true" />);
      else {
        extras.push(
          <span key={`del${ghost.stay.id}`} className={`cmp-ghost cmp-del${stacked.ghostIds.has(ghost.stay.id) ? ' is-stacked' : ''}`} style={style}>
            {unitName(ghost.stay)} · נמחק
          </span>,
        );
      }
    }
    // The gaps: in a draft they block approval; in the approved plan, a plain mark.
    for (const gap of gapsOf.filter((one) => one.spaceId === space.id)) {
      const style = barStyle({ start: gap.from, end: gap.to });
      if (!style) continue;
      const days = daysOf({ start: gap.from, end: gap.to });
      extras.push(
        isDraft(plan) ? (
          <span
            key={`gap${gap.from}`}
            className={`gap-mark hole${stacked.gapKeys.has(holeKey(gap)) ? ' is-stacked' : ''}${holeFlash === holeKey(gap) ? ' is-flash' : ''}`}
            data-hole={holeKey(gap)}
            style={style}
            title={`חור ${shortDate(gap.from)}–${shortDate(gap.to)} – יש למלא לפני אישור`}
          >
            חור – יש למלא לפני אישור
          </span>
        ) : (
          <span key={`gap${gap.from}`} className="gap-mark" style={style}>רווח {daysText(days)}</span>
        ),
      );
    }
    if (canAddIn(space) && !shownGesture) {
      for (const spot of plusSpots(real)) {
        if (!spot.prev) {
          extras.push(
            <button key="first" type="button" className="c-plus first" onClick={() => openPlus(space, spot)}>
              + שיבוץ ראשון
            </button>,
          );
          continue;
        }
        const startDay = addDays(spot.prev.end, 1);
        if (!inYear(startDay) || startDay > to) continue;
        extras.push(
          <button
            key={`plus${spot.prev.id}`}
            type="button"
            className="c-plus"
            style={{ insetInlineStart: `calc(${percent(offsetOf(startDay))} + 3px)` }}
            title={`שיבוץ חדש מ־${shortDate(startDay)}`}
            aria-label={`שיבוץ חדש ב${quotedSpace(space.name)} מ־${shortDate(startDay)}`}
            onClick={() => openPlus(space, spot)}
          >
            +
          </button>,
        );
      }
    }
    // The handles: the border between two bars that follow each other, and the free ends.
    // Drawn where the bars are shown (a dragged border or end with them); not while a bar is moved.
    if (shownGesture?.type !== 'move' && drag?.kind !== 'move') {
      list.forEach((shown, index) => {
        const stay = stayById(shown.id);
        if (!stay || !canChange(stay)) return;
        const nextShown = list[index + 1];
        const next = nextShown && stayById(nextShown.id);
        const prev = list[index - 1];
        const touchesNext = !!next && nextShown.start === addDays(shown.end, 1);
        const touchesPrev = !!prev && shown.start === addDays(prev.end, 1);
        const at = (date: string) => ({ insetInlineStart: percent(offsetOf(date)) });
        if (touchesNext) {
          if (canChange(next) && (admin || next.start > today) && inYear(nextShown.start)) {
            extras.push(
              <span
                key={`border${stay.id}`}
                className="h-border"
                style={at(nextShown.start)}
                title="גרירה = החלפה. לחיצה = הקלדת יום ההחלפה"
                onPointerDown={(e) => startDrag(e, 'border', stay, next)}
              />,
            );
          }
        } else if (inYear(addDays(shown.end, 1))) {
          extras.push(
            <span
              key={`end${stay.id}`}
              className="h-edge h-end"
              style={at(addDays(shown.end, 1))}
              title="גרירה = שינוי הסוף. לחיצה = הקלדת תאריך"
              onPointerDown={(e) => startDrag(e, 'end', stay)}
            />,
          );
        }
        if (!touchesPrev && (admin || stay.start > today) && inYear(shown.start)) {
          extras.push(
            <span
              key={`start${stay.id}`}
              className="h-edge h-start"
              style={at(shown.start)}
              title="גרירה = שינוי ההתחלה. לחיצה = הקלדת תאריך"
              onPointerDown={(e) => startDrag(e, 'start', stay)}
            />,
          );
        }
      });
    }
    return (
      <div
        key={space.id}
        className={`yt-row occ-row tint-c${space.active ? '' : ' is-inactive'}${noRoomSpace === space.id ? ' no-room' : ''}`}
        data-space={space.id}
        style={{ ['--tint' as string]: colorOf(owner), ['--stripe' as string]: stripe }}
      >
        <div className="yt-label">
          <span className="yt-name" title={`${space.name} · אחראית: ${ownerName}${topName && topName !== ownerName ? ` (${topName})` : ''}`}>
            {space.name}
          </span>
          {!space.active && <span className="tag-off">לא פעיל</span>}
        </div>
        <div className="yt-track" title={space.active ? undefined : 'המרחב לא פעיל: אי אפשר לשבץ בו'}>
          {under}
          {list.map((stay) => bar(stay))}
          {extras}
        </div>
      </div>
    );
  }

  function bar(stay: Stay) {
    const style = barStyle(stay);
    if (!style) return null;
    // "פו״ש": a solid light by the space's responsible מסגרת, with dark text; otherwise the מסגרת's colour.
    const color = posh ? POSH_COLORS[spaceLight(stay)] : colorOf(stay.unitId);
    const original = stayById(stay.id) ?? stay;
    const movable = canChange(original) && (admin || original.start > today);
    const selected = (bubble?.kind === 'details' || bubble?.kind === 'edit') && bubble.stayId === stay.id;
    const classes = ['yt-event', 'occ-bar'];
    if (stay.end < today) classes.push('is-past');
    if (selected) classes.push('is-selected');
    if (previewIds.has(stay.id)) classes.push(previewBad ? 'is-bad' : 'is-preview');
    if (movable) classes.push('can-drag');
    if (flash === stay.id) classes.push('is-flash');
    const mark = compared?.marks.get(stay.id);
    if (mark) classes.push(`cmp-${mark}`);
    return (
      <button
        key={stay.id}
        type="button"
        className={classes.join(' ')}
        data-stay={stay.id}
        aria-label={`${unitName(stay)}, ${showDateRange(stay.start, stay.end)}${stay.copiedFrom ? `, מ${planName(stay.copiedFrom)}` : ''}`}
        style={{ ...style, background: color, color: posh ? POSH_TEXT : textColorOn(color) }}
        onPointerDown={movable ? (e) => startDrag(e, 'move', original) : undefined}
        onMouseEnter={(e) => showBarCard(e, stay)}
        onMouseMove={(e) => showBarCard(e, stay)}
        onMouseLeave={() => !dragRef.current && setTip(null)}
        onClick={() => {
          if (suppressClick.current) return;
          setTip(null);
          setBubble({ kind: 'details', stayId: stay.id, asking: false });
        }}
      >
        {/* Copied from another draft: its letter, before the name. */}
        {stay.copiedFrom && <span className="src-badge">{DRAFT_LETTER[stay.copiedFrom]}</span>}
        {unitName(stay)}
      </button>
    );
  }

  const columnStyle = (column: OccupancyColumn) => {
    const span = spanOf({ start: column.startDate, end: column.endDate }, from, totalDays);
    return span ? { insetInlineStart: `${span.start}%`, width: `${span.width}%` } : null;
  };
  const nameChip = (column: OccupancyColumn, kind: 'hol' | 'evt') => {
    const span = spanOf({ start: column.startDate, end: column.endDate }, from, totalDays);
    if (!span) return null;
    const when = column.startDate === column.endDate ? shortDate(column.startDate) : `${shortDate(column.startDate)}–${shortDate(column.endDate)}`;
    return (
      <span
        key={column.id}
        className={`name-chip ${kind}`}
        style={{ insetInlineStart: `${span.start}%`, width: `calc(${span.width}% - 1px)`, ...(column.color ? { ['--hol' as string]: safeColor(column.color) } : {}) }}
        title={`${column.title} · ${when}`}
      >
        {column.title}
      </span>
    );
  };

  // ---------- the bubble's content ----------

  function bubbleAnchor(): { spaceId: string; start: string; end: string } | null {
    if (!bubble) return null;
    if (bubble.kind === 'details' || bubble.kind === 'edit') {
      const stay = stayById(bubble.stayId);
      return stay ? { spaceId: stay.spaceId, start: stay.start, end: stay.end } : null;
    }
    // Where it opened, whatever is chosen in it since (a date picked later in the year, a length).
    if (bubble.kind === 'new') return { spaceId: bubble.spaceId, start: bubble.anchor, end: bubble.anchor };
    // At the part of the stay drawn in the year on screen (like the details bubble, which stands at the
    // drawn bar): a stay that runs into the next year would otherwise aim the arrow off the graph.
    if (bubble.kind === 'blocked') {
      const start = bubble.start < from ? from : bubble.start > to ? to : bubble.start;
      const end = bubble.end > to ? to : bubble.end < start ? start : bubble.end;
      return { spaceId: bubble.spaceId, start, end };
    }
    const gesture = bubble.gesture;
    if (gesture.type === 'border') {
      const first = stayById(gesture.first);
      return first ? { spaceId: first.spaceId, start: gesture.date, end: gesture.date } : null;
    }
    if (gesture.type === 'move') return { spaceId: gesture.spaceId, start: gesture.start, end: gesture.end };
    const stay = stayById(gesture.id);
    if (!stay) return null;
    const day = gesture.type === 'end' ? gesture.end : gesture.start;
    return { spaceId: stay.spaceId, start: day, end: day };
  }

  const newSide = useRef<{ opened: number; above: boolean } | null>(null);
  // Under its place in the graph (above it when there is no room below), inside the graph's area.
  // After every drawing, and on scrolling the graph (once per frame, without drawing it again).
  function placeBubble() {
    const element = bubbleRef.current;
    const root = rootRef.current;
    if (!element || !root) return;
    const anchor = bubbleAnchor();
    const box = root.getBoundingClientRect();
    const barElement = bubble?.kind === 'details' || bubble?.kind === 'edit' ? root.querySelector(`.occ-bar[data-stay="${CSS.escape(bubble.stayId)}"]`) : null;
    const track = anchor ? root.querySelector(`.occ-row[data-space="${anchor.spaceId}"] .yt-track`) : null;
    let x = box.left + box.width / 2;
    let bottom = box.top + 120;
    let top = bottom;
    if (barElement) {
      const rect = barElement.getBoundingClientRect();
      x = Math.max(rect.left + 6, Math.min(rect.right - 6, rect.left + rect.width / 2));
      bottom = rect.bottom;
      top = rect.top;
    } else if (track && anchor) {
      const rect = track.getBoundingClientRect();
      const middle = (offsetOf(anchor.start) + offsetOf(anchor.end) + 1) / 2;
      x = rect.right - (Math.max(0, Math.min(totalDays, middle)) / totalDays) * rect.width;
      bottom = rect.bottom;
      top = rect.top;
    }
    const width = element.offsetWidth;
    const height = element.offsetHeight;
    const left = Math.min(Math.max(8, x - box.left - width / 2), box.width - width - 8);
    let y = bottom - box.top + 8;
    let above = y + height > box.height - 8 && top - box.top - height - 8 > 0;
    // A new-stay bubble keeps the side it opened on (above or below its row) while what is chosen in
    // it makes it taller - unless it no longer fits there.
    if (bubble?.kind === 'new') {
      const kept = newSide.current?.opened === bubble.opened ? newSide.current.above : null;
      const fitsBelow = y + height <= box.height - 8;
      const fitsAbove = top - box.top - height - 8 > 0;
      if (kept !== null && (kept ? fitsAbove : fitsBelow)) above = kept;
      newSide.current = { opened: bubble.opened, above };
    }
    // An edit bubble (an admin's long list of מסגרות) also has to fit the window, not only the graph:
    // below its row when it fits there, else above, else on the roomier side with the chips (then the
    // reasons) made shorter until it fits - so the dates and "שמירה" stay on screen on a short window.
    let shift = 0;
    if (bubble?.kind === 'edit') {
      const view = window.innerHeight;
      const lists = [element.querySelector<HTMLElement>('.b-units'), element.querySelector<HTMLElement>('.len-why')];
      for (const list of lists) list?.style.removeProperty('max-height');
      let height = element.offsetHeight;
      const roomBelow = Math.min(view, box.bottom) - bottom - 16;
      const roomAbove = top - 16;
      above = height > roomBelow && (height <= roomAbove || roomAbove > roomBelow);
      const room = above ? roomAbove : roomBelow;
      lists.forEach((list, i) => {
        if (!list || height <= room) return;
        const floor = i === 0 ? 96 : 48;
        const now = list.offsetHeight;
        if (now <= floor) return;
        list.style.maxHeight = `${Math.max(floor, now - (height - room))}px`;
        height = element.offsetHeight;
      });
      // Still too tall (a very short window): kept inside the window, away from its row.
      if (height > room) shift = above ? height - room : room - height;
      element.classList.toggle('above', above);
      const y0 = above ? top - box.top - height - 8 + shift : bottom - box.top + 8 + shift;
      element.style.left = `${left}px`;
      element.style.top = `${y0}px`;
      element.style.setProperty('--arrow', `${x - box.left - left - 6}px`);
      element.style.visibility = 'visible';
      return;
    }
    if (above) y = top - box.top - height - 8;
    element.style.left = `${left}px`;
    element.style.top = `${y}px`;
    element.style.setProperty('--arrow', `${x - box.left - left - 6}px`);
    element.classList.toggle('above', above);
    element.style.visibility = 'visible';
  }
  const placeLatest = useRef(placeBubble);
  placeLatest.current = placeBubble;
  useLayoutEffect(() => placeBubble());
  const scrollFrame = useRef(0);
  const onGraphScroll = () => {
    if (scrollFrame.current) return;
    scrollFrame.current = requestAnimationFrame(() => {
      scrollFrame.current = 0;
      placeLatest.current();
    });
  };
  useEffect(() => () => cancelAnimationFrame(scrollFrame.current), []);

  const head = (title: ReactNode) => (
    <div className="b-head">
      <b>{title}</b>
      <button type="button" className="close" aria-label="סגירה" onClick={() => setBubble(null)}>×</button>
    </div>
  );
  const errorLine = (text: string) => <p className="b-err" role="alert">{text}</p>;
  const was = (text: string) => <span className="muted"> (היה <span className="dnum">{text}</span>)</span>;
  const swatch = (unitId: string) => <span className="swatch" style={{ background: colorOf(unitId) }} />;

  function detailsContent(stay: Stay, asking: boolean) {
    const space = spaceOf(stay);
    const changeable = canChange(stay);
    const deletable = changeable && timeProblem(who, stay, null, today) === '';
    const copied = copiedNote(stay, admin);
    let actions: ReactNode;
    if (!changeable) {
      const note = !user ? 'צפייה בלבד. כדי לשנות צריך להתחבר.'
        : plan === APPROVED ? 'תוכנית מאושרת – קריאה בלבד. שינויים עושים בטיוטה.'
          : copiedReadOnly(stay, who) ? copied
          : !space?.active ? 'המרחב לא פעיל, אי אפשר לשנות בו שיבוצים.'
            : !admin && stay.end < today && editable && placementProblem(who, rules, stay, stay) === '' ? 'רק מנהל מערכת יכול לשנות שיבוץ שכבר הסתיים.'
              : 'צפייה בלבד: אין לך הרשאה לשנות שיבוץ של המסגרת הזו.';
      actions = <p className="read-note">{note}</p>;
    } else if (asking) {
      actions = (
        <div className="confirm-line">
          <p>למחוק את השיבוץ של {unitName(stay)} ב{quotedSpace(space?.name ?? '')}?</p>
          <div>
            <button type="button" className="danger" disabled={busy} onClick={() => void save(() => deleteStay(stay), '')}>מחיקה</button>
            <button type="button" onClick={() => setBubble({ kind: 'details', stayId: stay.id, asking: false })}>ביטול</button>
          </div>
        </div>
      );
    } else {
      actions = (
        <>
          {/* Copied from another draft (into A, or into B/C for the administrator): it may be changed here, and a copy again replaces it. */}
          {copied ? <p className="read-note">{copied}</p> : <p className="b-tip">אפשר גם לגרור קצה או גבול בגרף</p>}
          <footer className="actions">
            <button type="button" className="primary" onClick={() => setBubble({ kind: 'edit', stayId: stay.id, unitId: stay.unitId, start: stay.start, end: stay.end })}>
              עריכה
            </button>
            {deletable && (
              <button type="button" className="danger-outline" onClick={() => setBubble({ kind: 'details', stayId: stay.id, asking: true })}>מחיקה</button>
            )}
          </footer>
          {!deletable && <p className="read-note">רק מנהל מערכת יכול למחוק שיבוץ שכבר התחיל.</p>}
        </>
      );
    }
    return (
      <>
        <header>
          <h2 className="title-sw">
            {swatch(stay.unitId)}{unitName(stay)}
            {stay.copiedFrom && <span className="src-tag">מ{planName(stay.copiedFrom)}</span>}
          </h2>
          <button type="button" className="close" aria-label="סגירה" onClick={() => setBubble(null)}>×</button>
        </header>
        <p className="when"><span className="dnum">{showDateRange(stay.start, stay.end)}</span> · {daysText(daysOf(stay))}</p>
        <dl>
          <dt>מרחב</dt>
          <dd>{space?.name ?? 'מרחב שנמחק'}{space && !space.active && <> <span className="tag-off">לא פעיל</span></>}</dd>
          <dt>מסגרת</dt>
          <dd>{unitName(stay)}</dd>
          <dt>אחראית על המרחב</dt>
          <dd>{space ? units.find((unit) => unit.id === space.unitId)?.name ?? '' : ''}</dd>
        </dl>
        {actions}
      </>
    );
  }

  function newContent(b: Extract<Bubble, { kind: 'new' }>) {
    const space = spaces.find((one) => one.id === b.spaceId);
    if (!space) return head('שיבוץ חדש');
    const prev = b.prevId ? stayById(b.prevId) : null;
    const update = (changes: Partial<typeof b>) => setBubble({ ...b, ...changes });
    const startLine = prev && b.pickFrom === null ? (
      <p className="b-out">
        מתחיל <b className="dnum">{shortDate(b.start)}</b> – מיד אחרי {swatch(prev.unitId)}<b>{unitName(prev)}</b>
      </p>
    ) : (
      <>
        <div className="b-hint">
          {prev ? 'השיבוץ הקודם כבר הסתיים – בוחרים תאריך התחלה, מהיום והלאה.' : 'אין שיבוץ קודם במרחב – בוחרים תאריך התחלה.'}
        </div>
        <DateField label="מתאריך" value={b.start} min={b.pickFrom || undefined} onChange={(start) => update({ start, unitId: '', length: '', end: '' })} />
      </>
    );
    let body: ReactNode = null;
    const start = b.start;
    if (start) {
      const occupied = planStays.find((stay) => stay.spaceId === space.id && stay.start <= start && stay.end >= start);
      const next = nextStay(stays, plan, space.id, start);
      const limit = next ? addDays(next.start, -1) : null;
      if (b.pickFrom !== null && b.pickFrom && start < b.pickFrom) body = errorLine(STARTS_BEFORE_TODAY);
      else if (occupied) body = errorLine(clashText({ kind: 'space', stay: occupied }, units, spaces));
      else if (!b.unitId) {
        const free = freeUnits(who, rules, stays, plan, space.id, start);
        body = free.length ? (
          <>
            <p className="b-hint">1. מי נכנסת? (פנויות ב־{shortDate(start)})</p>
            <div className="b-units">
              {free.map((unit) => (
                <button key={unit.id} type="button" onClick={() => update({ unitId: unit.id, length: '', end: '' })}>
                  {swatch(unit.id)}{unit.name}
                </button>
              ))}
            </div>
          </>
        ) : <p className="b-empty">אין מסגרת פנויה ב־{shortDate(start)}.</p>;
      } else {
        const choices = durationChoices(stays, plan, space.id, b.unitId, start, units, spaces);
        const chosen = choices.find((choice) => choice.kind === b.length);
        const end = b.length === 'other' ? b.end : chosen?.end ?? '';
        let problem = '';
        if (b.length === 'other' && end) {
          if (end < start) problem = END_BEFORE_START;
          else if (limit && end > limit) problem = `אפשר עד ${shortDate(limit)} – ב־${shortDate(next!.start)} נכנסת ${unitName(next!)}.`;
        }
        if (end && !problem) {
          problem = stayChangeProblem(who, rules, stays, [{ before: null, after: { id: '(new)', plan, spaceId: space.id, unitId: b.unitId, start, end } }], today);
        }
        const reasons = choices.filter((choice) => choice.disabled).map((choice) => choice.disabled);
        body = (
          <>
            <p className="b-out c-chosen">
              {swatch(b.unitId)}<b>{unitName({ unitId: b.unitId })}</b>
              <button type="button" className="link" onClick={() => update({ unitId: '', length: '', end: '' })}>החלפת מסגרת</button>
            </p>
            <div className="len-pick">
              <span className="len-l">2. כמה זמן? <span className="req">*</span></span>
              <div className="segmented len-seg" role="group" aria-label="אורך השיבוץ">
                {choices.map((choice) => (
                  <button
                    key={choice.kind}
                    type="button"
                    aria-pressed={b.length === choice.kind}
                    disabled={!!choice.disabled}
                    title={choice.disabled || undefined}
                    onClick={() => update({ length: choice.kind, end: '' })}
                  >
                    {choice.label}
                  </button>
                ))}
                <button type="button" aria-pressed={b.length === 'other'} onClick={() => update({ length: 'other', end: '' })}>אחר</button>
              </div>
            </div>
            {reasons.length > 0 && <ul className="len-why">{reasons.map((reason) => <li key={reason}>{reason}</li>)}</ul>}
            {b.length === 'other' && <DateField label="עד תאריך *" value={b.end} min={start} openOn={start} required onChange={(value) => update({ end: value })} />}
            {chosen && (
              <>
                <p className="b-out">עד <b className="dnum">{shortDate(chosen.end)}</b> · {daysText(daysOf({ start, end: chosen.end }))}</p>
                {chosen.cut && next && <p className="len-cut">קוצר עד {shortDate(chosen.end)} – ב־{shortDate(next.start)} נכנסת {unitName(next)}.</p>}
              </>
            )}
            {problem && errorLine(problem)}
            {end && !problem && (
              <div className="b-actions">
                <button
                  type="button"
                  className="primary"
                  disabled={busy}
                  onClick={() => void save(() => createStay({ plan, spaceId: space.id, unitId: b.unitId, start, end }))}
                >
                  שמירה
                </button>
                <span className="b-hint">{unitName({ unitId: b.unitId })} · <span className="dnum">{shortDate(start)}–{shortDate(end)}</span></span>
              </div>
            )}
          </>
        );
      }
    }
    return (
      <>
        {head(`שיבוץ ב${quotedSpace(space.name)}`)}
        <div className="form b-form">
          {startLine}
          {body}
        </div>
      </>
    );
  }

  /**
   * "עריכה": the stay's מסגרת (chips; one elsewhere on those days greyed out, with why) and its days
   * (any date, the next year too); a clash or a rule blocks it with a red line; otherwise a confirm
   * block lists what changes ("(היה …)") with "שמירה". The same rules as a drag (stayChangeProblem).
   */
  function editContent(b: Extract<Bubble, { kind: 'edit' }>) {
    const stay = stayById(b.stayId);
    if (!stay) return head('השיבוץ לא נמצא');
    const update = (changes: Partial<typeof b>) => setBubble({ ...b, ...changes });
    const back = () => setBubble({ kind: 'details', stayId: stay.id, asking: false });
    const chips = editUnits(who, rules, stays, stay, b);
    const reasons = chips.filter((chip) => chip.busy).map((chip) => chip.busy);
    const problem = editProblem(who, rules, stays, stay, b, today);
    const changed = editChanged(stay, b);
    const datesValid = !!b.start && !!b.end && b.end >= b.start;
    let footer: ReactNode;
    if (problem) {
      footer = (
        <>
          {errorLine(problem)}
          <div className="b-actions">
            <button type="button" className="primary" disabled>שמירה</button>
            <button type="button" onClick={back}>ביטול</button>
          </div>
        </>
      );
    } else if (!changed) {
      footer = (
        <div className="b-actions">
          <button type="button" className="primary" disabled title="לא שונה דבר">שמירה</button>
          <button type="button" onClick={back}>ביטול</button>
          <span className="b-hint">משנים מסגרת או תאריכים</span>
        </div>
      );
    } else {
      const datesChanged = b.start !== stay.start || b.end !== stay.end;
      footer = (
        <div className="b-confirm">
          <p>לשמור את השינוי?</p>
          <ul>
            {b.unitId !== stay.unitId && (
              <li>מסגרת: <b>{unitName({ unitId: b.unitId })}</b><span className="was"> (היה {unitName(stay)})</span></li>
            )}
            {datesChanged && (
              <li>
                תאריכים: <b className="dnum">{stayRange(b, year)}</b>
                <span className="was"> (היה <span className="dnum">{stayRange(stay, year)}</span>)</span> · {daysText(daysOf(b))}
              </li>
            )}
          </ul>
          <div>
            <button type="button" className="primary" disabled={busy} onClick={() => saveEdit(stay, b)}>שמירה</button>
            <button type="button" onClick={back}>ביטול</button>
          </div>
        </div>
      );
    }
    return (
      <>
        {head(`עריכת שיבוץ ב${quotedSpace(spaceName(stay.spaceId))}`)}
        <div className="form b-form">
          <span className="b-lbl">מסגרת</span>
          <div className="b-units">
            {chips.map((chip) => (
              <button
                key={chip.id}
                type="button"
                className={chip.id === b.unitId ? 'is-on' : undefined}
                aria-pressed={chip.id === b.unitId}
                disabled={!!chip.busy}
                title={chip.busy || undefined}
                onClick={() => update({ unitId: chip.id })}
              >
                {swatch(chip.id)}{chip.name}
              </button>
            ))}
          </div>
          {reasons.length > 0 && <ul className="len-why">{reasons.map((reason) => <li key={reason}>{reason}</li>)}</ul>}
          <div className="b-dates">
            <DateField label="מתאריך" value={b.start} required openOn={stay.start} onChange={(start) => update({ start })} />
            <DateField label="עד תאריך" value={b.end} required min={b.start || undefined} openOn={b.start || stay.end} onChange={(end) => update({ end })} />
          </div>
          {datesValid && (
            <p className="b-out">
              {swatch(b.unitId)}<b>{unitName({ unitId: b.unitId })}</b> · <span className="dnum">{stayRange(b, year)}</span> · {daysText(daysOf(b))}
            </p>
          )}
          {footer}
        </div>
      </>
    );
  }

  function confirmContent(gesture: Gesture) {
    const problem = gestureProblem(gesture);
    const update = (next: Gesture) => setBubble({ kind: 'confirm', gesture: next });
    let title = '';
    let field: ReactNode = null;
    let line: ReactNode = null;
    if (gesture.type === 'border') {
      const first = stayById(gesture.first);
      const second = stayById(gesture.second);
      if (!first || !second) return head('השיבוץ לא נמצא');
      title = `החלפה ב${quotedSpace(spaceName(first.spaceId))}`;
      field = <DateField label="יום ההחלפה" value={gesture.date} min={addDays(first.start, 1)} openOn={second.start} onChange={(date) => date && update({ ...gesture, date })} />;
      line = (
        <p>
          <b>{unitName(first)}</b> עד <b className="dnum">{shortDate(addDays(gesture.date, -1))}</b>{was(shortDate(first.end))}
          <br />
          <b>{unitName(second)}</b> מ־<b className="dnum">{shortDate(gesture.date)}</b>{was(shortDate(second.start))}
        </p>
      );
    } else if (gesture.type === 'move') {
      const stay = stayById(gesture.id);
      if (!stay) return head('השיבוץ לא נמצא');
      title = 'העברה למרחב אחר';
      line = (
        <p>
          להעביר את <b>{unitName(stay)}</b> ל<b>{quotedSpace(spaceName(gesture.spaceId))}</b>: <span className="dnum">{shortDate(gesture.start)}–{shortDate(gesture.end)}</span>
          <span className="muted"> (היה {quotedSpace(spaceName(stay.spaceId))} <span className="dnum">{shortDate(stay.start)}–{shortDate(stay.end)}</span>)</span>
          {gesture.fitted && ' – השיבוץ מותאם בדיוק לרווח.'}
        </p>
      );
    } else {
      const stay = stayById(gesture.id);
      if (!stay) return head('השיבוץ לא נמצא');
      title = `${unitName(stay)} ב${quotedSpace(spaceName(stay.spaceId))}`;
      if (gesture.type === 'end') {
        field = <DateField label="עד תאריך" value={gesture.end} min={stay.start} openOn={stay.end} onChange={(end) => end && update({ ...gesture, end })} />;
        line = (
          <p>
            <b>{unitName(stay)}</b> עד <b className="dnum">{shortDate(gesture.end)}</b>{was(shortDate(stay.end))} · {daysText(daysOf({ start: stay.start, end: gesture.end }))}
          </p>
        );
      } else {
        field = <DateField label="מתאריך" value={gesture.start} openOn={stay.start} onChange={(start) => start && update({ ...gesture, start })} />;
        line = (
          <p>
            <b>{unitName(stay)}</b> מ־<b className="dnum">{shortDate(gesture.start)}</b>{was(shortDate(stay.start))} · {daysText(daysOf({ start: gesture.start, end: stay.end }))}
          </p>
        );
      }
    }
    return (
      <>
        {head(title)}
        <div className="form b-form">
          {field}
          {problem ? (
            <>
              {errorLine(problem)}
              <div className="b-actions"><button type="button" onClick={() => setBubble(null)}>ביטול</button></div>
            </>
          ) : (
            <div className="b-confirm">
              {line}
              <div>
                <button type="button" className="primary" disabled={busy} onClick={() => saveGesture(gesture)}>אישור</button>
                <button type="button" onClick={() => setBubble(null)}>ביטול</button>
              </div>
            </div>
          )}
        </div>
      </>
    );
  }

  function bubbleContent() {
    if (!bubble) return null;
    if (bubble.kind === 'details') {
      const stay = stayById(bubble.stayId);
      return stay ? detailsContent(stay, bubble.asking) : null;
    }
    if (bubble.kind === 'new') return newContent(bubble);
    if (bubble.kind === 'edit') return editContent(bubble);
    if (bubble.kind === 'confirm') return confirmContent(bubble.gesture);
    return (
      <>
        {head('אי אפשר')}
        {errorLine(bubble.text)}
        <p className="b-hint">השיבוץ חזר למקומו.</p>
      </>
    );
  }

  // ---------- the approve window ----------

  /**
   * Centred: blocked while the draft has gaps (each listed, with "הצגה בגרף", and no approve
   * button); otherwise the summary, the list of changes and what approving does.
   */
  function approveWindow(draft: Draft) {
    const close = () => {
      setApproveOpen(false);
      setPlanError(null);
    };
    const found = holes(stays, draft);
    const name = planName(draft);
    if (found.length) {
      const { intro, lines } = holesText(found, spaceName);
      return (
        <Modal open title={`אי אפשר לאשר את ${name}`} onClose={close}>
          <div className="approve-plan">
            <div className="hole-box">
              <p>{intro}</p>
              <ul>
                {found.map((hole, index) => (
                  <li key={holeKey(hole)}>
                    {lines[index].lead} <span className="dnum">{lines[index].range}</span>{' '}
                    <button type="button" className="link" onClick={() => jumpToHole(hole)}>הצגה בגרף</button>
                  </li>
                ))}
              </ul>
            </div>
            <footer className="actions">
              <button type="button" className="primary" onClick={close}>חזרה לטיוטה</button>
            </footer>
          </div>
        </Modal>
      );
    }
    const changes = comparison ? changeItems(comparison, unitName, spaceName) : [];
    return (
      <Modal open title={`לאשר את ${name}?`} onClose={close}>
        <div className="approve-plan">
          <div className="ap-sum">
            <p className="ap-count">{comparison ? compareSummary(comparison) : ''}</p>
            {changes.length > 0 && (
              <ul className="ap-list">
                {changes.map((item, index) => (
                  <li key={index}>
                    <span className={`cmp-chip ${item.kind}`}>{CHANGE_CHIP[item.kind]}</span> {item.lead}{' '}
                    {item.kind === 'chg' ? (
                      <><span className="dnum">{item.ranges[0]}</span> ← <span className="dnum">{item.ranges[1]}</span></>
                    ) : (
                      <>· <span className="dnum">{item.ranges[0]}</span></>
                    )}
                  </li>
                ))}
              </ul>
            )}
            <ul className="ap-notes">
              {approveNotes(draft).map((note) => <li key={note}>{note}</li>)}
            </ul>
          </div>
          {planError && errorLine(planError)}
          <footer className="actions">
            <button type="button" className="primary" disabled={busy} onClick={() => void runPlanAction('approve')}>אישור {name}</button>
            <button type="button" onClick={close}>ביטול</button>
          </footer>
        </div>
      </Modal>
    );
  }

  // ---------- the copy window (another draft's part) ----------

  /**
   * Centred, from the screen's data (see mergePreview): what is copied ("יועתקו", the first three and
   * "ועוד N – הצגת כולם"), what it replaces ("יוחלפו", on a copy made again), and what is not copied
   * for a clash ("לא יועתקו – בגלל התנגשות", each with why and "הצגה בגרף"); the button names the
   * count, or is greyed out "אין מה להעתיק".
   */
  function mergeWindow(draft: Draft, source: Draft, all: boolean) {
    const close = () => {
      setMergeOpen(null);
      setPlanError(null);
    };
    const owner = draftOwner(settings, units, source);
    const merge = mergePreview;
    if (!owner || !merge) return null;
    const same = sameDraft(stays, merge.stays, draft);
    const words = mergeWindowText(merge, source, draft, owner.name, same, admin);
    const added = same ? [] : [...merge.added].sort((a, b) => a.start.localeCompare(b.start) || spaceName(a.spaceId).localeCompare(spaceName(b.spaceId)));
    const shown = all ? added : added.slice(0, 3);
    const item = (stay: Stay) => <><b>{unitName(stay)}</b>, {quotedSpace(spaceName(stay.spaceId))}, <span className="dnum">{stayRange(stay, year)}</span></>;
    return (
      <Modal open title={words.title} onClose={close}>
        <div className="copy-plan">
          <p className="cp-what">{words.what}</p>
          {added.length > 0 && (
            <div className="cp-block add">
              <p><span className="cmp-chip add">יועתקו</span>{staysCount(added.length)}</p>
              <ul>{shown.map((stay) => <li key={stay.id}>{item(stay)}</li>)}</ul>
              {added.length > 3 && (
                <button type="button" className="link" onClick={() => setMergeOpen({ from: source, all: !all })}>
                  {all ? 'פחות' : `ועוד ${added.length - 3} – הצגת כולם`}
                </button>
              )}
            </div>
          )}
          {words.replaced && (
            <div className="cp-block chg">
              <p><span className="cmp-chip chg">יוחלפו</span>{words.replaced}</p>
              <ul><li>{words.replacedNote}</li></ul>
            </div>
          )}
          {merge.skipped.length > 0 && (
            <div className="cp-block skip">
              <p><span className="cmp-chip del">לא יועתקו</span>{staysCount(merge.skipped.length)} – בגלל התנגשות</p>
              <ul>
                {merge.skipped.map((skipped) => (
                  <li key={skipped.stay.id}>
                    {item(skipped.stay)} <span className="why">({skipReason(skipped, units, spaces)})</span>
                    {stayIndex.has(skipped.clash.stay.id) && (
                      <>
                        {' '}
                        <button type="button" className="link" onClick={() => jumpToStay(skipped.clash.stay)}>הצגה בגרף</button>
                      </>
                    )}
                  </li>
                ))}
              </ul>
            </div>
          )}
          {words.after && <p className="cp-what">{words.after}</p>}
          {planError && errorLine(planError)}
          <footer className="actions">
            <button type="button" className="primary" disabled={busy || !added.length} onClick={() => void runMerge(source)}>{words.button}</button>
            <button type="button" onClick={close}>ביטול</button>
          </footer>
        </div>
      </Modal>
    );
  }

  // ---------- the plan switch and the notes ----------

  const plans: Plan[] = user ? [APPROVED, ...DRAFTS] : [APPROVED];
  const draftOwnerName = (draft: Plan) => (draft === 'A' ? 'מנהל המערכת' : draftOwner(settings, units, draft)?.name ?? 'מנהל המערכת');
  const myDraft = admin ? 'A' : DRAFTS.find((draft) => draft !== 'A' && mayEditPlan(who, units, settings, draft));
  const anyInYear = planStays.some((stay) => stay.end >= from && stay.start <= to);
  const visibleBubble = bubbleContent();
  // Why the draft cannot be approved now (an empty draft), or "".
  const approveBlocked = tools.approve ? approveBlock(stays, plan) : '';
  // The drafts this one holds copies of, for the legend above the graph.
  const sources = copiedSources(stays, plan, admin);

  return (
    <div ref={rootRef} className={`yt occ-view${isDraft(plan) ? ' is-draft' : ''}${posh ? ' is-posh' : ''}`}>
      <div className="yt-toolbar">
        <div className="yt-start">
          {modeSwitch}
          {user && (
            <div className="segmented plan-seg" role="group" aria-label="תוכנית">
              {plans.map((option) => (
                <button
                  key={option}
                  type="button"
                  className={option === APPROVED ? undefined : 'is-dr'}
                  aria-pressed={plan === option}
                  onClick={() => choosePlan(option)}
                >
                  {planLabel(option, settings, units)}
                  {/* Two lines in every segment (user, "2"): the approved plan says it is in force. */}
                  <small className="upd">{option === APPROVED ? 'בתוקף' : planUpdated(stays, option)}</small>
                </button>
              ))}
            </div>
          )}
          {/* Right-to-left: "previous" is on the right and points right. */}
          <div className="yt-nav">
            <button type="button" aria-label="השנה הקודמת" onClick={() => onMonthChange(shiftMonth(month, -12))}>
              <Chevron direction="right" />
            </button>
            <button type="button" aria-label="השנה הבאה" onClick={() => onMonthChange(shiftMonth(month, 12))}>
              <Chevron direction="left" />
            </button>
            <button type="button" onClick={() => onMonthChange(currentMonth())}>היום</button>
          </div>
        </div>
        <h2>{year}</h2>
        <div className="yt-tools">
          <div className="segmented posh-seg" role="group" aria-label="צבעי הגרף">
            <button type="button" aria-pressed={!posh} onClick={() => choosePosh(false)}>רגיל</button>
            <button type="button" aria-pressed={posh} onClick={() => choosePosh(true)}>
              <span className="posh-dots" aria-hidden="true"><i /><i /><i /></span>
              פו״ש
            </button>
          </div>
          <div className="segmented hol-toggle">
            <button type="button" aria-pressed={showHolidays} onClick={flipHolidays}>
              <span className="swatch sw-hol" />
              הצגת חגים
            </button>
          </div>
        </div>
      </div>

      {plan === APPROVED ? (
        <p className="ro-note">
          <span className="lock-mark" aria-hidden="true" />
          תוכנית מאושרת – קריאה בלבד. שינויים עושים בטיוטה.
          {myDraft && (
            <button type="button" className="link" onClick={() => choosePlan(myDraft)}>
              {admin ? `מעבר לטיוטה ${DRAFT_LETTER.A}` : 'מעבר לטיוטה שלי'}
            </button>
          )}
        </p>
      ) : (
        <div className="draft-bar">
          <span className="dr-tag">טיוטה {DRAFT_LETTER[plan as Draft]}</span>
          <span>של {draftOwnerName(plan)} · לא מופיעה בלוח החודשי ובלוח השבועי.</span>
          {!editable && <span className="ro-tag">קריאה בלבד – הטיוטה של {draftOwnerName(plan)}</span>}
          <div className="dr-tools">
            {tools.compare && (
              <div className="segmented">
                <button type="button" aria-pressed={compareOn} onClick={() => isDraft(plan) && setCompare({ ...compare, [plan]: !compare[plan] })}>
                  השוואה למאושרת
                </button>
              </div>
            )}
            {tools.copyFrom.length > 0 && (
              <span className="dr-group" role="group" aria-label={plan === 'A' ? 'שילוב מטיוטה אחרת' : 'העתקה מטיוטה אחרת'}>
                <span className="g-l">{plan === 'A' ? 'שילוב:' : 'העתקה:'}</span>
                {tools.copyFrom.map((source) => {
                  const owner = draftOwner(settings, units, source);
                  return (
                    <button
                      key={source}
                      type="button"
                      disabled={busy || !owner}
                      title={owner ? `רק השיבוצים של ${owner.name}` : NO_DRAFT_OWNER(source)}
                      onClick={() => openMerge(source)}
                    >
                      מ{planName(source)}
                    </button>
                  );
                })}
              </span>
            )}
            {tools.copyApproved && (
              <button type="button" disabled={busy} title="מחליף את כל הטיוטה" onClick={() => openAsk('copy')}>העתק מהמאושרת</button>
            )}
            {tools.reset && (
              <button
                type="button"
                className="danger-outline"
                disabled={busy || !planStays.length}
                title={planStays.length ? undefined : 'הטיוטה כבר ריקה'}
                onClick={() => openAsk('reset')}
              >
                איפוס
              </button>
            )}
            {tools.approve && (
              <button
                type="button"
                className="primary"
                disabled={busy || !!approveBlocked}
                title={approveBlocked || undefined}
                onClick={() => {
                  setAsk(null);
                  setDone(null);
                  setPlanError(null);
                  setApproveOpen(true);
                }}
              >
                אישור {planName(plan)}
              </button>
            )}
          </div>
        </div>
      )}
      {isDraft(plan) && !planStays.length && (
        <div className="empty-draft">
          <span>הטיוטה ריקה.</span>
          {tools.copyApproved ? (
            <>
              <button type="button" className="primary" disabled={busy} onClick={() => openAsk('copy')}>העתק מהמאושרת</button>
              <span className="muted">ומשם משנים איך שרוצים.</span>
            </>
          ) : (
            <span className="muted">בעלי הטיוטה יכולים להעתיק אליה את התוכנית המאושרת.</span>
          )}
        </div>
      )}
      {compareOn && comparison && (
        <div className="cmp-bar">
          <span><b>השוואה למאושרת:</b> {compareSummary(comparison)}</span>
        </div>
      )}
      {ask && isDraft(plan) && (
        <div className={`confirm-line${ask === 'reset' ? '' : ' amber'}`}>
          <p>{draftAskText(ask, plan, stays)}</p>
          <div>
            <button type="button" className={ask === 'reset' ? 'danger' : 'primary'} disabled={busy} onClick={() => void runPlanAction(ask)}>
              {ask === 'reset' ? 'איפוס' : 'העתקה'}
            </button>
            <button type="button" onClick={() => { setAsk(null); setPlanError(null); }}>ביטול</button>
          </div>
          {planError && errorLine(planError)}
        </div>
      )}
      {!ask && !approveOpen && planError && errorLine(planError)}
      {done && done.plan === plan && <p className="success occ-done" role="status">{done.text}</p>}
      {posh && (
        <div className="posh-legend">
          <b>פו״ש:</b>
          {POSH_LIGHTS.map((light, index) => (
            <span key={light} className="lg">
              {index > 0 && <span className="lg-sep" aria-hidden="true">·</span>}
              <span className="lg-sw" style={{ background: POSH_COLORS[light] }} />
              {POSH_LABEL[light]}
            </span>
          ))}
        </div>
      )}
      {sources.length > 0 && (
        <div className="src-legend">
          {sources.map((source, index) => (
            <span key={source.draft} className="lg">
              {index > 0 && <span className="lg-sep" aria-hidden="true">·</span>}
              <span className="lg-bar"><span className="src-badge">{DRAFT_LETTER[source.draft]}</span></span>
              {source.label}
            </span>
          ))}
        </div>
      )}
      {editable && (
        <p className="c-hint">
          <b>גרירה:</b> הגבול בין שני שיבוצים = החלפה · קצה של שיבוץ = קיצור או הארכה · שיבוץ לשורה אחרת = העברה. <b>לחיצה</b> על גבול
          או קצה = הקלדת תאריך, על שיבוץ = פרטים ועריכה. <b>+</b> = שיבוץ חדש צמוד לקודם.
        </p>
      )}

      <div className="yt-scroll" onScroll={onGraphScroll}>
        <div className="yt-grid yt-zoom-year" style={{ '--label-width': '170px' } as React.CSSProperties}>
          <div className="yt-pinned">
            <div className="yt-row yt-head">
              <div className="yt-label">מרחב</div>
              <div className="yt-track">
                {months.map((cell) => (
                  <div key={cell.label} className="yt-cell" style={{ width: percent(cell.days) }}>{cell.label}</div>
                ))}
              </div>
            </div>
            <div className="yt-row yt-head yt-weeks">
              <div className="yt-label">שבוע</div>
              <div className="yt-track">
                {weeks.map((week) => (
                  <div key={week.start} className="yt-cell yt-week" style={{ width: percent(week.days) }}>{weekLabel(week, 'year')}</div>
                ))}
              </div>
            </div>
          </div>
          <div className="yt-rest yt-block">
            {holidays.length > 0 && (
              <div className="yt-row yt-names">
                <div className="yt-label"><span className="swatch sw-hol" />חגים</div>
                <div className="yt-track">{holidays.map((column) => nameChip(column, 'hol'))}</div>
              </div>
            )}
            {columns.marked.length > 0 && (
              <div className="yt-row yt-names">
                <div className="yt-label"><span className="swatch sw-evt" />מופעים</div>
                <div className="yt-track">{columns.marked.map((column) => nameChip(column, 'evt'))}</div>
              </div>
            )}
            {spaces.map(row)}
            {spaces.length === 0 && (
              <p className="occ-none">אין עדיין מרחבים. מנהל המערכת מוסיף אותם בהגדרות ← "מרחבים".</p>
            )}
            {spaces.length > 0 && !anyInYear && <div className="occ-empty">אין עדיין שיבוצים ב־{year}.</div>}
            <div className="yt-lines" aria-hidden="true">
              {holidays.map((column) => {
                const style = columnStyle(column);
                return style && <span key={column.id} className="col-hol" style={{ ...style, ['--hol' as string]: safeColor(column.color) }} />;
              })}
              {columns.marked.map((column) => {
                const style = columnStyle(column);
                return style && <span key={column.id} className="col-evt" style={style} />;
              })}
              {monthLines.map((offset) => <span key={offset} className="yt-line" style={{ insetInlineStart: percent(offset) }} />)}
              {todayOffset >= 0 && todayOffset < totalDays && <span className="yt-today" style={{ insetInlineStart: percent(todayOffset + 0.5) }} />}
            </div>
          </div>
        </div>
      </div>

      {approveOpen && isDraft(plan) && approveWindow(plan)}
      {mergeOpen && isDraft(plan) && mergeWindow(plan, mergeOpen.from, mergeOpen.all)}
      {visibleBubble && (
        <div ref={bubbleRef} className="bub" role="dialog" style={{ visibility: 'hidden' }}>
          {visibleBubble}
          {bubbleError && errorLine(bubbleError)}
        </div>
      )}
      <GraphTip control={tipControl} />
    </div>
  );
}

/** The hover card of the graph (a bar, or a drag's line), with a state of its own - see `tipControl`. */
function GraphTip({ control }: { control: React.RefObject<((tip: Tip | null) => void) | null> }) {
  const [tip, setTip] = useState<Tip | null>(null);
  useLayoutEffect(() => {
    control.current = setTip;
    return () => {
      control.current = null;
    };
  }, [control]);
  if (!tip) return null;
  return (
    <div
      className={`location-tip occ-tip${tip.bad ? ' is-bad' : ''}`}
      role="tooltip"
      style={{ top: tip.y + 16, left: Math.max(8, Math.min(tip.x + 14, window.innerWidth - 300)) }}
    >
      {tip.content}
    </div>
  );
}
