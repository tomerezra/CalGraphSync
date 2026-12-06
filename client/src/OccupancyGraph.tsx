// SharePoint version, "תעסוקה": the occupancy graph inside "גרף שנתי" (the switch "מופעים | תעסוקה").
// One row per space, a year at a time; the bars are the stays of the plan chosen - the approved plan
// (read only for everyone) or a draft (logged-in users only). In a draft the user may edit, the
// stays are changed by gestures: "+" for a new stay, dragging the border between two bars (a
// handover), an end of a bar, or a bar to another row; each drag ends in a confirm line. What may be
// saved is checked by stayChangeProblem (occupancyRules.ts), the same check the site makes on saving.
import type React from 'react';
import { type ReactNode, useEffect, useMemo, useRef, useState } from 'react';
import {
  approveDraftPlan, copyIntoDraft, fetchOccupancyColumns, fetchSpaces, fetchStays, handOverStays, type OccupancyColumn,
  resetDraftPlan, splitYearStays, updateStay,
} from './api';
import { safeColor } from './colors';
import { addDays, israelIsoDate } from './dates';
import { message } from './helpers';
import { classificationAllows } from './locationRules';
import { type Bubble, bubbleContent, errorLine, inWindow, useBubbleDismiss, useBubblePlacement } from './OccupancyBubbles';
import { approveWindow, mergeWindow } from './OccupancyPlanWindows';
import { graphToolbar, planNotes } from './OccupancyPlanBar';
import { holidaysKey, poshKey, readPosh, readShowHolidays } from './occupancyPrefs';
import { nameChip, row } from './OccupancyRows';
import { stayDialog } from './OccupancyStayDialog';
import {
  APPROVED, compareToApproved, copiedReadOnly, crossesYear, DRAFTS, draftOwner, END_BEFORE_START,
  type Hole, holes, idsOnce, inPlanYear, isDraft, mayEditPlan, mergePlan, occupancyColorsOf, planMarks,
  poshLightsOf, quotedSpace, placeableUnits, placementProblem, shortDate,
  spaceNameOf, stayChangeProblem, stayUnitName,
} from './occupancyRules';
import {
  applyGesture, approveBlock, compareView, copiedSources, dayIn, dayNumber, daysOf, daysText,
  type DraftAsk, draftDoneText, draftTools, type Gesture, gestureRange, holeKey, mergeDoneText,
  newStayStart, pastYearProblem, type PlusSpot, savedElsewhereText,
  spanOf, stackedMarks, yearPeriod,
} from './occupancyGraph';
import { GraphTip, type Tip } from './OccupancyTip';
import type { OccupancyView } from './occupancyView';
import { cellBoundaries, monthCells, periodWeeks } from './timelineRows';
import { GraphHead, GraphLines } from './TimelineNav';
import { ADMIN, type Draft, type Plan, type SiteSettings, type Space, type Stay, type Unit, type User } from './types';
import { type Drag, type DragLive, useStayDrag } from './useStayDrag';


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

const EMPTY_COLUMNS = { holidays: [] as OccupancyColumn[], marked: [] as OccupancyColumn[] };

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

  // Another year on screen: a confirm line or window of the year before goes (it would act on the new one).
  useEffect(() => {
    setAsk(null);
    setApproveOpen(false);
    setMergeOpen(null);
    setPlanError(null);
  }, [year]);

  // The one-time split of the stays that cross the year (user, "1"; see splitYearStays): asked by an
  // administrator's graph when it finds such a stay, once per graph; the stays, the calendar and
  // "שינויים אחרונים" are then loaded again.
  const splitAsked = useRef(false);
  useEffect(() => {
    if (!admin || splitAsked.current || !stays.some(crossesYear)) return;
    splitAsked.current = true;
    splitYearStays().then(
      ({ split }) => {
        if (!split) return;
        setReloadKey((key) => key + 1);
        onChanged?.();
      },
      (error) => onError(message(error, 'פיצול השיבוצים שחצו שנה נכשל')),
    );
  }, [admin, stays, onChanged, onError]);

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
  // The whole-draft actions act on the year on screen only (user: "אני צריך שתהיה הפרדה מלאה בין שנה לשנה").
  const yearStays = useMemo(() => planStays.filter(inPlanYear(year)), [planStays, year]);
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
  // The window listeners of a drag read the latest of everything through this - the drag's line too,
  // so it names the spaces and מסגרות as loaded now, not as on the first drawing.
  const live = useRef({} as DragLive);
  const rootRef = useRef<HTMLDivElement>(null);
  const { drag, dragRef, startDrag } = useStayDrag({ live, rootRef, setTip, setBubble, suppressClick, hoverFrame });
  const [flash, setFlash] = useState<string | null>(null);
  useEffect(() => {
    if (!flash) return;
    const timer = setTimeout(() => setFlash(null), 2800);
    return () => clearTimeout(timer);
  }, [flash]);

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

  live.current = { planStays, from, to, totalDays, gestureProblem, yearProblem, dragTip, plan, stays };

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
    // The dates and ranges in .dnum: they never break across two lines.
    if (gesture.type === 'border') {
      return <><b>החלפה</b>{unitName(first)} עד <span className="dnum">{dayIn(first.end, year)}</span> · {unitName(second)} מ־<span className="dnum">{dayIn(second.start, year)}</span></>;
    }
    if (gesture.type === 'end') return <>{unitName(first)} עד <span className="dnum">{dayIn(first.end, year)}</span> · {daysText(daysOf(first))}</>;
    if (gesture.type === 'start') return <>{unitName(first)} מ־<span className="dnum">{dayIn(first.start, year)}</span> · {daysText(daysOf(first))}</>;
    return (
      <>
        העברה ל{quotedSpace(spaceName(gesture.spaceId))} · <span className="dnum">{gestureRange(gesture, year)}</span> · {gesture.fitted ? 'ממלא את הרווח' : 'אחרי השיבוץ האחרון'}
      </>
    );
  }

  useBubbleDismiss(bubble, bubbleRef, setBubble);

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
  const comparison = useMemo(() => (isDraft(plan) ? compareToApproved(stays, plan, year) : null), [stays, plan, year]);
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
      if (action === 'approve') ({ changed } = await approveDraftPlan(draft, planMarks(stays, [draft, APPROVED]), year));
      else if (action === 'reset') await resetDraftPlan(draft, planMarks(stays, [draft]), year);
      else ({ changed } = await copyIntoDraft(draft, APPROVED, planMarks(stays, [draft, APPROVED]), year));
      setAsk(null);
      setApproveOpen(false);
      // An approval that changed nothing stays on the draft, and says so.
      const approved = action === 'approve' && changed;
      if (approved) {
        setPlan(APPROVED);
        onChanged?.();
      }
      setDone({ plan: approved ? APPROVED : draft, text: draftDoneText(action, draft, changed, year) });
    } catch (error) {
      setPlanError(message(error, 'הפעולה נכשלה'));
    } finally {
      setBusy(false);
      setReloadKey((key) => key + 1);
    }
  }

  /** "העתק מהמאושרת" into a draft with no stays in the year on screen replaces nothing: it is made at once, without a confirm line. */
  function openAsk(next: DraftAsk) {
    setDone(null);
    setPlanError(null);
    setMergeOpen(null);
    if (next === 'copy' && !yearStays.length) void runPlanAction('copy');
    else setAsk(next);
  }

  /**
   * The copy of another draft's part into this one, as the screen's data would give it (the site
   * works it out again on saving, and refuses when either draft changed since): null with no owner.
   */
  const mergePreview = useMemo(() => {
    if (!mergeOpen || !isDraft(plan) || !draftOwner(settings, units, mergeOpen.from)) return null;
    return mergePlan(stays, units, settings, mergeOpen.from, plan, idsOnce(() => `(new)${Math.random()}`), { now: '', by: '' }, year);
  }, [mergeOpen, plan, stays, units, settings, year]);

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
      const outcome = await copyIntoDraft(draft, from, planMarks(stays, [draft, from]), year);
      setMergeOpen(null);
      setDone({ plan: draft, text: mergeDoneText(from, draft, outcome, year) });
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

  const months = monthCells(year, Array.from({ length: 12 }, (_, index) => index + 1));
  const monthLines = cellBoundaries(months);
  const weeks = useMemo(() => periodWeeks(from, to), [from, to]);
  const todayOffset = offsetOf(today);
  const holidays = showHolidays ? columns.holidays : [];
  const gapsOf = useMemo(() => holes(stays, plan, year), [stays, plan, year]);
  const stacked = useMemo(() => stackedMarks(compared?.ghosts ?? [], gapsOf), [compared, gapsOf]);

  function openPlus(space: Space, spot: PlusSpot) {
    const { start, pickFrom } = newStayStart(spot, today, admin);
    setBubble({ kind: 'new', spaceId: space.id, prevId: spot.prev?.id ?? null, start: start ?? '', pickFrom: start ? null : pickFrom, unitId: '', length: '', end: '' });
  }

  // The width of the rows' track on screen (px), kept as the window or the text size changes: a gap
  // too narrow for the "+" inside it gets the small round "+" over it instead (see plusPlace).
  const [trackWidth, setTrackWidth] = useState(0);
  useEffect(() => {
    const track = rootRef.current?.querySelector('.yt-pinned .yt-track');
    if (!track) return;
    const observer = new ResizeObserver(() => setTrackWidth(track.getBoundingClientRect().width));
    observer.observe(track);
    return () => observer.disconnect();
  }, []);

  const columnStyle = (column: OccupancyColumn) => {
    const span = spanOf({ start: column.startDate, end: column.endDate }, from, totalDays);
    return span ? { insetInlineStart: `${span.start}%`, width: `${span.width}%` } : null;
  };

  const onGraphScroll = useBubblePlacement({ bubble, stayById, from, to, totalDays, offsetOf, rootRef, bubbleRef });

  // ---------- the plan switch and the notes ----------

  const plans: Plan[] = user ? [APPROVED, ...DRAFTS] : [APPROVED];
  const draftOwnerName = (draft: Plan) => (draft === 'A' ? 'מנהל המערכת' : draftOwner(settings, units, draft)?.name ?? 'מנהל המערכת');
  const myDraft = admin ? 'A' : DRAFTS.find((draft) => draft !== 'A' && mayEditPlan(who, units, settings, draft));
  const anyInYear = planStays.some((stay) => stay.end >= from && stay.start <= to);
  // Why the draft cannot be approved now (an empty draft), or "".
  const approveBlocked = tools.approve ? approveBlock(stays, plan, year) : '';
  // The drafts this one holds copies of, for the legend above the graph.
  const sources = copiedSources(stays, plan, admin);

  const view: OccupancyView = {
    units, spaces, stays, planStays, yearStays, shownStays, settings, user, who, admin, plan, editable, rules, today, year, month, from, to, totalDays,
    modeSwitch, onMonthChange,
    unitName, spaceName, colorOf, spaceLight, spaceById, spaceOf, stayById, stayIndex, canChange, canAddIn, gestureProblem,
    bubble, setBubble, busy, save, saveEdit, saveGesture, openPlus, trackWidth,
    drag, dragRef, startDrag, suppressClick, setTip, tipControl, hoverFrame, hoverNext, shownGesture, previewIds, previewBad, noRoomSpace, flash,
    percent, offsetOf, inYear, barStyle, compared, stacked, gapsOf, holeFlash, posh, choosePosh, showHolidays, flipHolidays,
    tools, comparison, compare, setCompare, compareOn, ask, setAsk, approveOpen, setApproveOpen, planError, setPlanError, done, setDone,
    runPlanAction, openAsk, openMerge, runMerge, setMergeOpen, mergePreview, jumpToStay, jumpToHole, choosePlan, plans, draftOwnerName, myDraft,
    approveBlocked, sources,
  };
  const visibleBubble = bubbleContent(view);
  const openWindow = stayDialog(view, bubbleError, errorLine);

  return (
    <div ref={rootRef} className={`yt occ-view${isDraft(plan) ? ' is-draft' : ''}${posh ? ' is-posh' : ''}`}>
      {graphToolbar(view)}

      {planNotes(view)}

      <div className="yt-scroll" onScroll={onGraphScroll}>
        <div className="yt-grid yt-zoom-year" style={{ '--label-width': '170px' } as React.CSSProperties}>
          <div className="yt-pinned">
            <GraphHead label="מרחב" cells={months} weeks={weeks} zoom="year" percent={percent} />
          </div>
          <div className="yt-rest yt-block">
            {holidays.length > 0 && (
              <div className="yt-row yt-names">
                <div className="yt-label"><span className="swatch sw-hol" />חגים</div>
                <div className="yt-track">{holidays.map((column) => nameChip(view, column, 'hol'))}</div>
              </div>
            )}
            {columns.marked.length > 0 && (
              <div className="yt-row yt-names">
                <div className="yt-label"><span className="swatch sw-evt" />מופעים</div>
                <div className="yt-track">{columns.marked.map((column) => nameChip(view, column, 'evt'))}</div>
              </div>
            )}
            {spaces.map((space, index) => row(view, space, index === 0))}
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
              <GraphLines boundaries={monthLines} todayOffset={todayOffset} totalDays={totalDays} percent={percent} />
            </div>
          </div>
        </div>
      </div>

      {approveOpen && isDraft(plan) && approveWindow(view, plan)}
      {mergeOpen && isDraft(plan) && mergeWindow(view, plan, mergeOpen.from, mergeOpen.all)}
      {openWindow}
      {visibleBubble && !inWindow(bubble) && (
        <div ref={bubbleRef} className="bub" role="dialog" style={{ visibility: 'hidden' }}>
          {visibleBubble}
          {bubbleError && errorLine(bubbleError)}
        </div>
      )}
      <GraphTip control={tipControl} />
    </div>
  );
}
