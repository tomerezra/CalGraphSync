// SharePoint version, "תעסוקה": the bubbles of the occupancy graph - a stay's details, the confirm line
// of a drag (or of a typed date) and "אי אפשר" - where each one stands, and how it closes. A new stay
// and editing a stay open in a centered window instead (OccupancyStayDialog.tsx), kept in the same
// state. Drawn by plain functions of the graph's drawing (see OccupancyView).
import { type ReactNode, type RefObject, useEffect, useLayoutEffect, useRef } from 'react';
import { deleteStay } from './api';
import { DateField } from './DateField';
import { addDays, showDateRange } from './dates';
import { APPROVED, copiedReadOnly, type DurationKind, placementProblem, planName, quotedSpace, timeProblem } from './occupancyRules';
import { copiedNote, dayIn, daysOf, daysText, type Gesture, gestureChanges, gestureRange } from './occupancyGraph';
import type { OccupancyView } from './occupancyView';
import type { Stay } from './types';

export type Bubble =
  | { kind: 'details'; stayId: string; asking: boolean }
  /** "+": the new-stay window (OccupancyStayDialog.tsx). */
  | {
    kind: 'new'; spaceId: string; prevId: string | null;
    /** The first day: the day after the previous stay, or picked ('' until then; `pickFrom` - the earliest offered). */
    start: string; pickFrom: string | null;
    unitId: string; length: DurationKind | 'other' | ''; end: string;
  }
  | { kind: 'confirm'; gesture: Gesture }
  /** "עריכה" in a stay's details, in a window (OccupancyStayDialog.tsx): its מסגרת and days as chosen so far. */
  | { kind: 'edit'; stayId: string; unitId: string; start: string; end: string }
  | { kind: 'blocked'; text: string; spaceId: string; start: string; end: string };

/** A red line under a bubble or a window (an error). */
export const errorLine = (text: string) => <p className="b-err" role="alert">{text}</p>;

/** Whether the bubble open now is one of the windows (a new stay, an edit), which close on their own (StayDialog). */
export const inWindow = (bubble: Bubble | null) => bubble?.kind === 'new' || bubble?.kind === 'edit';

export function useBubbleDismiss(
  bubble: Bubble | null,
  bubbleRef: RefObject<HTMLDivElement | null>,
  setBubble: (next: Bubble | null) => void,
) {
  // A press outside the bubble, or Escape, closes it (nothing is chosen in a bubble, so nothing is asked).
  // The windows of a new stay and of an edit close on their own (StayDialog), asking first.
  useEffect(() => {
    if (!bubble || inWindow(bubble)) return;
    const outside = (e: PointerEvent) => {
      if (!bubbleRef.current || bubbleRef.current.contains(e.target as Node)) return;
      setBubble(null);
    };
    const escape = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setBubble(null);
    };
    document.addEventListener('pointerdown', outside, { capture: true });
    document.addEventListener('keydown', escape);
    return () => {
      document.removeEventListener('pointerdown', outside, { capture: true });
      document.removeEventListener('keydown', escape);
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [bubble]);
}

/**
 * Places the bubble: under its place in the graph (above it when there is no room below), inside the
 * graph's area - after every drawing, and on scrolling the graph. Returns the graph's scroll handler.
 */
export function useBubblePlacement({ bubble, stayById, from, to, totalDays, offsetOf, rootRef, bubbleRef }: {
  bubble: Bubble | null;
  stayById: (id: string) => Stay | undefined;
  from: string;
  to: string;
  totalDays: number;
  offsetOf: (date: string) => number;
  rootRef: RefObject<HTMLDivElement | null>;
  bubbleRef: RefObject<HTMLDivElement | null>;
}) {
  function bubbleAnchor(): { spaceId: string; start: string; end: string } | null {
    if (!bubble || inWindow(bubble)) return null;
    if (bubble.kind === 'details') {
      const stay = stayById(bubble.stayId);
      return stay ? { spaceId: stay.spaceId, start: stay.start, end: stay.end } : null;
    }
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

  // Under its place in the graph (above it when there is no room below), inside the graph's area.
  // After every drawing, and on scrolling the graph (once per frame, without drawing it again).
  function placeBubble() {
    const element = bubbleRef.current;
    const root = rootRef.current;
    if (!element || !root) return;
    const anchor = bubbleAnchor();
    const box = root.getBoundingClientRect();
    const barElement = bubble?.kind === 'details' ? root.querySelector(`.occ-bar[data-stay="${CSS.escape(bubble.stayId)}"]`) : null;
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
    const above = y + height > box.height - 8 && top - box.top - height - 8 > 0;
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
  return onGraphScroll;
}

/** The helpers each bubble's content draws with. */
interface BubbleParts {
  head: (title: ReactNode) => ReactNode;
  errorLine: (text: string) => ReactNode;
  /** " (היה …)" after a new value - nothing when it is the same as the new one. */
  was: (old: string, now: string) => ReactNode;
  swatch: (unitId: string) => ReactNode;
}
type BubbleView = OccupancyView & BubbleParts;

function detailsContent(g: BubbleView, stay: Stay, asking: boolean) {
  const { spaceOf, canChange, who, today, admin, user, plan, editable, rules, busy, save, setBubble, unitName, swatch, units } = g;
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

function confirmContent(g: BubbleView, gesture: Gesture) {
  const { gestureProblem, setBubble, stayById, head, spaceName, unitName, was, errorLine, busy, saveGesture, planStays, year } = g;
  const day = (date: string) => dayIn(date, year);
  const problem = gestureProblem(gesture);
  const changes = gestureChanges(planStays, gesture);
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
        <b>{unitName(first)}</b> עד <b className="dnum">{day(addDays(gesture.date, -1))}</b>{was(day(first.end), day(addDays(gesture.date, -1)))}
        <br />
        <b>{unitName(second)}</b> מ־<b className="dnum">{day(gesture.date)}</b>{was(day(second.start), day(gesture.date))}
      </p>
    );
  } else if (gesture.type === 'move') {
    const stay = stayById(gesture.id);
    if (!stay) return head('השיבוץ לא נמצא');
    title = 'העברה למרחב אחר';
    line = (
      <p>
        להעביר את <b>{unitName(stay)}</b> ל<b>{quotedSpace(spaceName(gesture.spaceId))}</b>: <span className="dnum">{gestureRange(gesture, year)}</span>
        <span className="muted"> (היה {quotedSpace(spaceName(stay.spaceId))} <span className="dnum">{gestureRange(stay, year)}</span>)</span>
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
          <b>{unitName(stay)}</b> עד <b className="dnum">{day(gesture.end)}</b>{was(day(stay.end), day(gesture.end))} · {daysText(daysOf({ start: stay.start, end: gesture.end }))}
        </p>
      );
    } else {
      field = <DateField label="מתאריך" value={gesture.start} openOn={stay.start} onChange={(start) => start && update({ ...gesture, start })} />;
      line = (
        <p>
          <b>{unitName(stay)}</b> מ־<b className="dnum">{day(gesture.start)}</b>{was(day(stay.start), day(gesture.start))} · {daysText(daysOf({ start: gesture.start, end: stay.end }))}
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
              {/* A typed date left as it was changes nothing: nothing to confirm. */}
              <button
                type="button"
                className="primary"
                disabled={busy || !changes}
                title={changes ? undefined : 'לא שונה דבר'}
                onClick={() => saveGesture(gesture)}
              >
                אישור
              </button>
              <button type="button" onClick={() => setBubble(null)}>ביטול</button>
            </div>
          </div>
        )}
      </div>
    </>
  );
}

/** The content of the bubble open now, or null. */
export function bubbleContent(view: OccupancyView) {
  const { bubble, setBubble, stayById, colorOf } = view;
  const head = (title: ReactNode) => (
    <div className="b-head">
      <b>{title}</b>
      <button type="button" className="close" aria-label="סגירה" onClick={() => setBubble(null)}>×</button>
    </div>
  );
  const was = (old: string, now: string) => old !== now && <span className="muted"> (היה <span className="dnum">{old}</span>)</span>;
  const swatch = (unitId: string) => <span className="swatch" style={{ background: colorOf(unitId) }} />;
  const g: BubbleView = { ...view, head, errorLine, was, swatch };
  if (!bubble) return null;
  if (bubble.kind === 'details') {
    const stay = stayById(bubble.stayId);
    return stay ? detailsContent(g, stay, bubble.asking) : null;
  }
  if (inWindow(bubble)) return null;
  if (bubble.kind === 'confirm') return confirmContent(g, bubble.gesture);
  return (
    <>
      {head('אי אפשר')}
      {errorLine(bubble.text)}
      <p className="b-hint">השיבוץ חזר למקומו.</p>
    </>
  );
}
