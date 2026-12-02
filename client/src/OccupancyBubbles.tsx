// SharePoint version, "תעסוקה": the bubbles of the occupancy graph - a stay's details, a new stay,
// editing a stay, the confirm line of a drag (or of a typed date) and "אי אפשר" - where each one
// stands, and how it closes. Drawn by plain functions of the graph's drawing (see OccupancyView).
import { type ReactNode, type RefObject, useEffect, useLayoutEffect, useRef } from 'react';
import { createStay, deleteStay } from './api';
import { confirmClose } from './closing';
import { DateField } from './DateField';
import { addDays, showDateRange } from './dates';
import {
  APPROVED, clashText, copiedReadOnly, durationChoices, type DurationKind, END_BEFORE_START, freeUnits, nextStay, placementProblem, planName,
  quotedSpace, shortDate, STARTS_BEFORE_TODAY, stayChangeProblem, timeProblem,
} from './occupancyRules';
import { copiedNote, daysOf, daysText, editChanged, editProblem, editUnits, type Gesture, newStayChosen, stayRange } from './occupancyGraph';
import type { OccupancyView } from './occupancyView';
import type { Stay } from './types';

export type Bubble =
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

/** A red line under a bubble or a window (an error). */
export const errorLine = (text: string) => <p className="b-err" role="alert">{text}</p>;

export function useBubbleDismiss(
  bubble: Bubble | null,
  stayIndex: Map<string, Stay>,
  bubbleRef: RefObject<HTMLDivElement | null>,
  setBubble: (next: Bubble | null) => void,
) {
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
  return onGraphScroll;
}

/** The helpers each bubble's content draws with. */
interface BubbleParts {
  head: (title: ReactNode) => ReactNode;
  errorLine: (text: string) => ReactNode;
  was: (text: string) => ReactNode;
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

function newContent(g: BubbleView, b: Extract<Bubble, { kind: 'new' }>) {
  const { spaces, stayById, setBubble, swatch, unitName, head, errorLine, planStays, stays, plan, units, who, rules, today, busy, save } = g;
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
function editContent(g: BubbleView, b: Extract<Bubble, { kind: 'edit' }>) {
  const { stayById, head, setBubble, who, rules, stays, today, errorLine, busy, saveEdit, unitName, year, spaceName, swatch } = g;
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

function confirmContent(g: BubbleView, gesture: Gesture) {
  const { gestureProblem, setBubble, stayById, head, spaceName, unitName, was, errorLine, busy, saveGesture } = g;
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

/** The content of the bubble open now, or null. */
export function bubbleContent(view: OccupancyView) {
  const { bubble, setBubble, stayById, colorOf } = view;
  const head = (title: ReactNode) => (
    <div className="b-head">
      <b>{title}</b>
      <button type="button" className="close" aria-label="סגירה" onClick={() => setBubble(null)}>×</button>
    </div>
  );
  const was = (text: string) => <span className="muted"> (היה <span className="dnum">{text}</span>)</span>;
  const swatch = (unitId: string) => <span className="swatch" style={{ background: colorOf(unitId) }} />;
  const g: BubbleView = { ...view, head, errorLine, was, swatch };
  if (!bubble) return null;
  if (bubble.kind === 'details') {
    const stay = stayById(bubble.stayId);
    return stay ? detailsContent(g, stay, bubble.asking) : null;
  }
  if (bubble.kind === 'new') return newContent(g, bubble);
  if (bubble.kind === 'edit') return editContent(g, bubble);
  if (bubble.kind === 'confirm') return confirmContent(g, bubble.gesture);
  return (
    <>
      {head('אי אפשר')}
      {errorLine(bubble.text)}
      <p className="b-hint">השיבוץ חזר למקומו.</p>
    </>
  );
}
