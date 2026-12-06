// SharePoint version, "תעסוקה": a new stay ("+") and editing a stay ("עריכה") in a centered window,
// like an event's (user: "לעבוד בתצורה כמו עם מופע, שזה פשוט חלום באמצע המסך"; "1"). The same
// fields, rules and words as the bubbles they replace; the details of a stay, the confirm line of a
// drag and "אי אפשר" stay bubbles (OccupancyBubbles.tsx). Drawn by a plain function of the graph's
// drawing (see OccupancyView).
import type React from 'react';
import { type ReactNode, useEffect, useRef } from 'react';
import { createStay } from './api';
import { confirmClose } from './closing';
import { DateField } from './DateField';
import { addDays, showDate } from './dates';
import type { Bubble } from './OccupancyBubbles';
import {
  clashText, copiedReadOnly, DURATION_LABEL, type DurationKind, durationChoices, END_BEFORE_START, newStayUnits, nextStay, planName,
  quotedSpace, shortDate, STARTS_BEFORE_TODAY, stayChangeProblem, YEAR_CUT, yearEndOf,
} from './occupancyRules';
import { copiedNote, daysOf, daysText, editChanged, editProblem, editUnits, newStayChosen, onBackdrop, rangeDates, stayRange } from './occupancyGraph';
import type { OccupancyView } from './occupancyView';
import type { Stay } from './types';

/**
 * The centered window: its title and ×, over the dimmed page. × closes it at once (as the bubble's
 * did); Escape or a click on the dimmed page closes it too, first asking "לסגור בלי לשמור?" when
 * something was chosen or changed (`dirty`, as an event's form asks). The question is asked on the
 * click itself (a press and its release both on the dimmed page), so no later click is lost to it.
 */
export function StayDialog({ title, dirty, onClose, children }: { title: string; dirty: boolean; onClose: () => void; children: ReactNode }) {
  const ref = useRef<HTMLDialogElement>(null);
  const pressedOutside = useRef(false);

  useEffect(() => {
    const dialog = ref.current;
    if (!dialog || dialog.open) return;
    dialog.showModal();
    // The browser focuses the close button; start in the window's first field instead (as Modal does).
    dialog.querySelector<HTMLElement>('input, select, textarea')?.focus();
  }, []);

  const dismiss = () => confirmClose(dirty, onClose);
  const outside = (e: React.MouseEvent<HTMLDialogElement>) =>
    onBackdrop(e.currentTarget.getBoundingClientRect(), e.clientX, e.clientY, e.target === e.currentTarget);

  return (
    <dialog
      ref={ref}
      className="modal"
      // Escape asks first (a date field's open calendar takes its own Escape, and stops it there).
      onKeyDown={(e) => {
        if (e.key !== 'Escape') return;
        e.preventDefault();
        dismiss();
      }}
      onCancel={(e) => e.preventDefault()}
      // Should the browser close it anyway (some do, on a second Escape), it opens again.
      onClose={() => ref.current?.isConnected && !ref.current.open && ref.current.showModal()}
      onPointerDown={(e) => {
        pressedOutside.current = outside(e);
      }}
      onClick={(e) => {
        const pressed = pressedOutside.current;
        pressedOutside.current = false;
        if (pressed && outside(e)) dismiss();
      }}
    >
      <article>
        <header>
          <h2>{title}</h2>
          <button type="button" className="close" aria-label="סגירה" onClick={onClose}>×</button>
        </header>
        {children}
      </article>
    </dialog>
  );
}

/** The helpers the windows draw with. */
interface DialogParts {
  errorLine: (text: string) => ReactNode;
  swatch: (unitId: string) => ReactNode;
  /** A failed save's message, right above the buttons. */
  saveError: ReactNode;
}
type DialogView = OccupancyView & DialogParts;

/** A list of chips (מסגרות): the chosen one highlighted; a busy one greyed out, with why on hover. */
function unitChips(g: DialogView, chips: { id: string; name: string; busy: string }[], chosen: string, choose: ((id: string) => void) | null) {
  return (
    <div className={`b-units${choose ? '' : ' is-read'}`}>
      {chips.map((chip) => (
        <button
          key={chip.id}
          type="button"
          className={chip.id === chosen ? 'is-on' : undefined}
          aria-pressed={chip.id === chosen}
          disabled={!choose || !!chip.busy}
          title={(choose && chip.busy) || undefined}
          onClick={() => choose?.(chip.id)}
        >
          {g.swatch(chip.id)}{chip.name}
        </button>
      ))}
    </div>
  );
}

const reasonsList = (reasons: string[]) =>
  reasons.length > 0 && <ul className="len-why">{reasons.map((reason) => <li key={reason}>{reason}</li>)}</ul>;

/** "+": a new stay - its first day (after the previous stay, or picked), the מסגרת, then how long. */
function newStayDialog(g: DialogView, b: Extract<Bubble, { kind: 'new' }>) {
  const { spaces, stayById, setBubble, swatch, unitName, errorLine, planStays, stays, plan, units, who, rules, today, busy, save, saveError, year } = g;
  const close = () => setBubble(null);
  const space = spaces.find((one) => one.id === b.spaceId);
  if (!space) {
    return (
      <StayDialog title="שיבוץ חדש" dirty={false} onClose={close}>
        <div className="form stay-dialog"><footer className="actions"><button type="button" onClick={close}>סגירה</button></footer></div>
      </StayDialog>
    );
  }
  const prev = b.prevId ? stayById(b.prevId) : null;
  const update = (changes: Partial<typeof b>) => setBubble({ ...b, ...changes });
  const start = b.start;
  const next = start ? nextStay(stays, plan, space.id, start) : undefined;
  const limit = next ? addDays(next.start, -1) : null;

  // A previous stay: the one right before, or one of an earlier year (the "+" at 1.1 of a gap that opens
  // the year has none right before; only "+ שיבוץ ראשון", in a row with no stay at all, has none).
  const hadPrev = !!prev || planStays.some((stay) => stay.spaceId === space.id);
  // A fixed first day: right after the previous stay, or 1.1 for a gap that opens the year (no previous stay in it).
  const context = (prev || start) && b.pickFrom === null ? (
    <p className="stay-dialog-when">
      מתחיל <b className="dnum">{shortDate(start)}</b>{prev && <> – מיד אחרי {swatch(prev.unitId)}<b>{unitName(prev)}</b></>}
      {limit && <> · המרחב פנוי עד <span className="dnum">{shortDate(limit)}</span></>}
    </p>
  ) : (
    <>
      <p className="stay-dialog-when">
        {hadPrev ? 'השיבוץ הקודם כבר הסתיים – בוחרים תאריך התחלה, מהיום והלאה.' : 'אין שיבוץ קודם במרחב – בוחרים תאריך התחלה.'}
      </p>
      <div className="sd-step sd-start">
        <DateField label="מתאריך" value={start} min={b.pickFrom || undefined} onChange={(value) => update({ start: value, unitId: '', length: '', end: '' })} />
      </div>
    </>
  );

  let body: ReactNode = null;
  let end = '';
  let problem = '';
  let hint = '';
  /** The length chosen was cut at 31.12 (see YEAR_CUT). */
  let cutAtYear = false;
  if (start) {
    const occupied = planStays.find((stay) => stay.spaceId === space.id && stay.start <= start && stay.end >= start);
    if (b.pickFrom !== null && b.pickFrom && start < b.pickFrom) problem = STARTS_BEFORE_TODAY;
    else if (occupied) problem = clashText({ kind: 'space', stay: occupied }, units, spaces);
    else {
      const chips = newStayUnits(who, rules, stays, plan, space.id, start);
      const free = chips.filter((chip) => !chip.busy).length;
      const choices = b.unitId ? durationChoices(stays, plan, space.id, b.unitId, start, units, spaces) : [];
      const chosen = choices.find((choice) => choice.kind === b.length);
      end = b.length === 'other' ? b.end : chosen?.end ?? '';
      // A stay never runs past 31.12 of its year: a length (or a typed end) that would is cut there, and says so.
      let yearCut = !!chosen?.yearCut;
      if (b.length === 'other' && end) {
        if (end < start) problem = END_BEFORE_START;
        else if (limit && end > limit) problem = `אפשר עד ${shortDate(limit)} – ב־${shortDate(next!.start)} נכנסת ${unitName(next!)}.`;
        else if (end > yearEndOf(start)) {
          end = yearEndOf(start);
          yearCut = true;
        }
      }
      cutAtYear = yearCut;
      if (end && !problem) {
        problem = stayChangeProblem(who, rules, stays, [{ before: null, after: { id: '(new)', plan, spaceId: space.id, unitId: b.unitId, start, end } }], today);
      }
      if (free) hint = !b.unitId ? 'בוחרים מסגרת ואורך' : !end ? 'בוחרים אורך' : '';
      const lengths = b.unitId
        ? choices.map((choice) => (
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
        ))
        : (['weeks7', 'months4'] as DurationKind[]).map((kind) => <button key={kind} type="button" disabled>{DURATION_LABEL[kind]}</button>);
      body = (
        <>
          <div className="sd-step">
            <span className="b-lbl">1. מי נכנסת? (מ־{shortDate(start)}; תפוסות באפור)</span>
            {chips.length > 0 && unitChips(g, chips, b.unitId, (unitId) => update({ unitId, length: '', end: '' }))}
            {reasonsList(chips.filter((chip) => chip.busy).map((chip) => chip.busy))}
            {!free && <p className="b-empty">אין מסגרת פנויה ב־{shortDate(start)}.</p>}
          </div>
          {free > 0 && (
            <div className="sd-step">
              <div className="len-pick">
                <span className="len-l">2. כמה זמן? <span className="req">*</span></span>
                <div className="segmented len-seg" role="group" aria-label="אורך השיבוץ">
                  {lengths}
                  <button type="button" aria-pressed={b.length === 'other'} disabled={!b.unitId} onClick={() => update({ length: 'other', end: '' })}>אחר</button>
                </div>
                {/* The red "*" is drawn after the label by the stylesheet (.sd-end). */}
                {b.length === 'other' && (
                  <div className="sd-end">
                    {/* A typed end past 31.12 shows the cut day itself, so the field, the summary and the saved stay agree. */}
                    <DateField label="עד תאריך" value={cutAtYear ? end : b.end} min={start} max={yearEndOf(start)} openOn={start} required onChange={(value) => update({ end: value })} />
                  </div>
                )}
              </div>
              {reasonsList(choices.filter((choice) => choice.disabled).map((choice) => choice.disabled))}
              {chosen?.cut && next && <p className="len-cut">קוצר עד {shortDate(chosen.end)} – ב־{shortDate(next.start)} נכנסת {unitName(next)}.</p>}
              {cutAtYear && !problem && <p className="len-cut">{YEAR_CUT(Number(start.slice(0, 4)))}</p>}
            </div>
          )}
          {end && !problem && (
            <p className="b-out sd-sum">
              {swatch(b.unitId)}<b>{unitName({ unitId: b.unitId })}</b> · <span className="dnum">{rangeDates({ start, end }, year)}</span> · {daysText(daysOf({ start, end }))}
            </p>
          )}
        </>
      );
    }
  }
  const ready = !!start && !!end && !problem;
  return (
    <StayDialog title={`שיבוץ חדש ב${quotedSpace(space.name)}`} dirty={newStayChosen(b)} onClose={close}>
      <div className="form stay-dialog">
        <div className="sd-body">
          {context}
          {body}
        </div>
        {problem && errorLine(problem)}
        {saveError}
        <footer className="actions">
          <button
            type="button"
            className="primary"
            disabled={!ready || busy}
            onClick={() => void save(() => createStay({ plan, spaceId: space.id, unitId: b.unitId, start, end }))}
          >
            שמירה
          </button>
          <button type="button" onClick={close}>ביטול</button>
          {hint && <span className="b-hint">{hint}</span>}
        </footer>
      </div>
    </StayDialog>
  );
}

/** A date shown in a read-only window, in the look of a date field. */
const readDate = (label: string, value: string) => (
  <div className="typed-field">
    <label>{label}</label>
    <div className="date-field-box"><input dir="ltr" className="typed-input" value={showDate(value)} disabled readOnly /></div>
  </div>
);

/**
 * "עריכה": the stay's מסגרת (chips; one elsewhere on those days greyed out, with why) and its days
 * (the end never in a later year than the start - CROSSES_YEAR); a clash or a rule blocks it with a red line; otherwise a confirm
 * block lists what changes ("(היה …)"), and "שמירה" saves it. The same rules as a drag (stayChangeProblem).
 * A read-only copy (an editor of draft B or C, see copiedReadOnly) is shown with "סגירה" only.
 */
function editStayDialog(g: DialogView, b: Extract<Bubble, { kind: 'edit' }>) {
  const { stayById, setBubble, who, rules, stays, today, errorLine, busy, saveEdit, unitName, year, spaceName, swatch, admin, saveError } = g;
  const close = () => setBubble(null);
  const stay: Stay | undefined = stayById(b.stayId);
  if (!stay) {
    return (
      <StayDialog title="השיבוץ לא נמצא" dirty={false} onClose={close}>
        <div className="form stay-dialog"><footer className="actions"><button type="button" onClick={close}>סגירה</button></footer></div>
      </StayDialog>
    );
  }
  const title = `עריכת שיבוץ ב${quotedSpace(spaceName(stay.spaceId))}`;
  const context = (
    <p className="stay-dialog-when">
      {swatch(stay.unitId)}<b>{unitName(stay)}</b> · {spaceName(stay.spaceId)} · <span className="dnum">{stayRange(stay, year)}</span>
      {stay.copiedFrom && <> · <span className="src-tag">מ{planName(stay.copiedFrom)}</span></>}
    </p>
  );
  const chips = editUnits(who, rules, stays, stay, b);
  if (copiedReadOnly(stay, who)) {
    return (
      <StayDialog title={title} dirty={false} onClose={close}>
        <div className="form stay-dialog">
          <div className="sd-body">
            {context}
            <div className="sd-step">
              <span className="b-lbl">מסגרת</span>
              {unitChips(g, chips, stay.unitId, null)}
            </div>
            <div className="b-dates">
              {readDate('מתאריך', stay.start)}
              {readDate('עד תאריך', stay.end)}
            </div>
          </div>
          <p className="read-note">{copiedNote(stay, admin)}</p>
          <footer className="actions"><button type="button" onClick={close}>סגירה</button></footer>
        </div>
      </StayDialog>
    );
  }
  const update = (changes: Partial<typeof b>) => setBubble({ ...b, ...changes });
  const back = () => setBubble({ kind: 'details', stayId: stay.id, asking: false });
  const problem = editProblem(who, rules, stays, stay, b, today);
  const changed = editChanged(stay, b);
  const datesValid = !!b.start && !!b.end && b.end >= b.start;
  const datesChanged = b.start !== stay.start || b.end !== stay.end;
  return (
    <StayDialog title={title} dirty={changed} onClose={close}>
      <div className="form stay-dialog">
        {/* The body scrolls in a low window; the title, the confirm box and the buttons stay in view. */}
        <div className="sd-body">
          {context}
          <div className="sd-step">
            <span className="b-lbl">מסגרת</span>
            {unitChips(g, chips, b.unitId, (unitId) => update({ unitId }))}
            {reasonsList(chips.filter((chip) => chip.busy).map((chip) => chip.busy))}
          </div>
          <div className="b-dates">
            <DateField label="מתאריך" value={b.start} required openOn={stay.start} onChange={(start) => update({ start })} />
            {/* Never into the next year (a stay ends by 31.12 of the year it starts in). */}
            <DateField
              label="עד תאריך"
              value={b.end}
              required
              min={b.start || undefined}
              max={yearEndOf(b.start || stay.start)}
              openOn={b.start || stay.end}
              onChange={(end) => update({ end })}
            />
          </div>
          {/* What it will be - hidden while "לשמור את השינוי?" says it. */}
          {datesValid && (problem || !changed) && (
            <p className="b-out">
              {swatch(b.unitId)}<b>{unitName({ unitId: b.unitId })}</b> · <span className="dnum">{stayRange(b, year)}</span> · {daysText(daysOf(b))}
            </p>
          )}
        </div>
        {problem && errorLine(problem)}
        {!problem && changed && (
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
          </div>
        )}
        {saveError}
        <footer className="actions">
          <button
            type="button"
            className="primary"
            disabled={!!problem || !changed || busy}
            title={!problem && !changed ? 'לא שונה דבר' : undefined}
            onClick={() => saveEdit(stay, b)}
          >
            שמירה
          </button>
          <button type="button" onClick={back}>ביטול</button>
          {!problem && !changed && <span className="b-hint">משנים מסגרת או תאריכים</span>}
        </footer>
      </div>
    </StayDialog>
  );
}

/** The window open now - a new stay or an edit - or null (the other bubbles: see bubbleContent). */
export function stayDialog(view: OccupancyView, saveFailed: string | null, errorLine: (text: string) => ReactNode) {
  const { bubble, colorOf } = view;
  if (bubble?.kind !== 'new' && bubble?.kind !== 'edit') return null;
  const swatch = (unitId: string) => <span className="swatch" style={{ background: colorOf(unitId) }} />;
  const g: DialogView = { ...view, errorLine, swatch, saveError: saveFailed && errorLine(saveFailed) };
  // A new key per stay or "+", so a window opened for another one starts afresh.
  return bubble.kind === 'new'
    ? <div key={`new${bubble.spaceId}${bubble.prevId ?? ''}`}>{newStayDialog(g, bubble)}</div>
    : <div key={`edit${bubble.stayId}`}>{editStayDialog(g, bubble)}</div>;
}
