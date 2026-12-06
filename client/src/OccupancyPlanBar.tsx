// SharePoint version, "תעסוקה": the toolbar of the occupancy graph (the switch, the plans, the year's
// arrows, "רגיל | פו״ש" and "הצגת חגים") and the rows under it (the approved plan's note or the draft
// row with its tools, the confirm line, the legends and the drag hint). Drawn by plain functions of
// the graph's drawing (see OccupancyView).
import { shiftMonth } from './dates';
import { currentMonth } from './filters';
import { errorLine } from './OccupancyBubbles';
import { compareSummary, draftAskText, planLabel, planUpdated, withYear } from './occupancyGraph';
import { APPROVED, DRAFT_LETTER, draftOwner, isDraft, NO_DRAFT_OWNER, planName, POSH_COLORS, POSH_LABEL, type PoshLight } from './occupancyRules';
import type { OccupancyView } from './occupancyView';
import { PeriodNav } from './TimelineNav';
import type { Draft } from './types';

/** The three lights of "פו״ש", in the order of the legend. */
const POSH_LIGHTS: PoshLight[] = ['green', 'orange', 'red'];

/** The toolbar: the switch "מופעים | תעסוקה", the plans, the year and its arrows, and the look. */
export function graphToolbar(g: OccupancyView) {
  const { modeSwitch, user, plans, plan, choosePlan, settings, units, stays, onMonthChange, month, year, posh, choosePosh, showHolidays, flipHolidays } = g;
  return (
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
                {/* A draft's stamp is of the year on screen ("ריקה" when it has no stays in it). */}
                <small className="upd">{option === APPROVED ? 'בתוקף' : planUpdated(stays, option, Date.now(), year)}</small>
              </button>
            ))}
          </div>
        )}
        {/* Right-to-left: "previous" is on the right and points right. */}
        <PeriodNav
          prevLabel="השנה הקודמת"
          nextLabel="השנה הבאה"
          onPrev={() => onMonthChange(shiftMonth(month, -12))}
          onNext={() => onMonthChange(shiftMonth(month, 12))}
          onToday={() => onMonthChange(currentMonth())}
        />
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
  );
}

/** Under the toolbar: the approved plan's note or the draft row, and what goes with them. */
export function planNotes(g: OccupancyView) {
  const { plan, myDraft, admin, choosePlan, draftOwnerName, editable, tools, compareOn, compare, setCompare, busy, settings, units, openMerge, openAsk, yearStays, approveBlocked, setAsk, setDone, setPlanError, setApproveOpen, comparison, ask, stays, runPlanAction, planError, approveOpen, done, posh, sources, year } = g;
  return (
    <>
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
              <span className="dr-group" role="group" aria-label={withYear(plan === 'A' ? 'שילוב מטיוטה אחרת' : 'העתקה מטיוטה אחרת', year)}>
                {/* The year on screen, the only one copied, named once for both buttons: "שילוב – 2027:". */}
                <span className="g-l">{withYear(plan === 'A' ? 'שילוב' : 'העתקה', year)}:</span>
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
              <button type="button" disabled={busy} title={`מחליף את הטיוטה בשנת ${year}`} onClick={() => openAsk('copy')}>{withYear('העתק מהמאושרת', year)}</button>
            )}
            {tools.reset && (
              <button
                type="button"
                className="danger-outline"
                disabled={busy || !yearStays.length}
                title={yearStays.length ? undefined : `אין בטיוטה שיבוצים ב־${year}`}
                onClick={() => openAsk('reset')}
              >
                {withYear('איפוס', year)}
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
                {withYear(`אישור ${planName(plan)}`, year)}
              </button>
            )}
          </div>
        </div>
      )}
      {isDraft(plan) && !yearStays.length && (
        <div className="empty-draft">
          <span>אין בטיוטה שיבוצים ב־{year}.</span>
          {tools.copyApproved ? (
            <>
              <button type="button" className="primary" disabled={busy} onClick={() => openAsk('copy')}>{withYear('העתק מהמאושרת', year)}</button>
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
          <p>{draftAskText(ask, plan, stays, year)}</p>
          <div>
            <button type="button" className={ask === 'reset' ? 'danger' : 'primary'} disabled={busy} onClick={() => void runPlanAction(ask)}>
              {withYear(ask === 'reset' ? 'איפוס' : 'העתקה', year)}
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
    </>
  );
}
