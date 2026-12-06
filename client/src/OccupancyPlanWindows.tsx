// SharePoint version, "תעסוקה": the two windows of a draft in the occupancy graph - approving it, and
// copying another draft's part into it. Drawn by plain functions of the graph's drawing (see OccupancyView).
import { Modal } from './Modal';
import { errorLine } from './OccupancyBubbles';
import { approveNotes, changeItems, compareSummary, holeKey, holesText, mergeWindowText, skipReason, stayRange, staysCount, withYear } from './occupancyGraph';
import { draftOwner, holes, planName, quotedSpace, sameDraft } from './occupancyRules';
import type { OccupancyView } from './occupancyView';
import type { Draft, Stay } from './types';

/** The chip of a line in the approve window's list of changes. */
const CHANGE_CHIP = { add: 'חדש', chg: 'שונה', del: 'נמחק' } as const;

/**
 * Centred, for the year on screen only (its title and button name it): blocked while the draft has
 * gaps in that year (each listed, with "הצגה בגרף", and no approve button); otherwise the summary, the
 * list of changes of that year and what approving does.
 */
export function approveWindow(g: OccupancyView, draft: Draft) {
  const { setApproveOpen, setPlanError, stays, spaceName, jumpToHole, comparison, unitName, planError, busy, runPlanAction, year } = g;
  const close = () => {
    setApproveOpen(false);
    setPlanError(null);
  };
  const found = holes(stays, draft, year);
  const name = withYear(planName(draft), year);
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
            {approveNotes(draft, year).map((note) => <li key={note}>{note}</li>)}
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

/**
 * Centred, from the screen's data (see mergePreview), for the year on screen only: what is copied ("יועתקו", the first three and
 * "ועוד N – הצגת כולם"), what it replaces ("יוחלפו", on a copy made again), and what is not copied
 * for a clash ("לא יועתקו – בגלל התנגשות", each with why and "הצגה בגרף"); the button names the
 * count, or is greyed out "אין מה להעתיק".
 */
export function mergeWindow(g: OccupancyView, draft: Draft, source: Draft, all: boolean) {
  const { setMergeOpen, setPlanError, settings, units, mergePreview, stays, admin, spaceName, unitName, year, spaces, stayIndex, jumpToStay, planError, busy, runMerge } = g;
  const close = () => {
    setMergeOpen(null);
    setPlanError(null);
  };
  const owner = draftOwner(settings, units, source);
  const merge = mergePreview;
  if (!owner || !merge) return null;
  const same = sameDraft(stays, merge.stays, draft, year);
  const words = mergeWindowText(merge, source, draft, owner.name, same, admin, year);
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
