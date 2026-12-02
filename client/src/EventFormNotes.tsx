// The event form's notes under the fields: the blocked dates (and the request it can send), what else
// takes the place of the list at that time, and someone else's newer copy of the event.
import { type Clash } from './api';
import { clashWhen } from './locationRules';
import { blockRequestTo } from './notices';
import type { CalendarEvent, Location } from './types';

/** The dates are blocked for the user (refused on saving, or said up front): to whom the request goes. */
export function BlockedNote({ blocked, notice, needsApproval, note, setNote }: {
  blocked: string | null;
  notice: string | null | undefined;
  needsApproval: boolean;
  note: string;
  setNote: (note: string) => void;
}) {
  return (
    <div className="locked-note">
      {needsApproval ? (
        // With a מסגרת that needs approval too: one request, the block its first step (the
        // explanation is typed once, in the approval note above).
        <p>
          ⛔ {blocked ?? notice}{' '}
          {blockRequestTo(blocked ?? notice ?? '') === 'לאישור מנהל מערכת'
            ? 'לכן הבקשה תישלח לאישור מנהל מערכת.'
            : 'לכן הבקשה תישלח קודם למסגרת שקבעה את החסימה, ואחר כך לאישור שהמסגרת דורשת.'}
        </p>
      ) : (
        <p>
          ⛔ {blocked ?? notice} אפשר לשלוח בקשה{' '}
          {blockRequestTo(blocked ?? notice ?? '')}: המופע יישמר רק אם יאשרו אותו.
        </p>
      )}
      {blocked && !needsApproval && (
        <label>
          הסבר (לא חובה)
          <textarea rows={2} value={note} onChange={(e) => setNote(e.target.value)} />
        </label>
      )}
    </div>
  );
}

/** SharePoint version: what else takes the place of the list at the time chosen - a warning only. */
export function PlaceClashWarning({ listed, clashes, needsApproval }: { listed: Location; clashes: Clash[]; needsApproval: boolean }) {
  return (
    <div className="request-warning place-clash" role="status">
      <p>⚠ המיקום {listed.name} תפוס בזמן הזה:</p>
      <ul>
        {clashes.map((clash, index) => (
          // As clashText, with its time kept on one line.
          <li key={index}>
            "{clash.title}" ({clash.owner}, <span className="clash-when">{clashWhen(clash)}</span>
            {clash.pending ? ', ממתין לאישור' : ''})
          </li>
        ))}
      </ul>
      <p>אפשר {needsApproval ? 'לשלוח לאישור' : 'לשמור'} בכל זאת.</p>
    </div>
  );
}

/** Someone else changed the event meanwhile: load their copy, or save over it. */
export function ConflictNote({ conflict, busy, cannotSave, loadLatest, save }: {
  conflict: CalendarEvent;
  busy: boolean;
  cannotSave: boolean;
  loadLatest: (latest: CalendarEvent) => void;
  save: (baseVersion: number) => void;
}) {
  return (
    <div className="error" role="alert">
      <p>
        המופע עודכן בינתיים על ידי {conflict.updatedByName || conflict.updatedBy}. אפשר לטעון את הגרסה העדכנית (השינויים
        שלך כאן יאבדו), או לשמור בכל זאת ולדרוס אותה.
      </p>
      <footer>
        <button type="button" onClick={() => loadLatest(conflict)} disabled={busy}>
          טעינת הגרסה העדכנית
        </button>
        <button type="button" onClick={() => save(conflict.version)} disabled={busy || cannotSave}>
          שמירה בכל זאת
        </button>
      </footer>
    </div>
  );
}
