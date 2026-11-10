import { OVERWRITTEN_MARK, UNKNOWN_OUTCOME } from './files/rules.ts';
import { type ChangeRequest, PENDING } from './types.ts';

/**
 * The class of a message box: amber for "the save may have gone through" and for "your change was
 * overwritten" (see OVERWRITTEN), red for any other failure.
 */
export const errorClass = (message: string) =>
  message.includes(UNKNOWN_OUTCOME) || message.includes(OVERWRITTEN_MARK) ? 'error warning' : 'error';

/** A blocked-dates message that also names a twin in a unit above: its request goes to administrators. */
export const blockedWithTwin = (message: string) => / מופע זהה כבר קיים /.test(message);
/** A blocked-dates message about an event of a layer (named "(שכבה <name>)"): its request goes to administrators. */
export const blockedByLayer = (message: string) => /^התאריכים חסומים להוספת מופעים בגלל ".*" \(שכבה [^)]*\)\./.test(message);
/** Where a request past blocked dates goes, in words: "לאישור מנהל מערכת" or "למסגרת שקבעה את החסימה". */
export const blockRequestTo = (message: string) =>
  blockedWithTwin(message) || blockedByLayer(message) ? 'לאישור מנהל מערכת' : 'למסגרת שקבעה את החסימה';

/**
 * The request the event form sends for dates refused as blocked: when the form already says the
 * change needs approval, one "אישור" request (the block is its first step), sent on the first click;
 * otherwise a "חסימה" request, once the user clicks again.
 */
export const blockedDatesRequest = (needsApproval: boolean): 'אישור' | 'חסימה' => (needsApproval ? 'אישור' : 'חסימה');

/** The question before a change that needs approval is sent as a request (after the reason, in a confirm). */
export const ASK_APPROVAL = 'לשלוח בקשה לאישור?';

/**
 * SharePoint version: said before an "אישור" request is sent when the user already has one pending
 * on the same event - the new one replaces it (see createRequest in files/requests.ts).
 */
export const REPLACES_PENDING = 'הבקשה הקודמת שלך על המופע הזה, שעוד ממתינה, תוחלף בבקשה הזו.';

/** Whether the user has an "אישור" request still pending on the event (one that a new request replaces). */
export const hasPendingApproval = (requests: ChangeRequest[], eventId: string | undefined, username: string | undefined) =>
  !!eventId && requests.some((request) =>
    request.subject === 'אישור' && request.targetId === eventId && request.status === PENDING && request.user === username);

/** The question before an "אישור" request is sent: preceded by REPLACES_PENDING when it replaces the user's pending one. */
export const approvalQuestion = (requests: ChangeRequest[], eventId: string | undefined, username: string | undefined) =>
  hasPendingApproval(requests, eventId, username) ? `${REPLACES_PENDING}\n${ASK_APPROVAL}` : ASK_APPROVAL;

/**
 * The confirm for a drag or a restore (`verb` "להזזה" or "לשחזור") refused as blocked: when the change
 * needs approval too (see approvalSteps), the request is an "אישור" one (see blockedDatesRequest), so
 * the approval question (`approval`, see approvalQuestion) is asked; otherwise, to whom a block
 * request goes.
 */
export const pastBlockQuestion = (message: string, needsApproval: boolean, approval: string, verb: 'להזזה' | 'לשחזור') =>
  `${message}\n${needsApproval ? approval : `לשלוח בקשה ${verb} ${blockRequestTo(message)}?`}`;
