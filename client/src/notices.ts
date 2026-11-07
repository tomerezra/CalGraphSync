import { OVERWRITTEN_MARK, UNKNOWN_OUTCOME } from './files/rules.ts';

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
