// How one line of "שינויים אחרונים" is shown (RecentChanges.tsx): its verb tag, whether it is struck
// through as gone, and the grey line under its title (the מסגרת or layer, and the dates). SharePoint
// version, "תעסוקה": the one line a draft's approval writes ("המנהל אישר את טיוטה ב' כתוכנית
// מאושרת") belongs to no event - it has no מסגרת, no dates and nothing to open, and is never "gone".
import { showDateRange } from './dates.ts';
import { DRAFT_APPROVED } from './occupancyRules.ts';
import { ownerLabel } from './orphans.ts';
import type { Change, Unit } from './types.ts';

/** The verb tag of each kind of change (the action filter offers the same). */
export const VERBS: Record<string, string> = { יצירה: 'נוסף', עדכון: 'עודכן', מחיקה: 'נמחק', שחזור: 'שוחזר' };

/** The tag and the action filter's choice of a draft's approval. */
export const PLAN_APPROVAL_VERB = 'תעסוקה';

export const isPlanApproval = (change: Pick<Change, 'action'>) => change.action === DRAFT_APPROVED;

/** The verb tag's text and class, whether the line is struck through, and its grey line ('' for none). */
export function changeLook(change: Change, units: Map<string, Unit>, layers: Map<string, { name: string }>) {
  if (isPlanApproval(change)) return { verb: PLAN_APPROVAL_VERB, verbClass: 'verb-occupancy', gone: false, meta: '' };
  return {
    verb: VERBS[change.action] ?? change.action,
    verbClass: `verb-${change.action}`,
    gone: !change.exists,
    meta: [ownerLabel(change, units, layers), change.startDate ? showDateRange(change.startDate, change.endDate) : ''].filter(Boolean).join(' · '),
  };
}
