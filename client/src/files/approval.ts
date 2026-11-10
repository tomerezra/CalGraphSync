// A מסגרת that needs approval (SharePoint version): every add, change and delete of its events -
// by someone outside the reach of the מסגרת above it - is sent as an "אישור" request instead of
// being saved, and is made once every step of the request is approved.
//
// Who approves a step: the active editors of the step's מסגרת itself (for a marked מסגרת, the one
// directly above it); an administrator when it has none (worked out on each look) or when the
// marked מסגרת is a top one. Anyone whose reach includes that מסגרת (its editors and those above
// them) saves directly; an administrator always does. An administrator's approval of a request
// completes it at once, whatever step it is at (the user's decision).
//
// A place of the list (see Location) always needs the approval of the מסגרת responsible for it:
// every add, change and delete of an event booked there (or moved there or away) - internal
// events and layer events too - unless the user is an editor of that מסגרת itself, or an
// administrator. Its step comes after the step of the מסגרת above; the same מסגרת decides both in
// one step (the user's decision).
import type { ApprovalKind, ApprovalStep, CalendarEvent, ChangeRequest, Location, Unit } from '../types.ts';
import type { Data } from './database.ts';
import { ADMIN, ApiError, withDescendants } from './rules.ts';
import { isTopUnit } from '../palette.ts';
import { listedLocation } from '../locationRules.ts';

/** The subject of a request that goes through approval steps (see ChangeRequest.steps). */
export const APPROVAL = 'אישור';

/** What decides who must approve: where the event is, whether it is internal, and its place of the list. */
export type Placed = Pick<CalendarEvent, 'unitId'> & { layerId?: string; internal?: boolean; locationId?: string };
type Who = { role: string; unitId: string };

/** The event's מסגרת, when it is marked "דורשת אישור" (a layer's event has none). */
export const markedUnit = (units: Unit[], event: Placed | null | undefined) =>
  !event || event.layerId ? undefined : units.find((unit) => unit.id === event.unitId && unit.needsApproval === true);

/** Adds a step, merged into one for the same מסגרת already in the list (in its place). */
export function addStep(steps: ApprovalStep[], unitId: string, kinds: ApprovalKind[]) {
  const same = steps.find((step) => step.unitId === unitId);
  if (same) same.kinds = [...new Set([...same.kinds, ...kinds])];
  else steps.push({ unitId, kinds: [...kinds] });
  return steps;
}

/**
 * The approval steps a change to an event needs, in order: `before` the event as it is (none for a
 * new or restored one), `after` as it would be (none for a deletion). None for an administrator.
 *
 * Because of a marked מסגרת: a step for the marked מסגרת the event leaves, then for the one it goes
 * to (one step when both are decided by the same מסגרת) - none when the event is internal both
 * before and after (making it internal does not skip approval; a top מסגרת's "משותף" is internal
 * too, so it is exempt the same way), and a step the user may approve themselves - the מסגרת above is within their reach - is left out.
 *
 * Because of a place of the list (`locations`): then a step for the מסגרת responsible for the place
 * the event leaves, and for the one it goes to - merged into a step of the same מסגרת already
 * there - unless the user is an editor of that מסגרת. A place whose מסגרת is gone: an administrator.
 */
export function approvalSteps(
  user: Who, units: Unit[], before: Placed | null | undefined, after: Placed | null | undefined, locations: Location[] = [],
): ApprovalStep[] {
  if (user.role === ADMIN) return [];
  const states = [before, after].filter((state): state is Placed => !!state);
  const steps: ApprovalStep[] = [];
  if (!states.every((state) => !state.layerId && state.internal === true)) {
    const reach = withDescendants(units, [user.unitId]);
    for (const state of states) {
      const marked = markedUnit(units, state);
      if (!marked) continue;
      // A top מסגרת (or one whose parent is gone): an administrator.
      const above = units.some((unit) => unit.id === marked.parentId) ? marked.parentId : '';
      if (above && reach.has(above)) continue;
      addStep(steps, above, ['unit']);
    }
  }
  for (const state of states) {
    const place = listedLocation(locations, state);
    if (!place || place.unitId === user.unitId) continue;
    addStep(steps, units.some((unit) => unit.id === place.unitId) ? place.unitId : '', ['location']);
  }
  return steps;
}

/** The step waiting now, if the request has steps. */
export const currentStep = (request: Pick<ChangeRequest, 'steps' | 'step'>) => request.steps?.[request.step ?? 0];

/**
 * The מסגרת whose editors decide a step now: its own, while it exists and has an active editor;
 * otherwise '' - an administrator.
 */
export function deciderOf(step: ApprovalStep | undefined, data: Pick<Data, 'units' | 'users'>) {
  if (!step?.unitId || !data.units.some((unit) => unit.id === step.unitId)) return '';
  return data.users.some((user) => user.active && user.role !== ADMIN && user.unitId === step.unitId) ? step.unitId : '';
}

const unitNameOf = (data: Pick<Data, 'units'>, id: string) => data.units.find((unit) => unit.id === id)?.name ?? '';

/** Who decides a step now, in words: "מסגרת X" or "מנהל מערכת". */
export function deciderText(step: ApprovalStep | undefined, data: Pick<Data, 'units' | 'users'>) {
  const unitId = deciderOf(step, data);
  return unitId ? `מסגרת ${unitNameOf(data, unitId)}` : 'מנהל מערכת';
}

/**
 * Where a pending "אישור" request stands, for the list of requests: "ממתין לאישור מסגרת X (שלב 1
 * מתוך 2)", and once a step is approved "אושר במסגרת X, ממתין לאישור מסגרת Y (שלב 2 מתוך 2)".
 */
export function stepNote(request: Pick<ChangeRequest, 'steps' | 'step'>, data: Pick<Data, 'units' | 'users'>) {
  const steps = request.steps ?? [];
  const index = request.step ?? 0;
  if (!steps.length) return '';
  const approved = steps.slice(0, index).map((step) => {
    const approver = data.users.find((user) => user.username === step.approvedBy);
    if (approver?.role === ADMIN || !step.unitId) return 'אושר על ידי מנהל מערכת';
    return `אושר במסגרת ${unitNameOf(data, step.unitId) || 'שנמחקה'}`;
  });
  const waiting = `ממתין לאישור ${deciderText(steps[index], data)}`;
  return [...approved, waiting].join(', ') + (steps.length > 1 ? ` (שלב ${index + 1} מתוך ${steps.length})` : '');
}

/** A change refused because it needs approval: the screens offer to send it as an "אישור" request. */
export class NeedsApprovalError extends ApiError {
  constructor(message: string) {
    super(403, message);
  }
}

/** Why a change needs approval, and who will be asked, in words. */
export function approvalText(
  data: Pick<Data, 'units' | 'users' | 'locations'>, steps: ApprovalStep[], before: Placed | null | undefined, after: Placed | null | undefined,
) {
  const states = [before, after];
  const why: string[] = [];
  if (steps.some((step) => step.kinds.includes('unit'))) {
    const names = [...new Set(states.map((state) => markedUnit(data.units, state)?.name).filter(Boolean))];
    why.push(names.length === 1 ? `המסגרת ${names[0]} דורשת אישור` : `המסגרות ${names.join(' ו')} דורשות אישור`);
  }
  if (steps.some((step) => step.kinds.includes('location'))) {
    const names = [...new Set(states.map((state) => listedLocation(data.locations, state)?.name).filter(Boolean))];
    why.push(names.length === 1 ? `המיקום ${names[0]} דורש אישור` : `המיקומים ${names.join(' ו')} דורשים אישור`);
  }
  const who = steps.map((step) => deciderText(step, data)).join(' ואחר כך ');
  return `${why.join(' ו')}, ולכן השינוי צריך את אישור ${who}.`;
}

/** Refuses a change that needs approval (see approvalSteps); the screens then offer to send it. */
export function assertNoApprovalNeeded(
  user: Who, data: Pick<Data, 'units' | 'users' | 'locations'>, before: Placed | null | undefined, after: Placed | null | undefined,
) {
  const steps = approvalSteps(user, data.units, before, after, data.locations);
  if (steps.length) throw new NeedsApprovalError(approvalText(data, steps, before, after));
}

/**
 * Whether the user may mark a מסגרת "דורשת אישור" (or clear it): an administrator, any; an editor
 * of a top מסגרת, the מסגרות beneath it (not their own).
 */
export function mayMarkUnit(user: Who, units: Unit[], unitId: string) {
  if (user.role === ADMIN) return units.some((unit) => unit.id === unitId);
  const own = units.find((unit) => unit.id === user.unitId);
  if (!own || !isTopUnit(units, own)) return false;
  return unitId !== own.id && withDescendants(units, [own.id]).has(unitId);
}
