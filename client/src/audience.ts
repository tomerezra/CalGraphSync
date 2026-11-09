// Who an event is shown to ("למי מוצג", SharePoint version): one of three levels.
//   'internal' - "פנימי": the users of its מסגרת and of the מסגרות beneath it (`internal`).
//   'parent'   - the מסגרת above it (by name) and everything beneath that one, at any depth
//                (`audience: 'parent'`, only when `internal` is false).
//   'all'      - "כולם": everyone.
// Anyone else sees an internal or parent-level event only with "הצגת מופעים פנימיים" in the
// filters. Hidden in the site, not a secret. Used both by the rules (files/) and by the screens,
// so the two always agree. The parent is worked out from the current tree: a parent-level event
// whose מסגרת has no מסגרת above (moved to the top) is shown as an internal one.
import type { Unit } from './types.ts';
import { ApiError, withDescendants } from './files/rules.ts';

export type AudienceLevel = 'internal' | 'parent' | 'all';

/** The value of `audience` for the parent level (the only one saved; absent means not). */
export const PARENT_AUDIENCE = 'parent' as const;

/** The refusal of a parent-level event in a מסגרת with no מסגרת above (and the form's question). */
export const AUDIENCE_REQUIRED = 'יש לבחור למי מוצג';

type Audienced = { internal?: boolean; audience?: typeof PARENT_AUDIENCE | '' };
type Placed = Audienced & { unitId: string; layerId?: string };
type Units = Unit[] | Map<string, Unit>;

const find = (units: Units, id: string) =>
  units instanceof Map ? units.get(id) : units.find((unit) => unit.id === id);

/** The saved level: "פנימי" first (it wins should both ever be there), then the parent level. */
export const audienceOf = (event: Audienced): AudienceLevel =>
  event.internal ? 'internal' : event.audience === PARENT_AUDIENCE ? 'parent' : 'all';

/** The מסגרת directly above, while it exists. */
export function parentUnitOf(units: Units, unitId: string): Unit | undefined {
  const unit = find(units, unitId);
  if (!unit?.parentId || unit.parentId === unit.id) return undefined;
  return find(units, unit.parentId);
}

/**
 * The level as it counts now: a layer's event is everyone's; a parent-level event whose מסגרת has
 * no מסגרת above is shown as an internal one.
 */
export function shownLevel(event: Placed, units: Units): AudienceLevel {
  const level = audienceOf(event);
  if (level !== 'parent') return level;
  if (event.layerId) return 'all';
  return parentUnitOf(units, event.unitId) ? 'parent' : 'internal';
}

/**
 * Whether the event is in view for a user of `userUnitId` (none: a visitor, or an administrator
 * without a מסגרת): everyone's always; otherwise for the users of the מסגרת it is shown to and of
 * those beneath it, or for anyone who chose to see internal events (`showAll`).
 */
export function audienceShown(event: Placed, userUnitId: string | undefined, units: Unit[], showAll: boolean) {
  const level = shownLevel(event, units);
  if (level === 'all' || showAll) return true;
  if (!userUnitId) return false;
  const root = level === 'internal' ? event.unitId : parentUnitOf(units, event.unitId)!.id;
  return withDescendants(units, [root]).has(userUnitId);
}

/** A level in words: "פנימי", the name of the מסגרת above ("מסגרת העל" when it is gone), or "כולם". */
export const levelName = (level: AudienceLevel, parentName: string | undefined) =>
  level === 'internal' ? 'פנימי' : level === 'parent' ? (parentName || 'מסגרת העל') : 'כולם';

/** The event's saved level in words (Excel, the requests window). */
export const audienceName = (event: Placed, units: Units) =>
  levelName(audienceOf(event), parentUnitOf(units, event.unitId)?.name);

/** The details card and the hover card of a parent-level event: "מוצג למשתמשי 'X' ושל המסגרות שמתחתיה". */
export const parentShownText = (parentName: string) => `מוצג למשתמשי '${parentName}' ושל המסגרות שמתחתיה`;

/** Keeps the two fields apart: `audience` only for the parent level, and never on an internal event. */
export function normalizeAudience<T extends Audienced>(event: T): T {
  if (event.internal || event.audience !== PARENT_AUDIENCE) delete event.audience;
  return event;
}

/**
 * Takes the level from what was sent: `internal` (true/false) and `audience` ('parent', or '' for
 * none); what was not sent stays as it is.
 */
export function applyAudience<T extends Audienced>(event: T, body: { internal?: unknown; audience?: unknown } | undefined): T {
  if (typeof body?.internal === 'boolean') event.internal = body.internal;
  if (body?.audience !== undefined) {
    if (body.audience === PARENT_AUDIENCE) event.audience = PARENT_AUDIENCE;
    else delete event.audience;
  }
  return normalizeAudience(event);
}

/**
 * Refuses a parent-level event in a מסגרת with no מסגרת above - when it is new, or its level or
 * מסגרת changed (an event left there by a מסגרת moved to the top may still be dragged, say).
 */
export function assertAudienceAllowed(units: Unit[], event: Placed, before?: Placed | null) {
  if (event.layerId || audienceOf(event) !== 'parent' || parentUnitOf(units, event.unitId)) return;
  if (before && !before.layerId && before.unitId === event.unitId && audienceOf(before) === 'parent') return;
  throw new ApiError(400, AUDIENCE_REQUIRED);
}

/**
 * The mark drawn before an event's name, by the level as it counts now (see shownLevel): the
 * struck-through eye of an internal event, or the mark of a parent-level one; none for everyone's.
 * `label`: the words of the hover card and the graph's screen-reader text.
 */
export function audienceMark(event: Placed, units: Units): { className: string; label: string } | null {
  const level = shownLevel(event, units);
  if (level === 'internal') return { className: 'internal-mark', label: 'מופע פנימי' };
  if (level === 'parent') return { className: 'parent-mark', label: parentShownText(parentUnitOf(units, event.unitId)!.name) };
  return null;
}
