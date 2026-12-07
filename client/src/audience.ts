// Who an event is shown to ("למי מוצג", SharePoint version): one of three saved levels.
//   'internal' - the users of its מסגרת and of the מסגרות beneath it (`internal`).
//   'parent'   - the whole group: the event's top מסגרת (the one at the top of its line) and
//                everything beneath it, at any depth (`audience: 'parent'`, only when `internal`
//                is false; user, 25.11: "מופע משותף הוא לכל הקבוצה, לא רק לרמה שמעליה").
//   'all'      - everyone.
// On screen the levels are three terms (see AudienceTerm): "מקומי", "משותף" and "ציבורי" - in words
// "ציבורי רגיל" (user 7.12: one wording everywhere). An everyone's event of a מסגרת may be "ציבורי
// בכירים" (`audience: 'seniors'`, user 7.12): shown to everyone all the same; the filter "סיווג" shows
// or hides it apart from the usual public ones ("ציבורי רגיל": no `audience`, as every older event).
// The saved data keeps the old fields. Anyone else sees a local or shared event only with
// the ticks "מקומי" / "משותף" of the filter "סיווג". Hidden in the site, not a secret.
// Used both by the rules (files/) and by the screens, so the two always agree. The parent is worked
// out from the current tree: a parent-level event whose מסגרת has no מסגרת above (moved to the
// top) is shown as an internal one - and an internal event of a top מסגרת, shown to its whole
// branch, is "משותף".
import type { Unit } from './types.ts';
import { ApiError, withDescendants } from './files/rules.ts';
import { DELETED_UNIT } from './orphans.ts';

export type AudienceLevel = 'internal' | 'parent' | 'all';

/**
 * A level as the screens name it: 'local' ("מקומי") - an internal event of a מסגרת that has a
 * מסגרת above; 'shared' ("משותף") - a parent-level event, or an internal one of a top מסגרת (its
 * own branch); 'all' ("ציבורי רגיל").
 */
export type AudienceTerm = 'local' | 'shared' | 'all';

/** Which of the other מסגרות' local and shared events to show too (the two filter boxes). */
export type ShownOthers = { local: boolean; shared: boolean };

/** The value of `audience` for the parent level (the only one saved; absent means not). */
export const PARENT_AUDIENCE = 'parent' as const;

/** The value of `audience` for "ציבורי בכירים" (an everyone's event of a מסגרת only). */
export const SENIORS_AUDIENCE = 'seniors' as const;

/**
 * The two public kinds in words, the same everywhere: the form, the filter "סיווג", the requests
 * window, the event's details and Excel (user, 7.12). Excel still reads the older words too.
 */
export const PUBLIC_NAME = 'ציבורי רגיל';
export const SENIORS_NAME = 'ציבורי בכירים';

/** The refusal of a parent-level event in a מסגרת with no מסגרת above (and the form's question). */
export const AUDIENCE_REQUIRED = 'יש לבחור אם המופע משותף או ציבורי';

type Audienced = { internal?: boolean; audience?: typeof PARENT_AUDIENCE | typeof SENIORS_AUDIENCE | ''; layerId?: string };
type Placed = Audienced & { unitId: string; layerId?: string };
type Units = Unit[] | Map<string, Unit>;

const find = (units: Units, id: string) =>
  units instanceof Map ? units.get(id) : units.find((unit) => unit.id === id);

/** The saved level: "פנימי" first (it wins should both ever be there), then the parent level. */
export const audienceOf = (event: Audienced): AudienceLevel =>
  event.internal ? 'internal' : event.audience === PARENT_AUDIENCE ? 'parent' : 'all';

/** Whether the event is "ציבורי בכירים": an everyone's event of a מסגרת so marked. */
export const isSeniors = (event: Audienced) => !event.internal && !event.layerId && event.audience === SENIORS_AUDIENCE;

/**
 * Which tick of the filter "סיווג" an everyone's event of a מסגרת goes by: "ציבורי בכירים"
 * ('seniors') or "ציבורי רגיל" ('public'); null for anything else (local, shared, a layer's event).
 */
export function publicKindOf(event: Placed): 'seniors' | 'public' | null {
  if (event.layerId || audienceOf(event) !== 'all') return null;
  return isSeniors(event) ? 'seniors' : 'public';
}

/** The query of the filter's two public ticks: `hideSeniors=1` and `hidePublic=1` hide them. */
export function hiddenPublicOf(query: URLSearchParams) {
  return { seniors: query.get('hideSeniors') === '1', public: query.get('hidePublic') === '1' };
}

/** The מסגרת directly above, while it exists. */
export function parentUnitOf(units: Units, unitId: string): Unit | undefined {
  const unit = find(units, unitId);
  if (!unit?.parentId || unit.parentId === unit.id) return undefined;
  return find(units, unit.parentId);
}

/**
 * The top מסגרת of the given one's group (the one at the top of its line; itself when it has no
 * מסגרת above), while it exists.
 */
export function topUnitOf(units: Units, unitId: string): Unit | undefined {
  let unit = find(units, unitId);
  const seen = new Set<string>();
  while (unit && !seen.has(unit.id)) {
    seen.add(unit.id);
    const parent = parentUnitOf(units, unit.id);
    if (!parent) return unit;
    unit = parent;
  }
  return unit;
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
 * The level as the screens name it now (see AudienceTerm). A מסגרת that is gone counts as one with
 * a מסגרת above (its event stays "מקומי").
 */
export function termOf(event: Placed, units: Units): AudienceTerm {
  const level = shownLevel(event, units);
  if (level === 'all') return 'all';
  if (level === 'parent') return 'shared';
  return find(units, event.unitId) && !parentUnitOf(units, event.unitId) ? 'shared' : 'local';
}

/**
 * The מסגרת whose branch sees the event (its own, or the top מסגרת of its group for the parent
 * level), by name; "מסגרת שנמחקה" when it is gone.
 */
export function audienceRootName(event: Placed, units: Units) {
  const root = shownLevel(event, units) === 'parent' ? topUnitOf(units, event.unitId) : find(units, event.unitId);
  return root?.name ?? DELETED_UNIT;
}

/** The query of the two filter boxes: both is the old `internal=1`, so old links keep working. */
export function shownOthersOf(query: URLSearchParams): ShownOthers {
  const both = query.get('internal') === '1';
  return { local: both || query.get('local') === '1', shared: both || query.get('shared') === '1' };
}

/**
 * Whether the event is in view for a user of `userUnitId` (none: a visitor, or an administrator
 * without a מסגרת): everyone's always; otherwise for the users of the מסגרת it is shown to and of
 * those beneath it, or for anyone who chose to see the other מסגרות' events of its term (`show`;
 * `true` for both terms).
 */
export function audienceShown(event: Placed, userUnitId: string | undefined, units: Unit[], show: boolean | ShownOthers) {
  return audienceTest(units, userUnitId, show)(event);
}

/**
 * audienceShown for many events at once (a whole list, the change log): the מסגרות are looked up
 * by id, and each מסגרת's branch worked out, once for all of them rather than once per event.
 * Only for one look at the data - the units must not change while it is used.
 */
export function audienceTest(units: Unit[], userUnitId: string | undefined, show: boolean | ShownOthers) {
  // The first unit of an id, as a search of the list finds it.
  const unitsById = new Map<string, Unit>();
  for (const unit of units) if (!unitsById.has(unit.id)) unitsById.set(unit.id, unit);
  const branches = new Map<string, Set<string>>();
  const branchOf = (root: string) => {
    let branch = branches.get(root);
    if (!branch) branches.set(root, (branch = withDescendants(units, [root])));
    return branch;
  };
  return (event: Placed) => {
    const level = shownLevel(event, unitsById);
    if (level === 'all' || show === true) return true;
    if (show && show[termOf(event, unitsById) as 'local' | 'shared']) return true;
    if (!userUnitId) return false;
    const root = level === 'internal' ? event.unitId : topUnitOf(unitsById, event.unitId)!.id;
    return branchOf(root).has(userUnitId);
  };
}

/** A term in words: "מקומי", "משותף" or "ציבורי רגיל". */
export const termName = (term: AudienceTerm) => (term === 'local' ? 'מקומי' : term === 'shared' ? 'משותף' : PUBLIC_NAME);

/** The event's level in words, by the current tree (the requests window); "ציבורי בכירים" too. */
export const audienceName = (event: Placed, units: Units) => {
  const term = termOf(event, units);
  return term === 'all' && isSeniors(event) ? SENIORS_NAME : termName(term);
};

/** "מוצג למסגרת 'X' ולמסגרות שמתחתיה" - the hint of the form and the words of the marks. */
export const shownToText = (name: string) => `מוצג למסגרת '${name}' ולמסגרות שמתחתיה`;

/** A choice of the event form: the term, and in grey after it the מסגרת it is shown to (or "כולם"). */
export interface AudienceChoice { level: AudienceLevel; term: string; name: string }

/**
 * The event form's choices for an event of `unitId`: "מקומי (own)", "משותף (the top מסגרת of its
 * group)" and
 * "ציבורי (כולם)". A top מסגרת has no מסגרת above: its own branch is "משותף (own)", saved as
 * internal. No מסגרת chosen yet: "המסגרת".
 */
export function audienceChoices(units: Units, unitId: string): AudienceChoice[] {
  const own = find(units, unitId);
  const parent = parentUnitOf(units, unitId);
  const ownName = own?.name ?? 'המסגרת';
  return [
    { level: 'internal', term: own && !parent ? 'משותף' : 'מקומי', name: ownName },
    ...(parent ? [{ level: 'parent' as const, term: 'משותף', name: topUnitOf(units, unitId)!.name }] : []),
    { level: 'all', term: 'ציבורי', name: 'כולם' },
  ];
}

/**
 * The hint under the form's choices: whom the level chosen is shown to, or (a parent-level event
 * left in a top מסגרת, which has no such choice) that one must be chosen.
 */
export function audienceHint(choices: AudienceChoice[], level: AudienceLevel) {
  if (level === 'all') return 'יוצג לכל המסגרות.';
  const chosen = choices.find((choice) => choice.level === level);
  return chosen ? `יוצג למסגרת '${chosen.name}' ולמסגרות שמתחתיה.` : `${AUDIENCE_REQUIRED}.`;
}

/**
 * Keeps the two fields apart: `audience` only for the parent level or "ציבורי בכירים", never on
 * an internal event, and "בכירים" never on a layer's event.
 */
export function normalizeAudience<T extends Audienced>(event: T): T {
  const known = event.audience === PARENT_AUDIENCE || (event.audience === SENIORS_AUDIENCE && !event.layerId);
  if (event.internal || !known) delete event.audience;
  return event;
}

/**
 * Takes the level from what was sent: `internal` (true/false) and `audience` ('parent', 'seniors',
 * or '' for none); what was not sent stays as it is.
 */
export function applyAudience<T extends Audienced>(event: T, body: { internal?: unknown; audience?: unknown } | undefined): T {
  if (typeof body?.internal === 'boolean') event.internal = body.internal;
  if (body?.audience !== undefined) {
    if (body.audience === PARENT_AUDIENCE || body.audience === SENIORS_AUDIENCE) event.audience = body.audience;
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
 * Whether the screens use the terms above. The server build has no parent level and keeps its
 * own words ("מופע פנימי", one person for every internal event): api.ts turns this off there.
 */
let fileTerms = true;
export const setServerTerms = () => {
  fileTerms = false;
};

/**
 * The mark drawn before an event's name, by the term as it counts now (see termOf): the one
 * person of a local event, or the two people of a shared one; none for everyone's.
 * `label`: the words of the hover card, the details card and the graph's screen-reader text.
 */
export function audienceMark(event: Placed, units: Units): { className: string; label: string } | null {
  if (!fileTerms) return event.internal && !event.layerId ? { className: 'internal-mark', label: 'מופע פנימי' } : null;
  const term = termOf(event, units);
  if (term === 'all') return null;
  const shown = shownToText(audienceRootName(event, units));
  return term === 'local'
    ? { className: 'internal-mark', label: `מופע מקומי – ${shown}` }
    : { className: 'parent-mark', label: `מופע משותף – ${shown}` };
}
