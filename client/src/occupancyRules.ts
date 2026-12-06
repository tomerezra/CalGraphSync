// SharePoint version, "תעסוקה" (occupancy): the rules of spaces (Space), stays (Stay) and plans -
// the approved plan and drafts A, B and C. Pure functions, used both by the rules of the site
// (files/occupancy.ts, inside the change of a save) and by the screens (the graph's preview), so the
// two always agree. Dates are whole days, YYYY-MM-DD, both ends included.
//
// The approved plan is read only for everyone, the administrator too: changes are made in a draft,
// which an administrator approves (the approved plan then becomes the same as the draft).
import { ADMIN, type Draft, type Plan, type SiteSettings, type Space, type Stay, type Unit } from './types.ts';
import { addDays } from './dates.ts';
import { COLOR_TABLE, isTableColor } from './palette.ts';
import { unitTree } from './units.ts';
import { topUnitOf } from './audience.ts';
import { classificationAllows } from './locationRules.ts';
import { DELETED_UNIT } from './orphans.ts';
import { ApiError, withDescendants } from './files/rules.ts';

export const PLANS: readonly Plan[] = ['approved', 'A', 'B', 'C'];
export const DRAFTS: readonly Draft[] = ['A', 'B', 'C'];
export const APPROVED: Plan = 'approved';

/** A draft's letter, as users see it: "א'", "ב'", "ג'". */
export const DRAFT_LETTER: Record<Draft, string> = { A: "א'", B: "ב'", C: "ג'" };
/** A plan's name: "התוכנית המאושרת", "טיוטה ב'". */
export const planName = (plan: Plan) => (plan === APPROVED ? 'התוכנית המאושרת' : `טיוטה ${DRAFT_LETTER[plan]}`);

export const isPlan = (value: unknown): value is Plan => PLANS.includes(value as Plan);
export const isDraft = (value: unknown): value is Draft => DRAFTS.includes(value as Draft);

export type Who = { role: string; unitId: string };
type Units = Unit[];

// ---------- messages ----------

export const APPROVED_READ_ONLY = 'התוכנית המאושרת – קריאה בלבד. שינויים עושים בטיוטה.';
export const DRAFT_NOT_YOURS = 'אין לך הרשאה לערוך את הטיוטה הזו';
export const DRAFT_ADMIN_ONLY = 'רק מנהל מערכת יכול לבצע את הפעולה הזו בטיוטה';
export const NOT_BELOW_YOU = 'אפשר לשבץ רק מסגרות שמתחת למסגרת שלך';
export const NOT_UNDER_OWNER = 'בטיוטה הזו אפשר לשבץ רק מסגרות של המסגרת שהטיוטה שייכת לה';
export const NOT_SCHEDULABLE = (unitName: string) => `המסגרת "${unitName}" לא מסומנת "ניתן לשיבוץ"`;
export const SPACE_INACTIVE = (spaceName: string) => `המרחב ${quotedSpace(spaceName)} לא פעיל, ואי אפשר לשבץ בו`;
export const SPACE_NOT_ALLOWED = (unitName: string, spaceName: string) => `לפי הסיווג של המרחב ${quotedSpace(spaceName)} אי אפשר לשבץ בו את "${unitName}"`;
export const SPACE_MISSING = 'המרחב לא נמצא';
export const UNIT_MISSING = 'המסגרת לא נמצאה';
export const END_REQUIRED = 'יש לבחור תאריך התחלה ותאריך סיום';
export const END_BEFORE_START = 'תאריך הסיום לפני תאריך ההתחלה';
export const PAST_ADMIN_ONLY = 'רק מנהל מערכת יכול לשנות שיבוץ שכבר הסתיים';
export const STARTS_BEFORE_TODAY = 'שיבוץ חדש לא יכול להתחיל לפני היום';
export const RUNNING_END_ONLY = 'בשיבוץ שכבר התחיל אפשר לשנות רק את תאריך הסיום, למחר או מאוחר יותר';
export const RUNNING_ADMIN_ONLY = 'רק מנהל מערכת יכול למחוק שיבוץ שכבר התחיל או לשנות את תחילתו';
export const RUNNING_UNIT_ADMIN_ONLY = 'רק מנהל מערכת יכול לשנות מסגרת של שיבוץ שכבר התחיל';
export const HOLES_BLOCK_APPROVAL = 'אי אפשר לאשר את הטיוטה: יש בה רווחים בין שיבוצים';
/** An empty draft is not approved (user, "1"): it would empty the approved plan. */
export const EMPTY_DRAFT_APPROVAL = 'הטיוטה ריקה – אין מה לאשר';
/** The same, per year (approving acts on the year on screen): "אין בטיוטה שיבוצים ב־2027 – אין מה לאשר". */
export const EMPTY_DRAFT_YEAR = (year: number) => `אין בטיוטה שיבוצים ב־${year} – אין מה לאשר`;
/** Only draft A is approved into the approved plan (user: "אישור טיוטה למאושרת, זה רק מהטיוטה של המנהל"). */
export const APPROVE_A_ONLY = "רק טיוטה א' (של המנהל) מאושרת כתוכנית המאושרת";
export const SAME_DRAFT_OWNER = 'אותה מסגרת לא יכולה להיות הבעלים של שתי הטיוטות';
export const OWNER_NOT_TOP = 'רק מסגרת עליונה יכולה להיות הבעלים של טיוטה';

/** A day as "20.07" (short, for the graph's messages). */
export const shortDate = (date: string) => `${date.slice(8, 10)}.${date.slice(5, 7)}`;

// ---------- years (user: "אני צריך שתהיה הפרדה מלאה בין שנה לשנה") ----------

/** The last day of the year of `date` (YYYY-MM-DD): a stay never runs past it. */
export const yearEndOf = (date: string) => `${date.slice(0, 4)}-12-31`;

/** Whether a stay runs into another year than the one it starts in (refused since the years were separated). */
export const crossesYear = (stay: { start: string; end: string }) =>
  /^\d{4}-/.test(stay.start) && /^\d{4}-/.test(stay.end) && stay.start.slice(0, 4) !== stay.end.slice(0, 4);

/**
 * Whether a stay belongs to `year` (the year on screen, which "העתק מהמאושרת", "שילוב" / "העתקה",
 * "איפוס" and approving act on): by its first day. No `year`: every stay (the whole plan).
 */
export const inPlanYear = (year?: number) => (stay: Pick<Stay, 'start'>) => year === undefined || stay.start.slice(0, 4) === String(year);

/** Why a stay may not end in another year than it starts: "…אפשר עד 31.12.2026. להמשך בינואר יש ליצור שיבוץ ב־2027." */
export const CROSSES_YEAR = (startYear: number) =>
  `שיבוץ לא יכול לחצות את סוף השנה – אפשר עד 31.12.${startYear}. להמשך בינואר יש ליצור שיבוץ ב־${startYear + 1}.`;

/** A new stay ("+") whose length would run past 31.12 is cut there, and says so. */
export const YEAR_CUT = (startYear: number) => `השיבוץ נחתך בסוף השנה. להמשך בינואר יש ליצור שיבוץ ב־${startYear + 1}.`;

// ---------- days ----------

/** Whether two stays (or stretches of days) share a day. */
export const daysOverlap = (a: { start: string; end: string }, b: { start: string; end: string }) => a.start <= b.end && b.start <= a.end;

/** The last day of a stay of `months` months from `start`: the day before the same date that many months on (cut to the month's end). */
export function monthsEnd(start: string, months: number) {
  const [y, m, d] = start.split('-').map(Number);
  const target = new Date(Date.UTC(y, m - 1 + months, 1));
  const last = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)).getUTCDate();
  const same = new Date(Date.UTC(target.getUTCFullYear(), target.getUTCMonth(), Math.min(d, last)));
  return addDays(same.toISOString().slice(0, 10), -1);
}

/** The last day of a stay of `weeks` weeks from `start`. */
export const weeksEnd = (start: string, weeks: number) => addDays(start, weeks * 7 - 1);

// ---------- colours ----------

/** The colours handed out automatically for the occupancy graph: the base row, then the light row. */
export const OCCUPANCY_COLORS: string[] = [
  ...COLOR_TABLE.filter((entry) => entry.row === 'base').map((entry) => entry.color),
  ...COLOR_TABLE.filter((entry) => entry.row === 'light').map((entry) => entry.color),
];

/**
 * The colour of a מסגרת in the occupancy graph: the one an administrator chose (a colour of the
 * table), or else an automatic one by its place in the tree - every מסגרת has one, those above
 * others too; neighbours in the tree get colours far apart.
 */
export function occupancyColorOf(units: Units, unitId: string) {
  const unit = units.find((candidate) => candidate.id === unitId);
  if (unit?.occupancyColor && isTableColor(unit.occupancyColor)) return unit.occupancyColor.toLowerCase();
  const index = Math.max(0, unitTree(units).findIndex((entry) => entry.unit.id === unitId));
  return OCCUPANCY_COLORS[(index * 5) % OCCUPANCY_COLORS.length];
}

/**
 * occupancyColorOf for many מסגרות of one list: the tree is ordered once, and each colour worked out
 * once (the graph asks for a colour per bar on every drawing). The same colours as occupancyColorOf.
 */
export function occupancyColorsOf(units: Units): (unitId: string) => string {
  let places: Map<string, number> | null = null;
  const byId = new Map<string, Unit>();
  for (const unit of units) if (!byId.has(unit.id)) byId.set(unit.id, unit);
  const known = new Map<string, string>();
  return (unitId) => {
    const kept = known.get(unitId);
    if (kept !== undefined) return kept;
    const unit = byId.get(unitId);
    let color: string;
    if (unit?.occupancyColor && isTableColor(unit.occupancyColor)) color = unit.occupancyColor.toLowerCase();
    else {
      if (!places) {
        places = new Map();
        unitTree(units).forEach((entry, index) => {
          if (!places!.has(entry.unit.id)) places!.set(entry.unit.id, index);
        });
      }
      const index = places.get(unitId) ?? 0;
      color = OCCUPANCY_COLORS[(index * 5) % OCCUPANCY_COLORS.length];
    }
    known.set(unitId, color);
    return color;
  };
}

// ---------- "פו״ש": the traffic-light view of the graph ----------

/**
 * The light of a stay in the "פו״ש" view (user: "מסגרת שיושבת במרחב שהוא שלה, ירוק, מסגרת שיושבת
 * במרחב שהוא לא שלה ושייך לקבוצה, כתום, ומסגרת שיושבת במרחב שהוא לא שלה ולא של הקבוצה, אדום"):
 * green - the placed מסגרת is the space's responsible one or beneath it; orange - otherwise, when both
 * are under the same top מסגרת (the group); red - otherwise, whatever the space's classification.
 */
export type PoshLight = 'green' | 'orange' | 'red';

export const POSH_COLORS: Record<PoshLight, string> = { green: '#4ac26b', orange: '#f0b43a', red: '#f47067' };
/** The dark text on every light (contrast 5:1 or more on all three). */
export const POSH_TEXT = '#1f2328';
export const POSH_LABEL: Record<PoshLight, string> = {
  green: 'ירוק – במרחב שלה',
  orange: 'כתום – במרחב של הקבוצה',
  red: 'אדום – מחוץ לקבוצה',
};

/**
 * poshLight for many stays of one list of מסגרות (the graph asks once per bar on every drawing):
 * `(ownerId, unitId)` - the space's responsible מסגרת and the placed one. A מסגרת that is gone (or a
 * space whose responsible one is gone) is "red". A loop of parents counts as one group (its smallest
 * id stands for its top), and "beneath" follows the children only, so a loop never hangs.
 */
export function poshLightsOf(units: Units): (ownerId: string, unitId: string) => PoshLight {
  const byId = new Map<string, Unit>();
  for (const unit of units) if (!byId.has(unit.id)) byId.set(unit.id, unit);
  const groups = new Map<string, string>();
  const groupOf = (unitId: string) => {
    const kept = groups.get(unitId);
    if (kept !== undefined) return kept;
    const chain: string[] = [];
    let unit = byId.get(unitId);
    let group = unitId;
    while (unit) {
      const at = chain.indexOf(unit.id);
      if (at >= 0) {
        group = [...chain.slice(at)].sort()[0];
        break;
      }
      chain.push(unit.id);
      const parent = unit.parentId ? byId.get(unit.parentId) : undefined;
      if (!parent) {
        group = unit.id;
        break;
      }
      unit = parent;
    }
    groups.set(unitId, group);
    return group;
  };
  const beneathOwner = new Map<string, Set<string>>();
  const known = new Map<string, PoshLight>();
  return (ownerId, unitId) => {
    const key = `${ownerId}\u0000${unitId}`;
    const kept = known.get(key);
    if (kept) return kept;
    let light: PoshLight = 'red';
    if (byId.has(ownerId) && byId.has(unitId)) {
      let owned = beneathOwner.get(ownerId);
      if (!owned) beneathOwner.set(ownerId, (owned = withDescendants(units, [ownerId])));
      if (owned.has(unitId)) light = 'green';
      else if (groupOf(ownerId) === groupOf(unitId)) light = 'orange';
    }
    known.set(key, light);
    return light;
  };
}

/** The light of one stay: `ownerId` - the space's responsible מסגרת, `unitId` - the placed one (see poshLightsOf). */
export const poshLight = (units: Units, ownerId: string, unitId: string) => poshLightsOf(units)(ownerId, unitId);

// ---------- the order of the spaces ----------

/**
 * The spaces in their order (the rows of the graph, the "מרחבים" tab): by `order`; those without one
 * (spaces from before the order existed, or added since the last reorder) after them, in the order
 * the file keeps them.
 */
export function orderedSpaces<T extends Pick<Space, 'order'>>(spaces: T[]): T[] {
  const rank = (space: T) => (typeof space.order === 'number' && Number.isFinite(space.order) ? space.order : Infinity);
  return spaces.map((space, index) => ({ space, index }))
    .sort((a, b) => rank(a.space) - rank(b.space) || a.index - b.index)
    .map(({ space }) => space);
}

/** The ids with `id` moved to just before `target` (or just after it, `after`); the same list when nothing moves. */
export function movedIds(ids: string[], id: string, target: string, after: boolean): string[] {
  if (id === target || !ids.includes(id) || !ids.includes(target)) return ids;
  const rest = ids.filter((one) => one !== id);
  const at = rest.indexOf(target) + (after ? 1 : 0);
  return [...rest.slice(0, at), id, ...rest.slice(at)];
}

/**
 * The spaces in a new order (an administrator's drag in the "מרחבים" tab): `ids` first, in the order
 * given (ids that are not spaces, or repeated, are skipped); every other space after them in its
 * current order (one added meanwhile goes last). Each gets `order` 1, 2, 3... - so the same order
 * given again gives the same result (a save made again changes nothing more).
 */
export function reorderSpaces(spaces: Space[], ids: string[]): Space[] {
  const current = orderedSpaces(spaces);
  const byId = new Map(current.map((space) => [space.id, space]));
  const listed: Space[] = [];
  for (const id of ids) {
    const space = byId.get(id);
    if (space && !listed.includes(space)) listed.push(space);
  }
  const rest = current.filter((space) => !listed.includes(space));
  return [...listed, ...rest].map((space, index) => ({ ...space, order: index + 1 }));
}

// ---------- drafts and who edits them ----------

/** The top מסגרת that owns a draft (B or C), while it exists and is a top one; none for A. */
export function draftOwner(settings: Pick<SiteSettings, 'draftOwners'>, units: Units, plan: Plan): Unit | undefined {
  if (plan !== 'B' && plan !== 'C') return undefined;
  const id = settings.draftOwners?.[plan];
  const unit = id ? units.find((candidate) => candidate.id === id) : undefined;
  return unit && topUnitOf(units, unit.id)?.id === unit.id ? unit : undefined;
}

/** The units strictly beneath `unitId`. */
const beneath = (units: Units, unitId: string) => {
  const all = withDescendants(units, [unitId]);
  all.delete(unitId);
  return all;
};

/**
 * The מסגרות the user may handle in a plan, schedulable or not (see placeableUnits): every one for an
 * administrator in a draft; for an editor, in a draft whose owner is their top מסגרת, those strictly
 * beneath their own and beneath the owner.
 */
function handledUnits(user: Who | null | undefined, units: Units, settings: Pick<SiteSettings, 'draftOwners'>, plan: Plan): Set<string> {
  if (!user || plan === APPROVED) return new Set();
  if (user.role === ADMIN) return new Set(units.map((unit) => unit.id));
  const owner = draftOwner(settings, units, plan);
  if (!owner || !units.some((unit) => unit.id === user.unitId)) return new Set();
  const owned = withDescendants(units, [owner.id]);
  return new Set([...beneath(units, user.unitId)].filter((id) => owned.has(id)));
}

/**
 * The מסגרות the user may place in a plan (see placementProblem for the space and dates): none in
 * the approved plan (read only); an administrator, every schedulable מסגרת in a draft; an editor,
 * in a draft whose owner is their top מסגרת (never A), the schedulable מסגרות strictly beneath
 * their own - never their own (user: "עורך לא יכול לשבץ את המסגרת של עצמו, הוא יכול לשבץ רק את
 * מה שמתחתיו") - and beneath the draft's owner.
 */
export function placeableUnits(user: Who | null | undefined, units: Units, settings: Pick<SiteSettings, 'draftOwners'>, plan: Plan): Set<string> {
  const handled = handledUnits(user, units, settings, plan);
  return new Set(units.filter((unit) => unit.schedulable === true && handled.has(unit.id)).map((unit) => unit.id));
}

/**
 * Whether the user may edit a plan at all: never the approved plan; an administrator, every draft;
 * an editor, draft B or C when its owner is their top מסגרת and they have a schedulable מסגרת to
 * place in it (otherwise they only look). A draft whose owner was deleted is an administrator's
 * until a new owner is chosen.
 */
export const mayEditPlan = (user: Who | null | undefined, units: Units, settings: Pick<SiteSettings, 'draftOwners'>, plan: Plan) =>
  !!user && plan !== APPROVED && (user.role === ADMIN || placeableUnits(user, units, settings, plan).size > 0);

/** Who may "איפוס" a draft or copy the approved plan into it: an administrator, and the editors who edit it (see mayEditPlan). */
export const mayResetDraft = mayEditPlan;

/** Whether the user sees a plan: everyone the approved plan; logged-in users the drafts too (a visitor never). */
export const maySeePlan = (user: Who | null | undefined, plan: Plan) => plan === APPROVED || !!user;

// ---------- one stay: may it be saved ----------

export interface Rules {
  units: Units;
  spaces: Space[];
  settings: Pick<SiteSettings, 'draftOwners'>;
}

type Placed = Pick<Stay, 'plan' | 'spaceId' | 'unitId' | 'start' | 'end'>;

/** A stay's מסגרת by name; a deleted one's, as the stay kept it. */
export function stayUnitName(stay: Pick<Stay, 'unitId' | 'unitName'>, units: Units) {
  return units.find((unit) => unit.id === stay.unitId)?.name ?? stay.unitName ?? DELETED_UNIT;
}

/** A space by name; "" when it is gone. */
export const spaceNameOf = (spaces: Space[], spaceId: string) => spaces.find((space) => space.id === spaceId)?.name ?? '';

/**
 * Why a stay may not be placed as given, or "": the plan must be one the user edits, the dates
 * whole and in order, the מסגרת one the user may place (see placeableUnits) - schedulable - and the
 * space active and open to it by its classification. A stay already there that keeps its מסגרת and
 * space (`before`) is not checked again for those: it keeps its place even after the space was
 * narrowed or made inactive, or the מסגרת unmarked (as a place of the list keeps its events).
 * Who may change the past: see timeProblem; another stay at the same time: see clashes.
 */
export function placementProblem(user: Who | null | undefined, rules: Rules, stay: Placed, before?: Placed | null): string {
  if (stay.plan === APPROVED) return APPROVED_READ_ONLY;
  if (!mayEditPlan(user, rules.units, rules.settings, stay.plan)) return DRAFT_NOT_YOURS;
  if (!/^\d{4}-\d{2}-\d{2}$/.test(stay.start ?? '') || !/^\d{4}-\d{2}-\d{2}$/.test(stay.end ?? '')) return END_REQUIRED;
  if (stay.end < stay.start) return END_BEFORE_START;
  const space = rules.spaces.find((candidate) => candidate.id === stay.spaceId);
  if (!space) return SPACE_MISSING;
  const kept = !!before && before.unitId === stay.unitId && before.spaceId === stay.spaceId;
  const unit = rules.units.find((candidate) => candidate.id === stay.unitId);
  const handled = handledUnits(user, rules.units, rules.settings, stay.plan);
  // A stay of a מסגרת deleted since may still be shortened by an administrator.
  if (!unit) return kept && user?.role === ADMIN ? '' : UNIT_MISSING;
  for (const unitId of before && before.unitId !== stay.unitId ? [before.unitId, stay.unitId] : [stay.unitId]) {
    if (handled.has(unitId) || (user?.role === ADMIN)) continue;
    const owner = draftOwner(rules.settings, rules.units, stay.plan);
    const below = !!user && beneath(rules.units, user.unitId).has(unitId);
    return below && owner ? NOT_UNDER_OWNER : NOT_BELOW_YOU;
  }
  // Schedulable: checked for a מסגרת newly placed (or moved to another space), not for one kept as it is.
  if (!kept && unit.schedulable !== true) return NOT_SCHEDULABLE(unit.name);
  if (kept) return '';
  if (!space.active) return SPACE_INACTIVE(space.name);
  if (!classificationAllows(space, stay.unitId, rules.units)) return SPACE_NOT_ALLOWED(unit.name, space.name);
  return '';
}

/**
 * Why a change of a stay is not allowed by its days, or "" (`before` null: a new stay; `after`
 * null: deleted). An administrator may change anything, the past too. Anyone else:
 *   - a stay that has ended (before today) - nothing;
 *   - a running stay (start <= today <= end, as in unitDeletionEffect; one starting today too) -
 *     only its end, to tomorrow or later (user, "1"); its start, space or מסגרת, or deleting it -
 *     an administrator only (its מסגרת with its own words);
 *   - a new stay, or one moved there, never starts before today.
 */
export function timeProblem(user: Who | null | undefined, before: Placed | null, after: Placed | null, today: string): string {
  if (user?.role === ADMIN) return '';
  if (before && before.end < today) return PAST_ADMIN_ONLY;
  if (before && before.start <= today) {
    if (!after) return RUNNING_ADMIN_ONLY;
    if (after.start !== before.start || after.spaceId !== before.spaceId) return RUNNING_ADMIN_ONLY;
    if (after.unitId !== before.unitId) return RUNNING_UNIT_ADMIN_ONLY;
    return after.end > today ? '' : RUNNING_END_ONLY;
  }
  if (after && after.start < today) return STARTS_BEFORE_TODAY;
  return '';
}

/** Another stay of the same plan the stay would clash with: the same space, or the same מסגרת, on a shared day. */
export interface StayClash {
  /** 'space': the space is taken; 'unit': the מסגרת is elsewhere. */
  kind: 'space' | 'unit';
  stay: Stay;
}

/**
 * The stays of the same plan that share a day with `stay` (not itself, nor `ignore`): in the same
 * space (one מסגרת per space at a time), or of the same מסגרת (one space at a time). A מסגרת and
 * one above or beneath it are told apart: they may be in two spaces at once.
 */
export function clashes(stays: Stay[], stay: Placed & { id?: string }, ignore: string[] = []): StayClash[] {
  const found: StayClash[] = [];
  for (const other of stays) {
    if (other.plan !== stay.plan || other.id === stay.id || ignore.includes(other.id) || !daysOverlap(other, stay)) continue;
    if (other.spaceId === stay.spaceId) found.push({ kind: 'space', stay: other });
    else if (other.unitId === stay.unitId) found.push({ kind: 'unit', stay: other });
  }
  return found.sort((a, b) => a.stay.start.localeCompare(b.stay.start));
}

/**
 * A space's name in user text (after "ב", "ל" or alone): in single quotes ("ב'צפון'"); a name that has a geresh of its own
 * ("שטח אימונים א'") takes double quotes instead, so that no '' is doubled; a name with both marks
 * is left bare.
 */
export function quotedSpace(spaceName: string) {
  if (!spaceName.includes("'")) return `'${spaceName}'`;
  if (!spaceName.includes('"')) return `"${spaceName}"`;
  return spaceName;
}

/** A clash in words: "גדוד 11 כבר ב'דרום' עד 25.10" (the מסגרת elsewhere), or "'דרום' תפוס על ידי גדוד 12 עד 25.10". */
export function clashText(clash: StayClash, units: Units, spaces: Space[]) {
  const unit = stayUnitName(clash.stay, units);
  const space = spaceNameOf(spaces, clash.stay.spaceId);
  return clash.kind === 'unit' ? `${unit} כבר ב${quotedSpace(space)} עד ${shortDate(clash.stay.end)}` : `${quotedSpace(space)} תפוס על ידי ${unit} עד ${shortDate(clash.stay.end)}`;
}

/** One stay changed: `before` null - a new stay; `after` null - deleted. */
export interface StayChange {
  before: Stay | null;
  after: (Placed & { id: string }) | null;
}

export const PLAN_CHANGED = 'אי אפשר להעביר שיבוץ לתוכנית אחרת';

/**
 * A stay of draft B or C copied from the other draft (see Stay.copiedFrom) is read only there for
 * the draft's editors: it is changed in its own draft and copied again. The administrator may change
 * it (a copy again from that draft replaces the change), as a merged stay of draft A may be changed.
 */
export const copiedReadOnly = (stay: Pick<Stay, 'plan' | 'copiedFrom'>, user: Who | null | undefined) =>
  stay.copiedFrom && stay.plan !== 'A' && user?.role !== ADMIN ? stay.copiedFrom : undefined;
/** Why a read-only copy cannot be changed (also the note in its bubble). */
export const COPIED_READ_ONLY = (from: Draft) => `הועתק מ${planName(from)} – כאן לקריאה בלבד. שינויים עושים ב${planName(from)}, ואז מעתיקים שוב.`;
/** Any change of a stay in an inactive space (in it, into it or out of it) - for everyone; its stays stay as they are. */
export const SPACE_INACTIVE_CHANGE = (spaceName: string) => `המרחב ${quotedSpace(spaceName)} לא פעיל, ואי אפשר לשנות בו שיבוצים. השיבוצים שכבר בו נשארים.`;

/** The refusals that are about who may do it (status 403 on the site), as opposed to the dates or a clash. */
const PERMISSION_PROBLEMS = new Set([
  APPROVED_READ_ONLY, DRAFT_NOT_YOURS, NOT_BELOW_YOU, NOT_UNDER_OWNER, PAST_ADMIN_ONLY, RUNNING_ADMIN_ONLY, RUNNING_UNIT_ADMIN_ONLY, COPIED_READ_ONLY('B'), COPIED_READ_ONLY('C'),
]);
export const isPermissionProblem = (problem: string) => PERMISSION_PROBLEMS.has(problem);

/**
 * Why a change of one or more stays of a plan may not be saved, or "" - the one check of the
 * graph's preview and of the site's save (files/occupancy.ts), so the two always agree: a stay copied
 * from the other draft into B or C is read only for its editors (see copiedReadOnly); each stay by placementProblem, an inactive space (nothing changes in it, for an administrator too) and timeProblem (a deleted one: the plan and its מסגרת, see placementProblem
 * with the stay kept), then a clash with any other stay of the plan, the stays changed together
 * counted as they will be (a handover: the one ending, the other starting the next day).
 */
export function stayChangeProblem(user: Who | null | undefined, rules: Rules, stays: Stay[], changes: StayChange[], today: string): string {
  for (const { before, after } of changes) {
    if (before && after && before.plan !== after.plan) return PLAN_CHANGED;
    const copied = before ? copiedReadOnly(before, user) : undefined;
    if (copied) return COPIED_READ_ONLY(copied);
    const problem = after ? placementProblem(user, rules, after, before) : before ? placementProblem(user, rules, before, before) : '';
    if (problem) return problem;
    // A stay ends in the year it starts (a hard cut at 31.12).
    if (after && crossesYear(after)) return CROSSES_YEAR(Number(after.start.slice(0, 4)));
    // An inactive space keeps its stays as they are: nothing placed in it, changed in it, moved out of it or deleted from it.
    for (const spaceId of new Set([before?.spaceId, after?.spaceId])) {
      const space = spaceId ? rules.spaces.find((candidate) => candidate.id === spaceId) : undefined;
      if (space && !space.active) return after && after.spaceId === space.id && (!before || before.spaceId !== space.id) ? SPACE_INACTIVE(space.name) : SPACE_INACTIVE_CHANGE(space.name);
    }
    const time = timeProblem(user, before, after, today);
    if (time) return time;
  }
  const touched = new Set(changes.map((change) => change.before?.id).filter(Boolean));
  const afters = changes.flatMap((change) => (change.after ? [change.after as Stay] : []));
  const pool = [...stays.filter((stay) => !touched.has(stay.id)), ...afters];
  for (const after of afters) {
    const [clash] = clashes(pool, after);
    if (clash) return clashText(clash, rules.units, rules.spaces);
  }
  return '';
}

// ---------- gaps, compare ----------

/** A gap between two stays of a space: days with no stay, after its first stay and before its last (per year: cut at the year's edges, see holes). */
export interface Hole {
  spaceId: string;
  from: string;
  to: string;
}

/**
 * The gaps of each space in a plan (see Hole), by space and day. They block a draft's approval. With
 * `year`: the gaps of that year only (approving is per year) - among its stays, and at its edges a gap
 * that runs across the year (user, 6.12, "1": "כל שנה בודקת רווחים עד הקצה שלה"): when a space's
 * stays of `year` end before 31.12 and the same plan has a later stay of that space (in a later year),
 * the days up to 31.12; when they start after 1.1 and the same plan has an earlier stay of that space,
 * the days from 1.1. A space with no stay of the plan in `year` has no gaps in it; a space with nothing
 * after (or before) its stays has no gap at that edge.
 */
export function holes(stays: Stay[], plan: Plan, year?: number): Hole[] {
  const found: Hole[] = [];
  const bySpace = new Map<string, Stay[]>();
  const ofYear = inPlanYear(year);
  for (const stay of stays) {
    if (stay.plan !== plan || !ofYear(stay)) continue;
    const list = bySpace.get(stay.spaceId);
    if (list) list.push(stay);
    else bySpace.set(stay.spaceId, [stay]);
  }
  const first = year === undefined ? '' : `${year}-01-01`;
  const last = year === undefined ? '' : `${year}-12-31`;
  for (const [spaceId, list] of bySpace) {
    const sorted = [...list].sort((a, b) => a.start.localeCompare(b.start) || a.end.localeCompare(b.end));
    let reach = sorted[0].end;
    if (year !== undefined) {
      // The edge at 1.1: how far the plan's earlier stays of the space (of earlier years) reach.
      let before = '';
      for (const stay of stays) {
        if (stay.plan === plan && stay.spaceId === spaceId && stay.start < first && stay.end > before) before = stay.end;
      }
      if (before) {
        const from = before >= first ? addDays(before, 1) : first;
        if (sorted[0].start > from) found.push({ spaceId, from, to: addDays(sorted[0].start, -1) });
        if (before > reach) reach = before;
      }
    }
    for (const stay of sorted.slice(1)) {
      if (stay.start > addDays(reach, 1)) found.push({ spaceId, from: addDays(reach, 1), to: addDays(stay.start, -1) });
      if (stay.end > reach) reach = stay.end;
    }
    // The edge at 31.12: only when the plan has a later stay of the space (of a later year).
    if (year !== undefined && reach < last && stays.some((stay) => stay.plan === plan && stay.spaceId === spaceId && stay.start > last)) {
      found.push({ spaceId, from: addDays(reach, 1), to: last });
    }
  }
  return found.sort((a, b) => a.spaceId.localeCompare(b.spaceId) || a.from.localeCompare(b.from));
}

/** What a draft changes against the approved plan (matched by originId). */
export interface Comparison {
  added: Stay[];
  /** Days, space or מסגרת changed: the approved stay and the draft's. */
  changed: { before: Stay; after: Stay }[];
  /** Approved stays the draft has no copy of. */
  removed: Stay[];
}

const sameStay = (a: Placed, b: Placed) => a.spaceId === b.spaceId && a.unitId === b.unitId && a.start === b.start && a.end === b.end;

/** The compare of a draft with the approved plan; with `year`, of the stays of that year only (each side). */
export function compareToApproved(stays: Stay[], plan: Draft, year?: number): Comparison {
  const ofYear = inPlanYear(year);
  const approved = new Map(stays.filter((stay) => stay.plan === APPROVED && ofYear(stay)).map((stay) => [stay.id, stay]));
  const matched = new Set<string>();
  const result: Comparison = { added: [], changed: [], removed: [] };
  for (const stay of stays) {
    if (stay.plan !== plan || !ofYear(stay)) continue;
    const origin = stay.originId && !matched.has(stay.originId) ? approved.get(stay.originId) : undefined;
    if (!origin) {
      result.added.push(stay);
      continue;
    }
    matched.add(origin.id);
    if (!sameStay(origin, stay)) result.changed.push({ before: origin, after: stay });
  }
  result.removed = [...approved.values()].filter((stay) => !matched.has(stay.id));
  return result;
}

// ---------- a new stay ("+") ----------

export type DurationKind = 'weeks7' | 'months4';
export const DURATION_LABEL: Record<DurationKind, string> = { weeks7: '7 שבועות', months4: '4 חודשים' };

/** One of the fixed lengths of a new stay (besides "אחר", a date chosen). */
export interface DurationChoice {
  kind: DurationKind;
  label: string;
  /** The last day: cut to the day before the next stay in the space, inside a gap (`cut`), or to 31.12 (`yearCut`). */
  end: string;
  cut: boolean;
  /** Cut at the end of the year (see YEAR_CUT): the length would run into the next year. */
  yearCut: boolean;
  /** It would clash with another stay of the מסגרת: why, in words ("4 חודשים – גדוד 11 ב'דרום' מ־20.07"). */
  disabled: string;
}

/** The first stay of the space in the plan that starts after `start`, if any (where a stay in a gap must end). */
export const nextStay = (stays: Stay[], plan: Plan, spaceId: string, start: string) =>
  stays.filter((stay) => stay.plan === plan && stay.spaceId === spaceId && stay.start > start).sort((a, b) => a.start.localeCompare(b.start))[0];

/**
 * The fixed lengths offered for a new stay of `unitId` in a space from `start` ("7 שבועות", "4
 * חודשים"): each cut to the day before the next stay of the space, and never past 31.12 of its year
 * (`yearCut`); one that would put the מסגרת in two spaces at once is disabled, with the reason.
 */
export function durationChoices(stays: Stay[], plan: Plan, spaceId: string, unitId: string, start: string, units: Units, spaces: Space[]): DurationChoice[] {
  const next = nextStay(stays, plan, spaceId, start);
  return (['weeks7', 'months4'] as DurationKind[]).map((kind) => {
    const full = kind === 'weeks7' ? weeksEnd(start, 7) : monthsEnd(start, 4);
    const last = yearEndOf(start);
    const cut = !!next && next.start <= full && addDays(next.start, -1) <= last;
    const yearCut = !cut && full > last;
    const end = cut ? addDays(next.start, -1) : yearCut ? last : full;
    const label = DURATION_LABEL[kind];
    const other = clashes(stays, { plan, spaceId, unitId, start, end }).find((clash) => clash.kind === 'unit');
    const disabled = other
      ? `${label} – ${stayUnitName(other.stay, units)} ב${quotedSpace(spaceNameOf(spaces, other.stay.spaceId))} מ־${shortDate(other.stay.start)}`
      : '';
    return { kind, label, end, cut, yearCut, disabled };
  });
}

/**
 * The מסגרות offered for a new stay in a space from `start`: those the user may place in the plan
 * that the space lets in, and that are free that day (in no other stay of the plan).
 */
export function freeUnits(user: Who | null | undefined, rules: Rules, stays: Stay[], plan: Plan, spaceId: string, start: string): Unit[] {
  const space = rules.spaces.find((candidate) => candidate.id === spaceId);
  if (!space || !space.active) return [];
  const placeable = placeableUnits(user, rules.units, rules.settings, plan);
  const busy = new Set(stays.filter((stay) => stay.plan === plan && stay.start <= start && stay.end >= start).map((stay) => stay.unitId));
  return unitTree(rules.units).map(({ unit }) => unit)
    .filter((unit) => placeable.has(unit.id) && !busy.has(unit.id) && classificationAllows(space, unit.id, rules.units));
}

/**
 * The מסגרות shown in the new-stay window from `start`: those the user may place in the plan that the
 * space lets in (as freeUnits, in the order of the tree), each with why it cannot come in that day
 * (`busy`: "גדוד 71 כבר ב'מבנה 71' עד 30.06"), or '' when it is free - the busy ones are shown greyed out.
 */
export function newStayUnits(user: Who | null | undefined, rules: Rules, stays: Stay[], plan: Plan, spaceId: string, start: string) {
  const space = rules.spaces.find((candidate) => candidate.id === spaceId);
  if (!space || !space.active) return [];
  const placeable = placeableUnits(user, rules.units, rules.settings, plan);
  return unitTree(rules.units).map(({ unit }) => unit)
    .filter((unit) => placeable.has(unit.id) && classificationAllows(space, unit.id, rules.units))
    .map((unit) => {
      const there = stays.find((stay) => stay.plan === plan && stay.unitId === unit.id && stay.start <= start && stay.end >= start);
      return { id: unit.id, name: unit.name, busy: there ? clashText({ kind: 'unit', stay: there }, rules.units, rules.spaces) : '' };
    });
}

// ---------- a מסגרת deleted ----------

/** What deleting a מסגרת does to its stays (see removeUnitStays): `cut` running ones end today, `removed` future ones go. */
export function unitDeletionEffect(stays: Stay[], unitId: string, today: string) {
  const mine = stays.filter((stay) => stay.unitId === unitId);
  return {
    cut: mine.filter((stay) => stay.start <= today && stay.end > today).length,
    removed: mine.filter((stay) => stay.start > today).length,
  };
}

/** What the delete confirmation adds about stays, or "" when the מסגרת has none from today on. */
export function unitDeletionNote({ cut, removed }: { cut: number; removed: number }) {
  if (!cut && !removed) return '';
  const running = cut === 1 ? 'השיבוץ שלה שנמשך עכשיו יסתיים היום' : `${cut} שיבוצים שלה שנמשכים עכשיו יסתיימו היום`;
  const future = removed === 1 ? 'שיבוץ עתידי אחד שלה יימחק' : `${removed} שיבוצים עתידיים שלה יימחקו`;
  const parts = cut && removed ? `${running}, ו${removed === 1 ? '' : '־'}${future}` : cut ? running : future;
  return `בגרף "תעסוקה" (בתוכנית המאושרת ובטיוטות): ${parts}. שיבוצים שכבר הסתיימו יישארו בגרף עם השם שלה.`;
}

/**
 * The same note for an editor's request to delete a מסגרת, shown to the administrator who decides
 * it (see unitDeletionNote); "" for any other request, or a מסגרת with no stays from today on.
 */
export function requestDeletionNote(request: { subject: string; action: string; targetId: string }, stays: Stay[], today: string) {
  if (request.subject !== 'מסגרת' || request.action !== 'מחיקה') return '';
  return unitDeletionNote(unitDeletionEffect(stays, request.targetId, today));
}

/**
 * Deleting a מסגרת, in every plan: a stay running today now ends today, stays that start later are
 * deleted, and those already over stay. Every stay left keeps the מסגרת's name (`unitName`). Made
 * again (a save cut short) it changes nothing more.
 */
export function removeUnitStays(stays: Stay[], unitId: string, unitName: string, today: string, now: string, by: string): Stay[] {
  return stays.flatMap((stay) => {
    if (stay.unitId !== unitId) return [stay];
    if (stay.start > today) return [];
    const kept = { ...stay, unitName: stay.unitName ?? unitName };
    if (stay.end > today) return [{ ...kept, end: today, version: stay.version + 1, updatedAt: now, updatedBy: by }];
    return [kept];
  });
}

/** The stays of a מסגרת from today on (the warning before it is unmarked "ניתן לשיבוץ"), by day. */
export const futureStaysOf = (stays: Stay[], unitId: string, today: string) =>
  stays.filter((stay) => stay.unitId === unitId && stay.end >= today).sort((a, b) => a.start.localeCompare(b.start) || PLANS.indexOf(a.plan) - PLANS.indexOf(b.plan));

/** The warning before a מסגרת is unmarked "ניתן לשיבוץ" while it has stays from today on (listed after `text`). */
export function unmarkWarning(unitName: string, count: number) {
  return {
    title: `להסיר את הסימון "ניתן לשיבוץ" של ${unitName}?`,
    text: count === 1 ? `יש שיבוץ עתידי אחד של ${unitName}:` : `יש ${count} שיבוצים עתידיים של ${unitName}:`,
    after: 'השיבוצים האלה יישארו. כל עוד היא לא מסומנת, לא יהיה אפשר להוסיף לה שיבוצים חדשים.',
  };
}

/** The stays from today on that a space narrowed to `next` would no longer let in (a warning only: they stay). */
export function narrowedStays(stays: Stay[], space: Space, next: Pick<Space, 'unitId' | 'classification'>, units: Units, today: string) {
  return stays.filter((stay) => stay.spaceId === space.id && stay.end >= today
    && classificationAllows(space, stay.unitId, units) && !classificationAllows(next, stay.unitId, units));
}

// ---------- whole plans: approve, copy, reset ----------

/** Gives an id for a new stay, the same one each time it is asked about the same key (chosen outside the change). */
export type IdFor = (key: string) => string;

/** A source of ids that gives each key one id, for the life of one action (so a save made again gives the same ones). */
export function idsOnce(make: () => string): IdFor {
  const ids = new Map<string, string>();
  return (key) => {
    if (!ids.has(key)) ids.set(key, make());
    return ids.get(key)!;
  };
}

interface Stamp {
  /** ISO time of the action, chosen outside the change. */
  now: string;
  /** Username of whoever acts. */
  by: string;
}

/**
 * "איפוס": the draft is emptied - with `year`, of that year's stays only (the other years stay). Made again, the same.
 */
export const resetDraft = (stays: Stay[], plan: Draft, year?: number): Stay[] => {
  const ofYear = inPlanYear(year);
  return stays.filter((stay) => stay.plan !== plan || !ofYear(stay));
};

/**
 * Replaces draft `to` with a copy of plan `from` ("העתק מהמאושרת"; a copy from another draft is a
 * merge of its part, see mergePlan): each copy gets an id of its own (`idFor`, by the source stay's id) and is linked to the
 * approved stay it stands for (the approved stay itself, or the source's own link). With `year`, only
 * the stays of that year are replaced and copied; the draft's other years stay. Made again on data it
 * already changed, it gives the same draft.
 */
export function copyPlan(stays: Stay[], from: Plan, to: Draft, idFor: IdFor, { now, by }: Stamp, year?: number): Stay[] {
  const ofYear = inPlanYear(year);
  const copies = stays.filter((stay) => stay.plan === from && ofYear(stay)).map((stay): Stay => {
    const { unitName, originId } = stay;
    const origin = from === APPROVED ? stay.id : originId;
    return {
      id: idFor(stay.id), plan: to, spaceId: stay.spaceId, unitId: stay.unitId, start: stay.start, end: stay.end,
      ...(origin ? { originId: origin } : {}), ...(unitName ? { unitName } : {}), version: 1, updatedAt: now, updatedBy: by,
    };
  });
  return [...stays.filter((stay) => stay.plan !== to || !ofYear(stay)), ...copies];
}

/** A draft with no owner has no part to copy. */
export const NO_DRAFT_OWNER = (from: Draft) => `ל${planName(from)} אין מסגרת בעלים – אין ממנה מה להעתיק`;

/**
 * "The part" of draft B or C (user: "אני רוצה רק כאילו לקחת את מה שרלוונטי אליו"): its stays of its
 * owner and the מסגרות beneath it, in any space - not what it copied itself from the other draft.
 * `units`: those of the part (the owner and beneath). Null for a draft with no owner.
 */
export function draftPart(stays: Stay[], units: Units, settings: Pick<SiteSettings, 'draftOwners'>, from: Draft, year?: number) {
  const owner = draftOwner(settings, units, from);
  if (!owner) return null;
  const partUnits = withDescendants(units, [owner.id]);
  const ofYear = inPlanYear(year);
  return { owner, units: partUnits, stays: stays.filter((stay) => stay.plan === from && ofYear(stay) && partUnits.has(stay.unitId) && !stay.copiedFrom) };
}

/** A stay of the part that is not copied: it clashes (see clashes) with a stay that stays in the draft. */
export interface SkippedStay {
  stay: Stay;
  clash: StayClash;
}

export interface Merge {
  /** All the stays after the merge. */
  stays: Stay[];
  /** The new copies. */
  added: Stay[];
  /** The draft's stays that go: its stays of the part's מסגרות, earlier copies from that draft among them. */
  replaced: Stay[];
  /** The part's stays not copied, each with the stay it clashes with. */
  skipped: SkippedStay[];
}

/**
 * Copying the part of draft `from` (see draftPart) into draft `to` - "שילוב" into draft A ("ושאצלי
 * בעצם יהיה שילוב של שניהם"), "העתקה" between B and C ("ואז הם יכולים לראות מה כל אחד עשה"): the
 * draft's stays of the part's מסגרות go (earlier copies from `from` among them - a copy made again
 * replaces them), and each stay of the part is copied in, marked `copiedFrom`, unless it clashes
 * with a stay that stays (the same space, or the same מסגרת elsewhere, on a shared day) - those are
 * skipped and listed. The other stays of the draft are not changed. Not checked against the rules of
 * who may place what or when (as "העתק מהמאושרת"). Each copy keeps the source's link to the approved
 * plan, and gets its id from `idFor` (by the source stay's id), so made again on data it already
 * changed, it gives the same stays. Refused for a draft with no owner, and into itself. With `year`,
 * only the stays of that year are taken and replaced; the other years of both drafts stay.
 */
export function mergePlan(
  stays: Stay[], units: Units, settings: Pick<SiteSettings, 'draftOwners'>, from: Draft, to: Draft, idFor: IdFor, { now, by }: Stamp, year?: number,
): Merge {
  if (from === 'A' || from === to) throw new ApiError(400, 'אפשר להעתיק רק מטיוטה ב\' או ג\' אל טיוטה אחרת');
  const part = draftPart(stays, units, settings, from, year);
  if (!part) throw new ApiError(400, NO_DRAFT_OWNER(from));
  const ofYear = inPlanYear(year);
  const goes = (stay: Stay) => stay.plan === to && ofYear(stay) && (stay.copiedFrom === from || part.units.has(stay.unitId));
  const replaced = stays.filter(goes);
  const kept = stays.filter((stay) => !goes(stay));
  const added: Stay[] = [];
  const skipped: SkippedStay[] = [];
  const source = [...part.stays].sort((a, b) => a.start.localeCompare(b.start) || a.spaceId.localeCompare(b.spaceId) || a.id.localeCompare(b.id));
  for (const stay of source) {
    const { unitName, originId } = stay;
    const copy: Stay = {
      id: idFor(stay.id), plan: to, spaceId: stay.spaceId, unitId: stay.unitId, start: stay.start, end: stay.end,
      ...(originId ? { originId } : {}), ...(unitName ? { unitName } : {}), copiedFrom: from, copiedAt: now, version: 1, updatedAt: now, updatedBy: by,
    };
    const [clash] = clashes([...kept, ...added], copy);
    if (clash) skipped.push({ stay, clash });
    else added.push(copy);
  }
  return { stays: [...kept, ...added], added, replaced, skipped };
}

/**
 * Whether a merge would leave draft `to` as it is: the same stays - space, מסגרת, days, the approved
 * stay each stands for and the draft each was copied from - whatever their ids and times.
 */
export function sameDraft(before: Stay[], after: Stay[], to: Draft, year?: number) {
  const ofYear = inPlanYear(year);
  const keys = (list: Stay[]) => list.filter((stay) => stay.plan === to && ofYear(stay))
    .map((stay) => `${stay.spaceId}|${stay.unitId}|${stay.start}|${stay.end}|${stay.originId ?? ''}|${stay.copiedFrom ?? ''}`).sort().join('\n');
  return keys(before) === keys(after);
}

/**
 * Approving draft `plan`: the approved plan becomes the same as the draft (the other drafts are not
 * changed). Each draft stay is matched to its approved stay by originId, which keeps its id (so the
 * other drafts' links stay); a new one gets a new id (`idFor`, by the draft stay's id), and the
 * draft stay is linked to it. An approved stay that did not change keeps its version. Refused while
 * the draft has gaps (see holes), and while it has no stays at all (EMPTY_DRAFT_APPROVAL). With `year`,
 * per year: the approved plan's stays of that year become the same as the draft's stays of that
 * year (a draft stay is matched only to an approved stay of the same year), and every other year of
 * the approved plan stays as it is; the gaps and the empty check are of that year. Made again on data
 * it already changed, it changes nothing more.
 */
export function approveDraft(stays: Stay[], plan: Draft, idFor: IdFor, { now, by }: Stamp, year?: number): Stay[] {
  const ofYear = inPlanYear(year);
  if (!stays.some((stay) => stay.plan === plan && ofYear(stay))) throw new ApiError(409, year === undefined ? EMPTY_DRAFT_APPROVAL : EMPTY_DRAFT_YEAR(year));
  if (holes(stays, plan, year).length) throw new ApiError(409, HOLES_BLOCK_APPROVAL);
  const approved = new Map(stays.filter((stay) => stay.plan === APPROVED && ofYear(stay)).map((stay) => [stay.id, stay]));
  const used = new Set<string>();
  const next: Stay[] = [];
  const draft = stays.filter((stay) => stay.plan === plan && ofYear(stay)).map((stay) => {
    const kept = stay.originId && approved.has(stay.originId) && !used.has(stay.originId) ? stay.originId : idFor(stay.id);
    used.add(kept);
    const old = approved.get(kept);
    const { unitName } = stay;
    next.push(old && sameStay(old, stay) ? old : {
      id: kept, plan: APPROVED, spaceId: stay.spaceId, unitId: stay.unitId, start: stay.start, end: stay.end,
      ...(unitName ? { unitName } : {}), version: (old?.version ?? 0) + 1, updatedAt: now, updatedBy: by,
    });
    return stay.originId === kept ? stay : { ...stay, originId: kept };
  });
  const draftIds = new Set(draft.map((stay) => stay.id));
  return [
    ...stays.filter((stay) => (stay.plan !== APPROVED || !ofYear(stay)) && !draftIds.has(stay.id)),
    ...draft,
    ...next,
  ];
}

/** Whether approving a draft would change nothing: it is the same as the approved plan, stay by stay (see compareToApproved). */
export function sameAsApproved(stays: Stay[], plan: Draft, year?: number) {
  const { added, changed, removed } = compareToApproved(stays, plan, year);
  return !added.length && !changed.length && !removed.length;
}

/**
 * Whether draft `to` already holds what a copy of plan `from` would give (see copyPlan): the same
 * stays - space, מסגרת, days and the approved stay each stands for - whatever their ids and times.
 * Two empty plans are the same. A stay of draft `to` marked as copied from another draft (copiedFrom)
 * is never the same - the copy drops the mark ("העתק מהמאושרת" removes the copies' marks).
 */
export function sameAsCopy(stays: Stay[], from: Plan, to: Draft, year?: number) {
  const ofYear = inPlanYear(year);
  if (stays.some((stay) => stay.plan === to && ofYear(stay) && stay.copiedFrom)) return false;
  const key = (stay: Stay, origin: string | undefined) => `${stay.spaceId}|${stay.unitId}|${stay.start}|${stay.end}|${origin ?? ''}`;
  const source = stays.filter((stay) => stay.plan === from && ofYear(stay)).map((stay) => key(stay, from === APPROVED ? stay.id : stay.originId)).sort();
  const target = stays.filter((stay) => stay.plan === to && ofYear(stay)).map((stay) => key(stay, stay.originId)).sort();
  return source.join('\n') === target.join('\n');
}

/** The action of the one change log line a draft's approval writes (see approvalLine). */
export const DRAFT_APPROVED = 'אישור טיוטה';

/**
 * The one line "שינויים אחרונים" gets for a draft's approval (user: "בשינויים אחרונים שיופיע רק אישור של
 * תכנית"); it names the year approved: "המנהל אישר את טיוטה א' לשנת 2027 כתוכנית מאושרת".
 */
export const approvalLine = (plan: Draft, year?: number) =>
  `המנהל אישר את ${planName(plan)}${year === undefined ? '' : ` לשנת ${year}`} כתוכנית מאושרת`;

/** The label of the safety copy kept before each whole-plan action ("לפני אישור טיוטה א' – 2027"). */
export const planCopyLabel = (action: 'approve' | 'reset' | 'copy', plan: Draft, year?: number) => {
  const name = `${planName(plan)}${year === undefined ? '' : ` – ${year}`}`;
  return action === 'approve' ? `לפני אישור ${name}` : action === 'reset' ? `לפני איפוס ${name}` : `לפני העתקה אל ${name}`;
};

// ---------- the one-time split of stays that cross the year ----------

/** The one line "שינויים אחרונים" gets when stays that crossed the year were split (with the "תעסוקה" tag, as an approval). */
export const SPLIT_LINE = 'שיבוצים שחצו שנה פוצלו';
/** The label of the safety copy kept before the split. */
export const SPLIT_COPY_LABEL = 'לפני פיצול שיבוצים שחצו שנה';

/**
 * The stays split at the end of each year (user, "1": "split automatically once into two parts"),
 * in every plan: a stay that crosses 31.12 becomes one part per year - the first keeps its id (a new
 * version), the others get an id from `idFor` (by the stay's id and the year, so a save made again
 * gives the same ones) and version 1; each part keeps its plan, space, מסגרת, kept name and copy
 * marks. A draft stay's link to the approved plan (`originId`) goes to the part of the approved stay
 * in its own year, so the compare of each year still matches them. `split`: how many stays were
 * split (none: nothing to do; made again after it was saved, none are left).
 */
export function splitCrossingStays(stays: Stay[], idFor: IdFor, { now, by }: Stamp): { stays: Stay[]; split: number; changed: boolean } {
  const whole = /^\d{4}-\d{2}-\d{2}$/;
  const splits = (stay: Stay) => whole.test(stay.start) && whole.test(stay.end) && stay.start.slice(0, 4) < stay.end.slice(0, 4);
  const yearOf = (date: string) => Number(date.slice(0, 4));
  const partId = (id: string, year: number) => idFor(`${id}|${year}`);
  const crossingApproved = new Map(stays.filter((stay) => stay.plan === APPROVED && splits(stay)).map((stay) => [stay.id, stay]));
  /** The approved stay a stay of `year` stands for, once the approved one is split. */
  const linkIn = (originId: string | undefined, year: number) => {
    const origin = originId ? crossingApproved.get(originId) : undefined;
    if (!origin || year <= yearOf(origin.start) || year > yearOf(origin.end)) return originId;
    return partId(origin.id, year);
  };
  let split = 0;
  let changed = false;
  const result = stays.flatMap((stay): Stay[] => {
    if (!splits(stay)) {
      const link = stay.plan === APPROVED ? stay.originId : linkIn(stay.originId, yearOf(stay.start));
      if (link === stay.originId) return [stay];
      changed = true;
      return [{ ...stay, originId: link! }];
    }
    split += 1;
    changed = true;
    const { originId: _origin, ...rest } = stay;
    const parts: Stay[] = [];
    for (let year = yearOf(stay.start); year <= yearOf(stay.end); year += 1) {
      const first = year === yearOf(stay.start);
      const link = stay.plan === APPROVED ? undefined : linkIn(stay.originId, year);
      parts.push({
        ...rest,
        id: first ? stay.id : partId(stay.id, year),
        start: first ? stay.start : `${year}-01-01`,
        end: year === yearOf(stay.end) ? stay.end : `${year}-12-31`,
        ...(link ? { originId: link } : {}),
        version: first ? stay.version + 1 : 1,
        updatedAt: now,
        updatedBy: by,
      });
    }
    return parts;
  });
  return { stays: result, split, changed };
}

// ---------- whole plans: changed meanwhile ----------

/**
 * A short mark of a plan's stays as they are now (each one's id, version, space, מסגרת and days):
 * the screen sends the marks of the plans it showed with a whole-plan action (approve, "איפוס",
 * copy), and the site refuses the action when a plan changed since (see planChangedProblem).
 */
export function planMark(stays: Stay[], plan: Plan) {
  const keys = stays.filter((stay) => stay.plan === plan)
    .map((stay) => `${stay.id}:${stay.version}:${stay.spaceId}:${stay.unitId}:${stay.start}:${stay.end}`).sort();
  const text = keys.join('|');
  // FNV-1a, 32 bits: short enough to send, and any change of a stay changes it.
  let hash = 0x811c9dc5;
  for (let index = 0; index < text.length; index += 1) hash = Math.imul(hash ^ text.charCodeAt(index), 0x01000193) >>> 0;
  return `${keys.length}-${hash.toString(36)}`;
}

/** The marks of the plans a whole-plan action reads, as the screen sends them (see planMark). */
export const planMarks = (stays: Stay[], plans: Plan[]): Partial<Record<Plan, string>> =>
  Object.fromEntries(plans.map((plan) => [plan, planMark(stays, plan)]));

/** A plan changed by someone else after the screen showed it: "טיוטה ב' עודכנה בינתיים…". */
export const PLAN_CHANGED_MEANWHILE = (plan: Plan) => `${planName(plan)} עודכנה בינתיים על ידי משתמש אחר. יש לרענן ולנסות שוב.`;

/**
 * Why a whole-plan action may not go ahead because a plan it reads changed since the screen showed
 * it (`seen`: the marks the screen sent, see planMarks), or "". A plan with no mark sent is not
 * checked.
 */
export function planChangedProblem(stays: Stay[], seen: unknown, plans: Plan[]) {
  if (!seen || typeof seen !== 'object') return '';
  for (const plan of plans) {
    const mark = (seen as Record<string, unknown>)[plan];
    if (typeof mark === 'string' && mark !== planMark(stays, plan)) return PLAN_CHANGED_MEANWHILE(plan);
  }
  return '';
}

// ---------- settings: the owners of the drafts ----------

/**
 * The stored owners of drafts B and C as the "מרחבים" tab shows them: an owner that is gone or no
 * longer a top מסגרת (moved beneath another) counts as none (see draftOwner).
 */
export function liveDraftOwners(units: Units, owners: { B?: string; C?: string }) {
  const live: { B?: string; C?: string } = {};
  for (const plan of ['B', 'C'] as const) {
    const id = owners[plan];
    if (id && topUnitOf(units, id)?.id === id && units.some((candidate) => candidate.id === id)) live[plan] = id;
  }
  return live;
}

/**
 * Why the owners of drafts B and C cannot be saved as given, or "": each one a top מסגרת (or none),
 * and not the same מסגרת for both. Give it the stored owners through liveDraftOwners, so a stale one
 * (no longer a top מסגרת) does not block saving the other draft's owner.
 */
export function draftOwnersProblem(units: Units, owners: { B?: string; C?: string }) {
  for (const id of [owners.B, owners.C]) {
    if (!id) continue;
    const unit = units.find((candidate) => candidate.id === id);
    if (!unit || topUnitOf(units, id)?.id !== id) return OWNER_NOT_TOP;
  }
  return owners.B && owners.B === owners.C ? SAME_DRAFT_OWNER : '';
}

/** The confirm line before a draft passes to another owner: its stays stay and pass with it. */
export function ownerChangeText(plan: Draft, count: number, unitName: string) {
  const draft = planName(plan);
  const owner = unitName ? `של ${unitName}` : 'של מנהל המערכת בלבד';
  if (count === 0) return `${draft} ריקה. מעכשיו היא תהיה ${owner}.`;
  return `ב${draft} יש ${count === 1 ? 'שיבוץ אחד. הוא יישאר' : `${count} שיבוצים. הם יישארו`}, והטיוטה תהיה ${owner}.`;
}

// ---------- settings: spaces ----------

/** Who may be placed in a space, in words (under the classification choices of the space's window). */
export function spaceClassHint(classification: Space['classification'], unitName: string, topName: string) {
  if (classification === 'מקומי') return `רק ${unitName} ומסגרות שמתחתיה`;
  if (classification === 'משותף') return `כל המסגרות תחת ${topName}`;
  return 'כל המסגרות שניתנות לשיבוץ';
}

/** Why a space with stays cannot be deleted (`count` in every plan). */
export const spaceInUse = (count: number) =>
  `אי אפשר למחוק מרחב שיש בו שיבוצים (${count}). אפשר להפוך אותו ל"לא פעיל" – השורה תישאר בגרף, אבל לא יהיה אפשר לשבץ בה.`;

/**
 * The warning when a space is narrowed (by its classification, or else by its responsible מסגרת):
 * its title, and the line before the list of stays (they stay).
 */
export function spaceNarrowingWarning(classification: Space['classification'], spaceName: string, count: number, byClassification = true) {
  return {
    title: byClassification
      ? `הסיווג "${classification}" מצמצם את המסגרות שאפשר לשבץ ב${quotedSpace(spaceName)}`
      : `החלפת המסגרת האחראית מצמצמת את המסגרות שאפשר לשבץ ב${quotedSpace(spaceName)}`,
    text: count === 1
      ? 'שיבוץ עתידי אחד הוא של מסגרת שאחרי השינוי לא יהיה אפשר לשבץ במרחב. הוא יישאר במקומו:'
      : `${count} שיבוצים עתידיים הם של מסגרות שאחרי השינוי לא יהיה אפשר לשבץ במרחב. הם יישארו במקומם:`,
  };
}

/** After a stay in a list of the settings: its plan, when not the approved one (" (טיוטה ב')"). */
export const planSuffix = (plan: Plan) => (plan === APPROVED ? '' : ` (${planName(plan)})`);

/** A stay in a list of the settings: "דרום · 01/03/2031 – 30/06/2031", and its plan (see planSuffix). */
export const stayLine = (stay: Stay, spaces: Space[], show: (start: string, end: string) => string) =>
  `${spaceNameOf(spaces, stay.spaceId) || 'מרחב שנמחק'} · ${show(stay.start, stay.end)}${planSuffix(stay.plan)}`;
