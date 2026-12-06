// SharePoint version, "תעסוקה" (occupancy): the spaces (מרחבים), the "ניתן לשיבוץ" mark and the
// occupancy colour of the מסגרות, the owners of drafts B and C, and the actions on a whole plan -
// approving a draft, "איפוס" and copying. The rules themselves are in occupancyRules.ts. Settings are
// an administrator's; the stays are kept in calendar-spaces.txt (see SPACES_FILE).
import { type Change, type Draft, HOLIDAYS, type Plan, type Space, type Stay, type Unit } from '../types.ts';
import { addDays, israelIsoDate, showDate } from '../dates.ts';
import { COLOR_NOT_OFFERED, isTableColor } from '../palette.ts';
import { classificationOf, isClassification } from '../locationRules.ts';
import {
  APPROVE_A_ONLY, APPROVED, approvalLine, approveDraft, copyPlan, DRAFT_APPROVED, draftOwnersProblem, mergePlan, sameDraft, idsOnce, inPlanYear, liveDraftOwners, isDraft, isPlan, maySeePlan,
  isPermissionProblem, mayResetDraft, narrowedStays, orderedSpaces, planChangedProblem, planCopyLabel, sameAsApproved, sameAsCopy, quotedSpace, removeUnitStays, reorderSpaces, resetDraft, spaceInUse,
  SPLIT_COPY_LABEL, SPLIT_LINE, splitCrossingStays, type StayChange, stayChangeProblem,
} from '../occupancyRules.ts';
import type { Data } from './database.ts';
import { ADMIN, ApiError, nameKey, newId } from './rules.ts';
import { type Context, missingAtFirst, text } from './context.ts';

export { DRAFT_APPROVED };

const SPACE_NOT_FOUND = 'המרחב לא נמצא';
const UNIT_NOT_FOUND = 'המסגרת לא נמצאה';

// ---------- spaces ----------

/** The spaces in their order (see orderedSpaces), for everyone (the occupancy graph is shown to visitors too). */
export async function listSpaces(ctx: Context) {
  return orderedSpaces((await ctx.data()).spaces);
}

/**
 * A new order of the spaces (an administrator's drag in the "מרחבים" tab): `ids` - the spaces in
 * their new order; any space not listed (added meanwhile) goes after them. Saved for everyone. The
 * same order made again (a save whose check missed it) gives the same file.
 */
export function orderSpaces(ctx: Context, body: any) {
  const ids = Array.isArray(body?.ids) && body.ids.every((id: unknown) => typeof id === 'string') ? (body.ids as string[]) : null;
  if (!ids) throw new ApiError(400, 'סדר המרחבים אינו תקין');
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    draft.spaces = reorderSpaces(draft.spaces, ids);
    return draft.spaces;
  });
}

/** Adds or changes a space (an administrator). Narrowing it keeps its stays (see spaceNarrowing for the warning). */
export function saveSpace(ctx: Context, id: string | null, body: any) {
  // Chosen once: a save whose check missed it is made again, on data that already holds it.
  const newSpaceId = newId('SP');
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const done = !id && draft.spaces.find((space) => space.id === newSpaceId);
    if (done) return done;
    const current = id ? draft.spaces.find((space) => space.id === id) : null;
    if (id && !current) throw new ApiError(404, SPACE_NOT_FOUND);
    const name = body.name !== undefined ? text(body.name) : (current?.name ?? '');
    if (!name) throw new ApiError(400, 'חובה למלא שם');
    const unitId = body.unitId !== undefined ? text(body.unitId) : (current?.unitId ?? '');
    if (!unitId) throw new ApiError(400, 'יש לבחור את המסגרת האחראית על המרחב');
    if (!draft.units.some((unit) => unit.id === unitId)) throw new ApiError(400, 'המסגרת שנבחרה למרחב אינה קיימת');
    if (body.classification !== undefined && !isClassification(body.classification)) throw new ApiError(400, 'יש לבחור סיווג למרחב');
    if (body.active !== undefined && typeof body.active !== 'boolean') throw new ApiError(400, 'הערך של "פעיל" אינו תקין');
    // "מקומי" of a top מסגרת is saved as "משותף" (as a place of the list, see classificationOf).
    const given = body.classification ?? current?.classification ?? 'ציבורי';
    const space: Space = {
      id: current?.id ?? newSpaceId,
      name,
      unitId,
      classification: classificationOf({ unitId, classification: given }, draft.units),
      active: body.active ?? current?.active ?? true,
      // Its place among the rows stays; a new space has none and goes last (see orderedSpaces).
      ...(current?.order !== undefined ? { order: current.order } : {}),
    };
    if (draft.spaces.some((other) => other.id !== space.id && nameKey(other.name) === nameKey(space.name))) throw new ApiError(400, 'השם כבר קיים');
    if (current) draft.spaces[draft.spaces.indexOf(current)] = space;
    else draft.spaces.push(space);
    return space;
  });
}

/**
 * The warning before a space is narrowed (POST /spaces/<id>/narrowing, with the responsible מסגרת
 * and classification about to be saved): the stays from today on, in every plan, of מסגרות it would
 * no longer let in. They stay as they are. Nothing is changed.
 */
export async function spaceNarrowing(ctx: Context, id: string, body: any) {
  const data = await ctx.data(true);
  ctx.requireAdmin(data);
  const space = data.spaces.find((candidate) => candidate.id === id);
  if (!space) throw new ApiError(404, SPACE_NOT_FOUND);
  const next = {
    unitId: body?.unitId !== undefined ? text(body.unitId) : space.unitId,
    classification: isClassification(body?.classification) ? body.classification : space.classification,
  };
  return { stays: narrowedStays(data.stays, space, next, data.units, israelIsoDate(new Date())) };
}

/** Deletes a space (an administrator): only one with no stays in any plan - otherwise it can be made inactive. */
export async function deleteSpace(ctx: Context, id: string) {
  const there = missingAtFirst(SPACE_NOT_FOUND);
  return ctx.database.mutate((draft) => {
    // Not there: 404 - or already deleted, by this very change, in a save that was made again.
    if (!there(draft.spaces.some((space) => space.id === id))) return undefined;
    ctx.requireAdmin(draft);
    ctx.database.requireSpacesIntact();
    const count = draft.stays.filter((stay) => stay.spaceId === id).length;
    if (count) throw new ApiError(400, spaceInUse(count));
    draft.spaces = draft.spaces.filter((space) => space.id !== id);
    return undefined;
  });
}

/** Why a מסגרת cannot be deleted: spaces it is responsible for, in words; or "". */
export function spacesOfUnitText(data: Pick<Data, 'spaces'>, unitId: string) {
  const owned = data.spaces.filter((space) => space.unitId === unitId).map((space) => quotedSpace(space.name));
  if (!owned.length) return '';
  return owned.length === 1
    ? `אי אפשר למחוק את המסגרת, כי היא אחראית על המרחב ${owned[0]}. יש להעביר את המרחב למסגרת אחרת (בהגדרות, בלשונית מרחבים) קודם.`
    : `אי אפשר למחוק את המסגרת, כי היא אחראית על המרחבים ${owned.join(', ')}. יש להעביר את המרחבים למסגרת אחרת (בהגדרות, בלשונית מרחבים) קודם.`;
}

// ---------- stays ----------

/**
 * The stays: a visitor who is not logged in, the approved plan only; anyone logged in, every plan
 * (`plan` in the query: that plan alone).
 */
export async function listStays(ctx: Context, query: URLSearchParams) {
  const data = await ctx.data();
  const user = ctx.currentUser(data);
  const asked = query.get('plan');
  if (asked && !isPlan(asked)) throw new ApiError(400, 'התוכנית אינה קיימת');
  return data.stays.filter((stay) => maySeePlan(user, stay.plan) && (!asked || stay.plan === asked));
}

// ---------- one stay (the graph's gestures, in a draft) ----------

const STAY_NOT_FOUND = 'השיבוץ לא נמצא';
const STAY_CHANGED = 'השיבוץ עודכן בינתיים על ידי משתמש אחר. יש לרענן ולנסות שוב.';

/** A day as stored (YYYY-MM-DD), or '' (the rules then refuse it). */
const day = (value: unknown) => (typeof value === 'string' ? value.trim() : '');

/**
 * Checks a change of stays inside the change of a save, with every rule (see stayChangeProblem):
 * who may, the dates, the space and a clash. Refusals about who may are 403, the rest 400.
 */
function assertStayChange(ctx: Context, data: Data, changes: StayChange[], today: string) {
  const user = ctx.requireUser(data);
  ctx.database.requireSpacesIntact();
  const problem = stayChangeProblem(user, { units: data.units, spaces: data.spaces, settings: data.settings }, data.stays, changes, today);
  if (problem) throw new ApiError(isPermissionProblem(problem) ? 403 : 400, problem);
  return user;
}

/**
 * A new stay in a draft ("+" in the graph): `plan`, `spaceId`, `unitId`, `start`, `end`. Every rule
 * is checked again here. Its id and time are chosen once, outside the change, so a save made again
 * after a check that missed it does not add it twice. Nothing is written to "שינויים אחרונים" (user:
 * "בשינויים אחרונים שיופיע רק אישור של תכנית").
 */
export function createStay(ctx: Context, body: any) {
  const id = newId('ST');
  const now = new Date().toISOString();
  const today = israelIsoDate(now);
  return ctx.database.mutate((draft) => {
    const done = draft.stays.find((stay) => stay.id === id);
    if (done) return done;
    if (!isPlan(body?.plan)) throw new ApiError(400, 'התוכנית אינה קיימת');
    const after: Stay = {
      id, plan: body.plan, spaceId: text(body.spaceId ?? ''), unitId: text(body.unitId ?? ''), start: day(body.start), end: day(body.end),
      version: 1, updatedAt: now, updatedBy: '',
    };
    const user = assertStayChange(ctx, draft, [{ before: null, after }], today);
    after.updatedBy = user.username;
    draft.stays.push(after);
    return after;
  });
}

/**
 * A stay moved, shortened or lengthened (a drag in the graph), or edited in its bubble ("עריכה"):
 * `spaceId`, `unitId`, `start` and `end` (those not sent are kept) and the `version` it was based on.
 * Its plan stays. A new מסגרת is checked as a new placement (both the old and the new one must be
 * the user's; see stayChangeProblem), and drops the name kept from a deleted one. Made again after a
 * missed check, it is found already changed by this very save.
 */
export async function updateStay(ctx: Context, id: string, body: any) {
  const now = new Date().toISOString();
  const today = israelIsoDate(now);
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const index = draft.stays.findIndex((stay) => stay.id === id);
    if (index === -1) throw new ApiError(404, STAY_NOT_FOUND);
    const before = draft.stays[index];
    if (before.updatedAt === now && before.updatedBy === user.username && before.version === Number(body?.version) + 1) return before;
    if (Number(body?.version) !== before.version) throw new ApiError(409, STAY_CHANGED);
    const unitId = body?.unitId !== undefined ? text(body.unitId) : before.unitId;
    const { unitName: _gone, ...rest } = before;
    const after: Stay = {
      // The name kept from a deleted מסגרת goes with it.
      ...(unitId === before.unitId ? before : rest),
      spaceId: body?.spaceId !== undefined ? text(body.spaceId) : before.spaceId,
      unitId,
      start: body?.start !== undefined ? day(body.start) : before.start,
      end: body?.end !== undefined ? day(body.end) : before.end,
      version: before.version + 1, updatedAt: now, updatedBy: user.username,
    };
    assertStayChange(ctx, draft, [{ before, after }], today);
    draft.stays[index] = after;
    return after;
  });
}

/**
 * A handover between two stays of one space that follow each other (a drag of the border between
 * them): `first` ends the day before `date`, `second` starts on it; `firstVersion` and
 * `secondVersion` are the versions they were based on. Both are saved together, or neither.
 */
export function handOver(ctx: Context, body: any) {
  const now = new Date().toISOString();
  const today = israelIsoDate(now);
  const date = day(body?.date);
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const first = draft.stays.find((stay) => stay.id === body?.first);
    const second = draft.stays.find((stay) => stay.id === body?.second);
    if (!first || !second) throw new ApiError(404, STAY_NOT_FOUND);
    const mine = (stay: Stay, version: unknown) => stay.updatedAt === now && stay.updatedBy === user.username && stay.version === Number(version) + 1;
    if (mine(first, body.firstVersion) && mine(second, body.secondVersion)) return [first, second];
    if (Number(body.firstVersion) !== first.version || Number(body.secondVersion) !== second.version) throw new ApiError(409, STAY_CHANGED);
    if (first.plan !== second.plan || first.spaceId !== second.spaceId) throw new ApiError(400, 'אפשר להחליף רק בין שני שיבוצים באותו מרחב');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || date <= first.start || date > second.end) {
      throw new ApiError(400, `יום ההחלפה צריך להיות בין ${showDate(addDays(first.start, 1))} ל־${showDate(second.end)}`);
    }
    const stamp = { updatedAt: now, updatedBy: user.username };
    const firstAfter: Stay = { ...first, end: addDays(date, -1), version: first.version + 1, ...stamp };
    const secondAfter: Stay = { ...second, start: date, version: second.version + 1, ...stamp };
    assertStayChange(ctx, draft, [{ before: first, after: firstAfter }, { before: second, after: secondAfter }], today);
    draft.stays = draft.stays.map((stay) => (stay.id === first.id ? firstAfter : stay.id === second.id ? secondAfter : stay));
    return [firstAfter, secondAfter];
  });
}

/**
 * Deletes a stay of a draft (the bubble's "מחיקה"), on the `version` the screen has (refused when
 * it changed meanwhile, as a change is). One already gone - by this very save made again after a
 * missed check - is left so, with no error.
 */
export async function deleteStay(ctx: Context, id: string, query: URLSearchParams) {
  const there = missingAtFirst(STAY_NOT_FOUND);
  const version = Number(query.get('version'));
  const today = israelIsoDate(new Date());
  return ctx.database.mutate((draft) => {
    const before = draft.stays.find((stay) => stay.id === id);
    // Not there: 404 - or already deleted, by this very change, in a save that was made again.
    if (!there(before)) return undefined;
    if (version !== before.version) throw new ApiError(409, STAY_CHANGED);
    assertStayChange(ctx, draft, [{ before, after: null }], today);
    draft.stays = draft.stays.filter((stay) => stay.id !== id);
    return undefined;
  });
}

/**
 * The full-height columns of the occupancy graph in a period (`from`, `to`), for everyone, a
 * visitor too: the days of the holidays layers, and the events an administrator marked "הצגה
 * בתעסוקה" - those even when the viewer cannot see them in the calendar (user, "2"), so only their
 * title and dates are given.
 */
export async function occupancyColumns(ctx: Context, query: URLSearchParams) {
  const data = await ctx.data();
  const from = query.get('from') ?? '';
  const to = query.get('to') ?? '';
  const inPeriod = (event: { startDate: string; endDate: string }) => (!from || event.endDate >= from) && (!to || event.startDate <= to);
  const holidayLayers = new Map(data.layers.filter((layer) => layer.kind === HOLIDAYS).map((layer) => [layer.id, layer]));
  const byDate = (a: { startDate: string }, b: { startDate: string }) => a.startDate.localeCompare(b.startDate);
  return {
    holidays: data.events
      .filter((event) => holidayLayers.has(event.layerId) && inPeriod(event))
      .map((event) => ({ id: event.id, title: event.title, startDate: event.startDate, endDate: event.endDate, color: holidayLayers.get(event.layerId)!.color }))
      .sort(byDate),
    // No event id: the viewer may not be allowed to see the event itself - only a key for the column.
    marked: data.events
      .filter((event) => event.showInOccupancy === true && !holidayLayers.has(event.layerId) && inPeriod(event))
      .map((event) => ({ title: event.title, startDate: event.startDate, endDate: event.endDate }))
      .sort(byDate)
      .map((column, index) => ({ id: `M${index + 1}`, ...column })),
  };
}

// ---------- the מסגרות ----------

/**
 * Marks a מסגרת "ניתן לשיבוץ", or clears it (an administrator). Clearing keeps its stays (the
 * settings warn first, listing those from today on); it cannot be placed again until marked.
 */
export function setUnitSchedulable(ctx: Context, id: string, body: any) {
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const unit = draft.units.find((candidate) => candidate.id === id);
    if (!unit) throw new ApiError(404, UNIT_NOT_FOUND);
    if (typeof body?.schedulable !== 'boolean') throw new ApiError(400, 'הערך של "ניתן לשיבוץ" אינו תקין');
    if (body.schedulable) unit.schedulable = true;
    else delete unit.schedulable;
    return unit;
  });
}

/** The colour of a מסגרת in the occupancy graph (an administrator): a colour of the table, or null for the automatic one. */
export function setOccupancyColor(ctx: Context, id: string, body: any) {
  const asked = body?.color === null ? null : typeof body?.color === 'string' ? text(body.color).toLowerCase() : undefined;
  if (asked === undefined || (asked !== null && !isTableColor(asked))) throw new ApiError(400, COLOR_NOT_OFFERED);
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const unit = draft.units.find((candidate) => candidate.id === id);
    if (!unit) throw new ApiError(404, UNIT_NOT_FOUND);
    if (asked) unit.occupancyColor = asked;
    else delete unit.occupancyColor;
    return unit;
  });
}

/**
 * What deleting a מסגרת does in "תעסוקה" (see removeUnitStays), inside the change that deletes it:
 * in every plan its stay running `today` ends today and its later stays go; a draft it owned is an
 * administrator's until a new owner is chosen.
 */
export function deleteUnitOccupancy(data: Data, unit: Unit, today: string, now: string, by: string) {
  data.stays = removeUnitStays(data.stays, unit.id, unit.name, today, now, by);
  const owners = data.settings.draftOwners;
  if (owners) {
    const kept = Object.fromEntries(Object.entries(owners).filter(([, owner]) => owner && owner !== unit.id));
    if (Object.keys(kept).length) data.settings.draftOwners = kept;
    else delete data.settings.draftOwners;
  }
}

// ---------- the owners of the drafts ----------

/**
 * The top מסגרות that own drafts B and C (an administrator): `B` and `C` each a top מסגרת, or ''
 * for none (an administrator's draft only); a key not sent is kept. Not the same for both. A draft
 * that passes to another owner keeps its stays.
 */
export function saveDraftOwners(ctx: Context, body: any) {
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    // A stored owner no longer a top מסגרת counts as none, as the tab shows it.
    const owners = liveDraftOwners(draft.units, draft.settings.draftOwners ?? {});
    for (const plan of ['B', 'C'] as const) {
      if (body?.[plan] === undefined) continue;
      const id = text(body[plan]);
      if (id) owners[plan] = id;
      else delete owners[plan];
    }
    const problem = draftOwnersProblem(draft.units, owners);
    if (problem) throw new ApiError(400, problem);
    if (Object.keys(owners).length) draft.settings.draftOwners = owners;
    else delete draft.settings.draftOwners;
    return draft.settings.draftOwners ?? {};
  });
}

// ---------- whole plans ----------

function draftOf(plan: string): Draft {
  if (!isDraft(plan)) throw new ApiError(404, 'הטיוטה לא נמצאה');
  return plan;
}

/**
 * The year a whole-plan action acts on (`body.year`: the year on screen - user: "אני צריך שתהיה הפרדה
 * מלאה בין שנה לשנה"); not sent: the whole plan, as before the years were separated.
 */
function planYear(body: any): number | undefined {
  if (body?.year === undefined || body?.year === null) return undefined;
  const year = Number(body.year);
  if (!Number.isInteger(year) || year < 1000 || year > 9999) throw new ApiError(400, 'השנה אינה תקינה');
  return year;
}

/** Refuses a whole-plan action when a plan it reads changed since the screen showed it (`body.seen`, see planMarks). */
function assertUnchanged(data: Data, body: any, plans: Plan[]) {
  const problem = planChangedProblem(data.stays, body?.seen, plans);
  if (problem) throw new ApiError(409, problem);
}

/**
 * Approving draft A (an administrator; drafts B and C are refused, APPROVE_A_ONLY): the approved plan becomes the same as the draft (see
 * approveDraft) - of the year `body.year` only, the approved plan's other years staying as they are,
 * even when another year of the draft is unfinished - refused while the draft has gaps (in that year), or when the draft or the approved plan changed
 * since the screen showed them (`body.seen`). A safety copy of all the data is kept first, and
 * "שינויים אחרונים" gets one line naming the year (user: "בשינויים אחרונים שיופיע רק אישור של תכנית"). A draft
 * the same as the approved plan changes nothing: no safety copy, no line, `{ changed: false }`.
 * Ids and times are chosen once, so a save made again neither doubles nor loses anything.
 */
export async function approvePlan(ctx: Context, planParam: string, body?: any) {
  const plan = draftOf(planParam);
  const year = planYear(body);
  ctx.requireAdmin(await ctx.data(true));
  // Only the administrator's draft (user: "אישור טיוטה למאושרת, זה רק מהטיוטה של המנהל").
  if (plan !== 'A') throw new ApiError(400, APPROVE_A_ONLY);
  const idFor = idsOnce(() => newId('ST'));
  const now = new Date().toISOString();
  const lineId = newId('OCC');
  /** Set once an attempt of this very approval changed the data (a save made again then finds it done). */
  let applied = false;
  const changed = await ctx.database.mutateWithCopy((_before, result) => (result ? planCopyLabel('approve', plan, year) : null), (draft) => {
    const admin = ctx.requireAdmin(draft);
    ctx.database.requireSpacesIntact();
    // Made again after a save whose check missed it, its own line is there, or its stays (an
    // approval that changes nothing more): the plans are not checked again - they changed by this
    // very approval.
    const again = draft.changes.some((change) => change.eventId === lineId);
    const same = sameAsApproved(draft.stays, plan, year);
    if (!again && !applied && same) {
      // Nothing to approve - unless gaps refuse it anyway.
      approveDraft(draft.stays, plan, idFor, { now, by: admin.username }, year);
      return false;
    }
    if (!again && !same) assertUnchanged(draft, body, [plan, APPROVED]);
    draft.stays = approveDraft(draft.stays, plan, idFor, { now, by: admin.username }, year);
    applied = true;
    if (again) return true;
    const line: Change = {
      time: now, user: admin.username, userName: admin.fullName, action: DRAFT_APPROVED, eventId: lineId, title: approvalLine(plan, year),
      unitId: '', layerId: '', startDate: israelIsoDate(now), endDate: israelIsoDate(now), changed: [], previousDates: null, exists: false,
    };
    draft.changes.push(line);
    return true;
  });
  return { changed };
}

/**
 * "איפוס": a draft emptied - of the year `body.year` only (its other years stay) - by an administrator, or by an editor who edits it (see mayResetDraft);
 * refused when the draft changed since the screen showed it (`body.seen`). A safety copy first.
 * Made again, an empty draft is left so.
 */
export async function resetPlan(ctx: Context, planParam: string, body?: any) {
  const plan = draftOf(planParam);
  const year = planYear(body);
  const ofYear = inPlanYear(year);
  const inDraft = (stay: Stay) => stay.plan === plan && ofYear(stay);
  await ctx.database.mutateWithCopy((before) => (before.stays.some(inDraft) ? planCopyLabel('reset', plan, year) : null), (draft) => {
    const user = ctx.requireUser(draft);
    if (!mayResetDraft(user, draft.units, draft.settings, plan)) throw new ApiError(403, 'אין לך הרשאה לאפס את הטיוטה הזו');
    ctx.database.requireSpacesIntact();
    // Already empty - by this very change, in a save made again (or by someone else: the same outcome).
    if (!draft.stays.some(inDraft)) return;
    assertUnchanged(draft, body, [plan]);
    draft.stays = resetDraft(draft.stays, plan, year);
  });
  return undefined;
}

/** What a copy into a draft did: `changed` false - nothing (see copyIntoPlan); for a merge, its counts too. */
export interface CopyOutcome {
  changed: boolean;
  /** A merge from draft B or C: the stays copied, those replaced, those skipped for a clash. */
  added?: number;
  replaced?: number;
  skipped?: number;
}

/**
 * A copy into a draft (`body.from`), refused when either plan changed since the screen showed it
 * (`body.seen`), with a safety copy first:
 *   - "העתק מהמאושרת": the draft is replaced with a copy of the approved plan (see copyPlan) - an
 *     administrator, or an editor who edits the draft. A draft that already holds the same stays (see
 *     sameAsCopy; two empty plans too) is left as it is: `{ changed: false }`, no safety copy.
 *   - from draft B or C: the part of that draft is merged in (see mergePlan) - into draft A
 *     ("שילוב", the administrator), or into the other of B and C ("העתקה", an administrator or an
 *     editor who edits it). Nothing to copy (every stay of the part clashes, or there is none), or
 *     the draft would stay the same: `{ changed: false }`, nothing written.
 * Made again after a missed check, it finds its own result there and changes nothing more.
 */
export async function copyIntoPlan(ctx: Context, planParam: string, body: any): Promise<CopyOutcome> {
  const plan = draftOf(planParam);
  const year = planYear(body);
  const from = body?.from;
  if (from === 'B' || from === 'C') {
    if (from === plan) throw new ApiError(400, 'אי אפשר להעתיק טיוטה אל עצמה');
    return mergeIntoPlan(ctx, plan, from, body, year);
  }
  if (from !== APPROVED) throw new ApiError(400, 'אפשר להעתיק לטיוטה רק מהתוכנית המאושרת או מטיוטה ב\' או ג\'');
  const idFor = idsOnce(() => newId('ST'));
  const now = new Date().toISOString();
  /** Set once an attempt of this very copy changed the data (a save made again then finds it done). */
  let applied = false;
  const changed = await ctx.database.mutateWithCopy<boolean>((_before, result) => (result ? planCopyLabel('copy', plan, year) : null), (draft) => {
    const user = ctx.requireUser(draft);
    if (!mayResetDraft(user, draft.units, draft.settings, plan)) throw new ApiError(403, 'אין לך הרשאה לשנות את הטיוטה הזו');
    ctx.database.requireSpacesIntact();
    const next = copyPlan(draft.stays, from, plan, idFor, { now, by: user.username }, year);
    const of = (list: Stay[]) => JSON.stringify(list.filter((stay) => stay.plan === plan));
    // Made again after this very copy was saved: done.
    if (applied && of(draft.stays) === of(next)) return true;
    if (sameAsCopy(draft.stays, from, plan, year)) return false;
    assertUnchanged(draft, body, [plan, from]);
    draft.stays = next;
    applied = true;
    return true;
  });
  return { changed };
}

/** The merge of draft `from`'s part into draft `plan` (see copyIntoPlan and mergePlan), of `year` only when given. */
async function mergeIntoPlan(ctx: Context, plan: Draft, from: Draft, body: any, year?: number): Promise<CopyOutcome> {
  const idFor = idsOnce(() => newId('ST'));
  const now = new Date().toISOString();
  /** The outcome of the attempt that changed the data (a save made again then finds it done, and says the same). */
  let applied: CopyOutcome | null = null;
  return ctx.database.mutateWithCopy((_before, result) => (result.changed ? planCopyLabel('copy', plan, year) : null), (draft) => {
    const user = ctx.requireUser(draft);
    if (!mayResetDraft(user, draft.units, draft.settings, plan)) throw new ApiError(403, 'אין לך הרשאה לשנות את הטיוטה הזו');
    ctx.database.requireSpacesIntact();
    const merge = mergePlan(draft.stays, draft.units, draft.settings, from, plan, idFor, { now, by: user.username }, year);
    // Field by field, whatever their order (a stay read back from the file has its fields in another order).
    const of = (list: Stay[]) => JSON.stringify(list.filter((stay) => stay.plan === plan)
      .map((stay) => Object.entries(stay).sort(([a], [b]) => a.localeCompare(b))).sort((a, b) => JSON.stringify(a).localeCompare(JSON.stringify(b))));
    // Made again after this very merge was saved: done.
    if (applied && of(draft.stays) === of(merge.stays)) return applied;
    if (!merge.added.length || sameDraft(draft.stays, merge.stays, plan, year)) return { changed: false, added: 0, replaced: 0, skipped: merge.skipped.length };
    assertUnchanged(draft, body, [plan, from]);
    draft.stays = merge.stays;
    applied = { changed: true, added: merge.added.length, replaced: merge.replaced.length, skipped: merge.skipped.length };
    return applied;
  });
}

/**
 * The one-time split of the stays that cross the year (user, "1"; see splitCrossingStays), in every
 * plan: an administrator's - the occupancy graph asks for it when it finds such a stay. A safety copy
 * first, and one line in "שינויים אחרונים" ("שיבוצים שחצו שנה פוצלו", with the "תעסוקה" tag as an
 * approval's). Ids and times are chosen once, outside the change: made again after a save that was
 * cut short, nothing crosses the year any more, so no stay is split twice, and the line is added only
 * if this very split's line is not there yet. `split`: how many stays were split (0: nothing to do).
 */
export async function splitYearStays(ctx: Context) {
  ctx.requireAdmin(await ctx.data(true));
  const idFor = idsOnce(() => newId('ST'));
  const now = new Date().toISOString();
  const lineId = newId('OCC');
  /** How many stays an attempt of this very split split (a save made again then finds none, but still owes its line). */
  let applied = 0;
  const split = await ctx.database.mutateWithCopy((_before, result) => (result ? SPLIT_COPY_LABEL : null), (draft) => {
    const admin = ctx.requireAdmin(draft);
    ctx.database.requireSpacesIntact();
    const outcome = splitCrossingStays(draft.stays, idFor, { now, by: admin.username });
    if (outcome.changed) draft.stays = outcome.stays;
    if (outcome.split) applied = outcome.split;
    if (applied && !draft.changes.some((change) => change.eventId === lineId)) {
      draft.changes.push({
        time: now, user: admin.username, userName: admin.fullName, action: DRAFT_APPROVED, eventId: lineId, title: SPLIT_LINE,
        unitId: '', layerId: '', startDate: israelIsoDate(now), endDate: israelIsoDate(now), changed: [], previousDates: null, exists: false,
      });
    }
    return applied;
  });
  return { split };
}
