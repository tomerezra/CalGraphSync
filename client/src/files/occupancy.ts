// SharePoint version, "תעסוקה" (occupancy): the spaces (מרחבים), the "ניתן לשיבוץ" mark and the
// occupancy colour of the מסגרות, the owners of drafts B and C, and the actions on a whole plan -
// approving a draft, "איפוס" and copying. The rules themselves are in occupancyRules.ts. Settings are
// an administrator's; the stays are kept in calendar-spaces.txt (see SPACES_FILE).
import { type Change, type Draft, type Space, type Unit } from '../types.ts';
import { israelIsoDate } from '../dates.ts';
import { COLOR_NOT_OFFERED, isTableColor } from '../palette.ts';
import { classificationOf, isClassification } from '../locationRules.ts';
import {
  APPROVED, approvalLine, approveDraft, copyPlan, DRAFT_ADMIN_ONLY, draftOwnersProblem, idsOnce, liveDraftOwners, isDraft, isPlan, maySeePlan,
  mayResetDraft, narrowedStays, planCopyLabel, removeUnitStays, resetDraft, spaceInUse,
} from '../occupancyRules.ts';
import type { Data } from './database.ts';
import { ADMIN, ApiError, nameKey, newId } from './rules.ts';
import { type Context, text } from './context.ts';

/** The action of the one change log line a draft's approval writes (see approvalLine). */
export const DRAFT_APPROVED = 'אישור טיוטה';

const SPACE_NOT_FOUND = 'המרחב לא נמצא';
const UNIT_NOT_FOUND = 'המסגרת לא נמצאה';

// ---------- spaces ----------

/** The spaces, for everyone (the occupancy graph is shown to visitors too). */
export async function listSpaces(ctx: Context) {
  return (await ctx.data()).spaces;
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
  if (!(await ctx.data(true)).spaces.some((space) => space.id === id)) throw new ApiError(404, SPACE_NOT_FOUND);
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    // Already deleted - by this very change, in a save that was made again.
    if (!draft.spaces.some((space) => space.id === id)) return undefined;
    ctx.database.requireSpacesIntact();
    const count = draft.stays.filter((stay) => stay.spaceId === id).length;
    if (count) throw new ApiError(400, spaceInUse(count));
    draft.spaces = draft.spaces.filter((space) => space.id !== id);
    return undefined;
  });
}

/** Why a מסגרת cannot be deleted: spaces it is responsible for, in words; or "". */
export function spacesOfUnitText(data: Pick<Data, 'spaces'>, unitId: string) {
  const owned = data.spaces.filter((space) => space.unitId === unitId).map((space) => `"${space.name}"`);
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
 * Approving a draft (an administrator): the approved plan becomes the same as the draft (see
 * approveDraft) - refused while the draft has gaps. A safety copy of all the data is kept first,
 * and "שינויים אחרונים" gets one line (user: "בשינויים אחרונים שיופיע רק אישור של תכנית"). Ids and
 * times are chosen once, so a save made again neither doubles nor loses anything.
 */
export async function approvePlan(ctx: Context, planParam: string) {
  const plan = draftOf(planParam);
  ctx.requireAdmin(await ctx.data(true));
  const idFor = idsOnce(() => newId('ST'));
  const now = new Date().toISOString();
  const lineId = newId('OCC');
  await ctx.database.mutateWithCopy(() => planCopyLabel('approve', plan), (draft) => {
    const admin = ctx.requireAdmin(draft);
    ctx.database.requireSpacesIntact();
    draft.stays = approveDraft(draft.stays, plan, idFor, { now, by: admin.username });
    if (!draft.changes.some((change) => change.eventId === lineId)) {
      const line: Change = {
        time: now, user: admin.username, userName: admin.fullName, action: DRAFT_APPROVED, eventId: lineId, title: approvalLine(plan),
        unitId: '', layerId: '', startDate: israelIsoDate(now), endDate: israelIsoDate(now), changed: [], previousDates: null, exists: false,
      };
      draft.changes.push(line);
    }
  });
  return undefined;
}

/** "איפוס": a draft emptied - by an administrator, or by an editor who edits it (see mayResetDraft). A safety copy first. */
export async function resetPlan(ctx: Context, planParam: string) {
  const plan = draftOf(planParam);
  await ctx.database.mutateWithCopy((before) => (before.stays.some((stay) => stay.plan === plan) ? planCopyLabel('reset', plan) : null), (draft) => {
    const user = ctx.requireUser(draft);
    if (!mayResetDraft(user, draft.units, draft.settings, plan)) throw new ApiError(403, 'אין לך הרשאה לאפס את הטיוטה הזו');
    ctx.database.requireSpacesIntact();
    draft.stays = resetDraft(draft.stays, plan);
  });
  return undefined;
}

/**
 * Replaces a draft with a copy of another plan (`body.from`; see copyPlan): "העתק מהמאושרת" - an
 * administrator, or an editor who edits the draft; "העתק מטיוטה ב'/ג'" into draft A - an
 * administrator only. A safety copy first.
 */
export async function copyIntoPlan(ctx: Context, planParam: string, body: any) {
  const plan = draftOf(planParam);
  const from = body?.from;
  const fromDraft = from === 'B' || from === 'C';
  if (from !== APPROVED && !(plan === 'A' && fromDraft)) throw new ApiError(400, 'אפשר להעתיק לטיוטה רק מהתוכנית המאושרת, ולטיוטה א\' גם מטיוטה ב\' או ג\'');
  const idFor = idsOnce(() => newId('ST'));
  const now = new Date().toISOString();
  await ctx.database.mutateWithCopy(() => planCopyLabel('copy', plan), (draft) => {
    const user = ctx.requireUser(draft);
    if (fromDraft ? user.role !== ADMIN : !mayResetDraft(user, draft.units, draft.settings, plan)) {
      throw new ApiError(403, fromDraft ? DRAFT_ADMIN_ONLY : 'אין לך הרשאה לשנות את הטיוטה הזו');
    }
    ctx.database.requireSpacesIntact();
    draft.stays = copyPlan(draft.stays, from, plan, idFor, { now, by: user.username });
  });
  return undefined;
}
