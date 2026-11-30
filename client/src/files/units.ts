// Units, categories and statuses: the lists events are sorted by.
//
// An administrator changes units directly. An editor's changes to the units beneath their own go
// through a request (see requests.ts), which an administrator approves.
import { type Category, type Unit } from '../types.ts';
import { COLOR_NOT_OFFERED, firstFreeColor, isTableColor, isTopUnit, nearestTableColor, tableEntry } from '../palette.ts';
import {
  blockedFor, chosenColors, colorsForViewer, isBeneath, resetScope, SAME_AS_ABOVE_CHOICE, validChoices, withoutChoice, type ColorChoices,
} from '../unitColors.ts';
import { byId } from '../helpers.ts';
import { internalByLevel } from '../units.ts';
import { type Data } from './database.ts';
import {
  ADMIN, ApiError, colorFor, newId, OVERWRITTEN_COLOR, pruneChoices, recolor, validateNameAndColor, validateStatus, validateUnit,
} from './rules.ts';
import { type Context, text } from './context.ts';
import { deleteEventsWhere } from './events.ts';
import { mayMarkUnit } from './approval.ts';
import { locationsOfUnitText } from './locations.ts';
import { deleteUnitOccupancy, spacesOfUnitText } from './occupancy.ts';
import { israelIsoDate } from '../dates.ts';

const UNITS_NEED_APPROVAL = 'שינוי מסגרות על ידי עורך דורש אישור מנהל מערכת. יש לשלוח בקשה.';

/**
 * A unit's fields from a request body, on top of `current` when changing an existing unit. How
 * its new events start (`internalDefault`, `audienceDefault`) is an administrator's choice: an
 * editor's request never carries it (see unitRequest).
 */
export function unitFrom(body: any, data: Data, current: Unit | null, id: string): Unit {
  const parentId = body.parentId !== undefined ? text(body.parentId) : (current?.parentId ?? '');
  const internalDefault = body.internalDefault !== undefined
    ? body.internalDefault
    : (current?.internalDefault ?? internalByLevel(byId(data.units), parentId));
  // "משותף" as a starting value: '' or null clears it; kept when not sent, unless "internal" is
  // sent instead. Anything but 'parent' is refused (see validateUnit).
  let audienceDefault = body.audienceDefault !== undefined
    ? (body.audienceDefault === '' || body.audienceDefault === null ? undefined : body.audienceDefault)
    : (internalDefault === true ? undefined : current?.audienceDefault);
  // Moved to the top (user decision, 17.11): a kept "משותף" stays "משותף" - a top unit's is its
  // internal level (see audience.ts).
  // (Sent with "internal" false instead, it is "ציבורי (כולם)".)
  const keptUp = body.audienceDefault === undefined && audienceDefault === 'parent' && isTopUnit(data.units, { id: current?.id ?? id, parentId });
  if (keptUp) audienceDefault = undefined;
  const movedUp = keptUp && body.internalDefault === undefined;
  const lastOrder = Math.max(0, ...data.units.filter((unit) => unit.parentId === parentId).map((unit) => unit.order ?? 0));
  const hasOrder = body.order !== undefined && body.order !== '' && body.order !== null;
  return {
    id: current?.id ?? id,
    name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
    parentId,
    color: body.color !== undefined ? text(body.color) : (current?.color ?? ''),
    order: hasOrder ? Number(body.order) : (current?.order ?? lastOrder + 1),
    icon: body.icon !== undefined ? text(body.icon) : (current?.icon ?? ''),
    // Kept when not sent, also when the unit moves to another level; a new unit without it gets
    // the level rule where it is placed. Anything but true/false is refused (see validateUnit).
    internalDefault: movedUp ? true : internalDefault,
    ...(audienceDefault !== undefined ? { audienceDefault } : {}),
    // Set only on its own (see setUnitApproval), never with the rest of the unit; kept as it is,
    // also when the unit moves.
    ...(current?.needsApproval !== undefined ? { needsApproval: current.needsApproval } : {}),
    // "תעסוקה": the same, each set on its own by an administrator (see occupancy.ts).
    ...(current?.schedulable !== undefined ? { schedulable: current.schedulable } : {}),
    ...(current?.occupancyColor !== undefined ? { occupancyColor: current.occupancyColor } : {}),
  };
}

/** The editors' colour choices as kept in the settings (none: an empty list). */
const choicesOf = (data: Data): ColorChoices => data.settings.unitColorChoices ?? {};

/** Keeps `choices` as the editors' colour choices (none: no field). */
function keepChoices(data: Data, choices: ColorChoices) {
  if (Object.keys(choices).length) data.settings.unitColorChoices = choices;
  else delete data.settings.unitColorChoices;
}

/**
 * Drops every choice of the editors of top unit `topId` and of the units beneath it (user, 18.11:
 * a top unit given another colour resets the colours chosen under it).
 */
function resetBranch(data: Data, topId: string) {
  const reset = new Set(resetScope(data.units, data.settings.unitColorChoices, topId));
  if (!reset.size) return;
  keepChoices(data, Object.fromEntries(Object.entries(choicesOf(data)).filter(([id]) => !reset.has(id))));
}

/**
 * Puts a unit, new or changed, into the data with its colour: a top unit's must be a free colour
 * of the table (see colorFor) - a new one, or one made a top unit, gets the first free colour
 * (one no editor chose, while there is one); any other is stored with its top unit's colour (see
 * applyColors). A top unit given another colour resets the editors' choices under it (resetBranch);
 * a unit moved loses the choices made for it; and a colour some editor chose that a top unit now
 * holds goes back to "כמו המסגרת שמעל" (see recolor). Gives the unit as saved.
 */
export function placeUnit(data: Data, unit: Unit, current: Unit | null | undefined, strict = false) {
  let recolored = false;
  if (isTopUnit(data.units, unit)) {
    // A top unit already keeps its colour unless another is chosen (see chooseColor).
    const wasTop = !!current && isTopUnit(data.units, current);
    const kept = wasTop ? current.color : undefined;
    // New without a colour, or made a top unit with the colour it had beneath (its old top
    // unit's): the first free colour.
    const asIs = !unit.color || (!!current && !wasTop && unit.color.toLowerCase() === current.color.toLowerCase());
    const first = firstFreeColor(data.units, data.layers, 'top', unit.id, chosenColors(data.units, data.layers, data.settings.unitColorChoices));
    unit.color = colorFor(data, 'top', unit.id, asIs ? first : unit.color, strict, kept);
    recolored = wasTop && unit.color.toLowerCase() !== current.color.toLowerCase();
  }
  if (current) data.units[data.units.indexOf(current)] = unit;
  else data.units.push(unit);
  if (recolored) resetBranch(data, unit.id);
  // Moved: the choices made for it where it was no longer apply (its own editors' stay).
  if (current && current.parentId !== unit.parentId) {
    keepChoices(data, Object.keys(choicesOf(data)).reduce((left, id) => withoutChoice(left, id, unit.id), choicesOf(data)));
  }
  recolor(data);
  const saved = data.units.find((candidate) => candidate.id === unit.id)!;
  validateUnit(saved, data);
  return saved;
}

/** A unit can be deleted only when nothing belongs to it - or, if so asked, nothing but its events. */
export function assertUnitDeletable(data: Data, unit: Unit, withEvents = false) {
  const inUse = [
    [data.units.filter((other) => other.parentId === unit.id).length, 'תתי-מסגרות'],
    [withEvents ? 0 : data.events.filter((event) => event.unitId === unit.id).length, 'מופעים'],
    [data.users.filter((user) => user.unitId === unit.id).length, 'משתמשים'],
  ].filter(([count]) => (count as number) > 0);
  if (inUse.length) {
    const details = inUse.map(([count, what]) => `${count} ${what}`).join(', ');
    throw new ApiError(400, `אי אפשר למחוק מסגרת שמשויכים אליה ${details}. יש להעביר או למחוק אותם קודם.`);
  }
  // A category given to the unit (see Category.ownerUnit) must be given to another, or to everyone, first.
  const owned = data.categories.filter((category) => category.ownerUnit === unit.id).map((category) => `"${category.name}"`);
  if (owned.length === 1) {
    throw new ApiError(400, `אי אפשר למחוק את המסגרת, כי הקטגוריה ${owned[0]} שייכת לה. יש לשנות את המסגרת של הקטגוריה (בהגדרות, בלשונית קטגוריות) קודם.`);
  }
  if (owned.length > 1) {
    throw new ApiError(400, `אי אפשר למחוק את המסגרת, כי הקטגוריות ${owned.join(', ')} שייכות לה. יש לשנות את המסגרת של הקטגוריות (בהגדרות, בלשונית קטגוריות) קודם.`);
  }
  // So must a place of the list it is responsible for (see Location.unitId).
  const places = locationsOfUnitText(data, unit.id);
  if (places) throw new ApiError(400, places);
  // And a space of "תעסוקה" (see Space.unitId).
  const spaces = spacesOfUnitText(data, unit.id);
  if (spaces) throw new ApiError(400, spaces);
  if (data.units.length === 1) throw new ApiError(400, 'חייבת להישאר לפחות מסגרת אחת');
}

function requireUnitAdmin(ctx: Context, data: Data) {
  const user = ctx.requireUser(data);
  if (user.role !== ADMIN) throw new ApiError(403, UNITS_NEED_APPROVAL);
}

// ---------- units ----------

export function saveUnit(ctx: Context, id: string | null, body: any) {
  // Chosen once: a change of units can move events between files, and is made again in full
  // when such a save is cut short.
  const newUnitId = newId('U');
  return ctx.database.mutate((draft) => {
    requireUnitAdmin(ctx, draft);
    const done = !id && draft.units.find((unit) => unit.id === newUnitId);
    if (done) return done;
    const current = id ? draft.units.find((unit) => unit.id === id) : null;
    if (id && !current) throw new ApiError(404, 'המסגרת לא נמצאה');
    const unit = unitFrom(body, draft, current ?? null, newUnitId);
    // A new unit, or one moved, can change which file events are kept in.
    if (!current || unit.parentId !== current.parentId) ctx.database.requireIntact();
    return placeUnit(draft, unit, current);
  });
}

export async function deleteUnit(ctx: Context, id: string, withEvents = false) {
  if (!(await ctx.data(true)).units.some((unit) => unit.id === id)) throw new ApiError(404, 'המסגרת לא נמצאה');
  // Chosen once, outside the change: the day its stays of "תעסוקה" are cut on, and when.
  const now = new Date().toISOString();
  const today = israelIsoDate(now);
  // A copy of all the data is kept first when its events go with it, or its stays (see mutateWithCopy).
  const copyLabel = (before: Data) => {
    const unit = before.units.find((candidate) => candidate.id === id);
    const stays = before.stays.some((stay) => stay.unitId === id && stay.end > today);
    return (withEvents && before.events.some((event) => event.unitId === id)) || stays ? `לפני מחיקת מסגרת ${unit?.name ?? ''}` : null;
  };
  return ctx.database.mutateWithCopy(copyLabel, (draft) => {
    requireUnitAdmin(ctx, draft);
    const unit = draft.units.find((candidate) => candidate.id === id);
    // Already deleted - by this very change, in a save that was cut short.
    if (!unit) return undefined;
    ctx.database.requireIntact();
    // An administrator may delete a unit together with its events (each one in the change log).
    assertUnitDeletable(draft, unit, withEvents);
    // Its stays are in SPACES_FILE, which must be readable.
    ctx.database.requireSpacesIntact();
    if (withEvents) deleteEventsWhere(draft, ctx.requireUser(draft).username, (event) => event.unitId === id);
    deleteUnitOccupancy(draft, unit, today, now, ctx.requireUser(draft).username);
    draft.units = draft.units.filter((candidate) => candidate.id !== id);
    recolor(draft);
    return undefined;
  });
}

/**
 * Marks a מסגרת "דורשת אישור", or clears it (see approval.ts): directly, without a request, by an
 * administrator or by an editor of the top מסגרת of its branch (see mayMarkUnit). Requests already
 * pending stay until decided.
 */
export function setUnitApproval(ctx: Context, id: string, body: any) {
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const unit = draft.units.find((candidate) => candidate.id === id);
    if (!unit) throw new ApiError(404, 'המסגרת לא נמצאה');
    if (!mayMarkUnit(user, draft.units, id)) {
      throw new ApiError(403, 'רק מנהל מערכת, או עורך של המסגרת העליונה לגבי המסגרות שמתחתיה, יכול לקבוע אם מסגרת דורשת אישור');
    }
    if (typeof body?.needsApproval !== 'boolean') throw new ApiError(400, 'הערך של "דורשת אישור" אינו תקין');
    unit.needsApproval = body.needsApproval;
    return unit;
  });
}

// ---------- colours ----------

export const ONLY_TOP_COLORS = 'מנהל מערכת קובע צבע רק לשכבות ולמסגרות עליונות. את הצבעים של המסגרות שמתחת קובעים העורכים.';
export const ONLY_BENEATH_COLORS = 'אפשר לבחור צבע רק למסגרות שמתחת למסגרת שלך.';
export const CHOICE_BLOCKED = 'הצבע שנבחר תפוס על ידי שכבה, מסגרת עליונה או מסגרת מקבילה. יש לבחור צבע אחר.';

/**
 * The colour of a unit, set on its own and saved at once (user, 18.11), `body.color` a colour of the
 * table or null:
 *   - A system administrator: a top unit's colour only, one no other top unit or layer holds.
 *     Another colour resets every choice made under it, and a colour an editor chose anywhere goes
 *     back to "כמו המסגרת שמעל" (user, 22.11; no notice to the editors).
 *   - An editor: the colour of a unit beneath their own, kept as their unit's choice - not one of a
 *     layer, a top unit or a unit beside it (see blockedFor). Null, or the colour it would show
 *     anyway, takes their choice away ("כמו המסגרת שמעל").
 * Watched for a while after it is saved (see Watch). Gives the unit and the choices as saved.
 */
export async function saveUnitColor(ctx: Context, id: string, body: any) {
  const asked = body?.color === null ? null : typeof body?.color === 'string' ? text(body.color).toLowerCase() : undefined;
  if (asked === undefined || (asked !== null && !isTableColor(asked))) throw new ApiError(400, COLOR_NOT_OFFERED);
  const name = (await ctx.data()).units.find((unit) => unit.id === id)?.name ?? '';
  return ctx.database.mutate((draft) => {
    const user = ctx.requireUser(draft);
    const unit = draft.units.find((candidate) => candidate.id === id);
    if (!unit) throw new ApiError(404, 'המסגרת לא נמצאה');
    if (user.role === ADMIN) {
      if (!isTopUnit(draft.units, unit)) throw new ApiError(403, ONLY_TOP_COLORS);
      if (asked === null) throw new ApiError(400, COLOR_NOT_OFFERED);
      // Already so (a save made again, too): nothing to reset.
      if (unit.color.toLowerCase() !== asked) {
        unit.color = colorFor(draft, 'top', unit.id, asked, true);
        resetBranch(draft, unit.id);
        recolor(draft);
      }
      return { unit, choices: choicesOf(draft) };
    }
    const editorUnitId = user.unitId;
    if (!editorUnitId || !draft.units.some((candidate) => candidate.id === editorUnitId)) throw new ApiError(403, ONLY_BENEATH_COLORS);
    if (!isBeneath(draft.units, editorUnitId, id)) throw new ApiError(403, ONLY_BENEATH_COLORS);
    // Only the choices that still count are kept (see validChoices).
    const kept = withoutChoice(validChoices(draft.units, draft.layers, choicesOf(draft)), editorUnitId, id);
    // As these editors see it: the colour it shows without a choice of theirs, and the colour above it.
    const seen = colorsForViewer(draft.units, kept, editorUnitId);
    const anyway = seen.get(id)?.toLowerCase();
    const above = seen.get(draft.units.find((candidate) => candidate.id === unit.parentId)?.id ?? '')?.toLowerCase();
    const choose = (choice: string) => (kept[editorUnitId] = { ...(kept[editorUnitId] ?? {}), [id]: choice });
    if (asked === null || asked === above) {
      // "כמו המסגרת שמעל" always means the colour above, as they see it: kept on purpose when an
      // editor higher up chose another colour for it (PM, 22.11).
      if (anyway !== above) choose(SAME_AS_ABOVE_CHOICE);
    } else {
      if (blockedFor(draft.units, draft.layers, kept, editorUnitId, id).has(asked)) throw new ApiError(400, CHOICE_BLOCKED);
      // The colour it shows without a choice of theirs: then no choice is needed.
      if (anyway !== asked) choose(asked);
    }
    keepChoices(draft, kept);
    pruneChoices(draft);
    return { unit, choices: choicesOf(draft) };
  }, { title: name, notice: OVERWRITTEN_COLOR(name) });
}

// ---------- categories ----------

export function saveCategory(ctx: Context, id: string | null, body: any) {
  // Chosen once: a save whose check missed it is made again, on data that already holds it.
  const newCategoryId = newId('C');
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const done = !id && draft.categories.find((category) => category.id === newCategoryId);
    if (done) return done;
    const current = id ? draft.categories.find((category) => category.id === id) : null;
    if (id && !current) throw new ApiError(404, 'הקטגוריה לא נמצאה');
    const color = body.color !== undefined ? text(body.color) : (current?.color ?? '');
    const category = {
      id: current?.id ?? newCategoryId,
      name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
      // A colour of the table (any, shared or not): one from outside it becomes the nearest one.
      color: tableEntry(color)?.color ?? (/^#[0-9a-f]{6}$/i.test(color) ? nearestTableColor(color)!.color : color),
      edgesOnly: typeof body.edgesOnly === 'boolean' ? body.edgesOnly : (current?.edgesOnly ?? false),
      colorsDay: typeof body.colorsDay === 'boolean' ? body.colorsDay : (current?.colorsDay ?? false),
      ...categoryOwner(body, current, draft),
      // SharePoint version: an event of the category needs a place (kept only when set).
      ...((typeof body.needsLocation === 'boolean' ? body.needsLocation : current?.needsLocation === true) ? { needsLocation: true } : {}),
    };
    if (current) draft.categories[draft.categories.indexOf(current)] = category;
    else draft.categories.push(category);
    validateNameAndColor(category, draft.categories);
    return category;
  });
}

/**
 * The מסגרת a category belongs to, and whether its מסגרות beneath share it (see Category.ownerUnit):
 * from the request, or as they are when not sent. No owner ('') means every event (and no scope).
 * A new owner must exist (an owner kept as it is is not checked again).
 */
function categoryOwner(body: any, current: Category | null | undefined, data: Data): Pick<Category, 'ownerUnit' | 'ownerScope'> {
  const ownerUnit = body.ownerUnit !== undefined ? text(body.ownerUnit) : (current?.ownerUnit ?? '');
  const scope = body.ownerScope !== undefined ? body.ownerScope : (current?.ownerScope ?? 'self');
  if (scope !== 'self' && scope !== 'tree') throw new ApiError(400, 'היקף הקטגוריה אינו תקין');
  if (ownerUnit && ownerUnit !== (current?.ownerUnit ?? '') && !data.units.some((unit) => unit.id === ownerUnit)) {
    throw new ApiError(400, 'המסגרת שנבחרה לקטגוריה אינה קיימת');
  }
  // A category of every מסגרת is kept as before the owner existed: without these fields.
  return ownerUnit ? { ownerUnit, ownerScope: scope } : {};
}

export async function deleteCategory(ctx: Context, id: string) {
  if (!(await ctx.data(true)).categories.some((category) => category.id === id)) throw new ApiError(404, 'הקטגוריה לא נמצאה');
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    // Already deleted - by this very change, in a save that was made again.
    if (!draft.categories.some((category) => category.id === id)) return undefined;
    // Its events are counted in every file.
    ctx.database.requireIntact();
    const events = draft.events.filter((event) => event.categoryId === id).length;
    if (events) {
      throw new ApiError(400, `אי אפשר למחוק קטגוריה שמשויכים אליה ${events} מופעים. יש לשנות את הקטגוריה שלהם קודם.`);
    }
    if (draft.categories.length === 1) throw new ApiError(400, 'חייבת להישאר לפחות קטגוריה אחת');
    draft.categories = draft.categories.filter((category) => category.id !== id);
    return undefined;
  });
}

// ---------- statuses ----------

export async function saveStatus(ctx: Context, id: string | null, body: any) {
  // The name the events carry now, read once: a rename touches events in every file, and is
  // made again in full when such a save is cut short.
  const oldName = id ? (await ctx.data(true)).statuses.find((status) => status.id === id)?.name : undefined;
  const newStatusId = newId('S');
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const done = !id && draft.statuses.find((status) => status.id === newStatusId);
    if (done) return done;
    const current = id ? draft.statuses.find((status) => status.id === id) : null;
    if (id && !current) throw new ApiError(404, 'הסטטוס לא נמצא');
    const hasOrder = body.order !== undefined && body.order !== '' && body.order !== null;
    const status = {
      id: current?.id ?? newStatusId,
      name: body.name !== undefined ? text(body.name) : (current?.name ?? ''),
      strike: typeof body.strike === 'boolean' ? body.strike : (current?.strike ?? false),
      order: hasOrder ? Number(body.order) : (current?.order ?? Math.max(0, ...draft.statuses.map((s) => s.order ?? 0)) + 1),
    };
    validateStatus(status, draft.statuses);
    if (current) {
      draft.statuses[draft.statuses.indexOf(current)] = status;
      // Events keep the status by its name, so a renamed status is renamed in them too.
      const renamedFrom = oldName ?? current.name;
      if (renamedFrom !== status.name) {
        ctx.database.requireIntact();
        for (const event of draft.events) if (event.status === renamedFrom) event.status = status.name;
        for (const { event } of draft.deleted) if (event.status === renamedFrom) event.status = status.name;
        // So is a hidden status in the users' default filters.
        for (const user of draft.users) {
          const hidden = user.defaultFilter?.hideStatuses;
          if (hidden?.includes(renamedFrom)) {
            user.defaultFilter!.hideStatuses = [...new Set(hidden.map((name) => (name === renamedFrom ? status.name : name)))];
          }
        }
      }
    } else {
      draft.statuses.push(status);
    }
    return status;
  });
}

export async function deleteStatus(ctx: Context, id: string) {
  if (!(await ctx.data(true)).statuses.some((status) => status.id === id)) throw new ApiError(404, 'הסטטוס לא נמצא');
  return ctx.database.mutate((draft) => {
    ctx.requireAdmin(draft);
    const status = draft.statuses.find((candidate) => candidate.id === id);
    // Already deleted - by this very change, in a save that was made again.
    if (!status) return undefined;
    ctx.database.requireIntact();
    const events = draft.events.filter((event) => event.status === status.name).length;
    if (events) throw new ApiError(400, `אי אפשר למחוק סטטוס שמשויכים אליו ${events} מופעים. יש לשנות את הסטטוס שלהם קודם.`);
    if (draft.statuses.length === 1) throw new ApiError(400, 'חייב להישאר לפחות סטטוס אחד');
    draft.statuses = draft.statuses.filter((candidate) => candidate.id !== id);
    return undefined;
  });
}
