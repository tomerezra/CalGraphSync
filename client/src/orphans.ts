// Events whose unit or layer was deleted ("orphans"): they are on no unit's or layer's list, so no
// editor may change them. The details card lets an administrator edit or delete them, and the event
// form makes them choose an existing unit, layer, category and status before saving.
import { ADMIN, type CalendarEvent, type Category, type EventFields, type Status, type Unit, type User } from './types.ts';
import { unitPath } from './units.ts';

type Ids = { has: (id: string) => boolean };

/** Whether the event's unit (or, for a layer event, its layer) no longer exists. */
export const ownerMissing = (event: Pick<CalendarEvent, 'unitId' | 'layerId'>, units: Ids, layers: Ids) =>
  event.layerId ? !layers.has(event.layerId) : !units.has(event.unitId);

/** What is shown as the owner of an event whose unit or layer was deleted. */
export const DELETED_UNIT = 'מסגרת שנמחקה';
export const DELETED_LAYER = 'שכבה שנמחקה';

/** DELETED_UNIT or DELETED_LAYER when the event's owner is gone; null when it exists. */
export const deletedOwner = (event: Pick<CalendarEvent, 'unitId' | 'layerId'>, units: Ids, layers: Ids) =>
  !ownerMissing(event, units, layers) ? null : event.layerId ? DELETED_LAYER : DELETED_UNIT;

/**
 * Whose an event (or a change log entry, a request, a recycle-bin record) is, in words: its layer's
 * name; its unit's path ("הארגון › אגף") - or, with `short`, the unit's name alone; DELETED_LAYER or
 * DELETED_UNIT when the layer or unit it names is gone (never a raw id); "" when it names neither.
 */
export function ownerLabel(
  item: { unitId?: string; layerId?: string },
  units: Map<string, Unit>,
  layers: Map<string, { name: string }>,
  short = false,
) {
  if (item.layerId) return layers.get(item.layerId)?.name ?? DELETED_LAYER;
  if (!item.unitId) return '';
  const unit = units.get(item.unitId);
  if (!unit) return DELETED_UNIT;
  return short ? unit.name : unitPath(units, item.unitId);
}

/** A unit's name, or DELETED_UNIT when it is gone (for lists of units by id, say the blocked ones). */
export const unitName = (units: Map<string, { name: string }>, id: string) => units.get(id)?.name ?? DELETED_UNIT;

/**
 * "עריכה" and "מחיקה" in the details card: whoever may edit the event, and also an administrator
 * when its unit or layer was deleted. Dragging in the calendar keeps to `canEditEvent` alone.
 */
export const canEditInDetails = (
  user: User | null,
  event: CalendarEvent,
  canEditEvent: (event: CalendarEvent) => boolean,
  units: Ids,
  layers: Ids,
) => canEditEvent(event) || (user?.role === ADMIN && ownerMissing(event, units, layers));

/**
 * What the event form opens with: a deleted unit or layer, category or status is left empty, so an
 * existing one must be chosen before saving. Empty values stay empty (a holidays day has none).
 */
export function withoutMissing(
  fields: EventFields,
  units: Ids,
  layers: Ids,
  categories: Pick<Category, 'id'>[],
  statuses: Pick<Status, 'name'>[],
): EventFields {
  const next = { ...fields };
  if ((next.unitId || next.layerId) && ownerMissing(next, units, layers)) Object.assign(next, { unitId: '', layerId: '' });
  // A deleted מסגרת blocks nobody: it is left out of the block, not shown as set from above (the
  // save leaves it out too, see resolveBlockedUnits).
  if (next.blockedUnits) next.blockedUnits = next.blockedUnits.split(',').filter((id) => id && units.has(id)).join(',');
  if (next.categoryId && !categories.some((category) => category.id === next.categoryId)) next.categoryId = '';
  if (next.status && !statuses.some((status) => status.name === next.status)) next.status = '';
  return next;
}
