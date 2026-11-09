// SharePoint version: a category an administrator gave to one מסגרת (see Category.ownerUnit). Used
// both by the rules (files/rules.ts) and by the event form, so the two always agree.
import type { CalendarEvent, Category, Unit } from './types.ts';

/** The refusal of an event whose category is not available in its מסגרת. */
export const CATEGORY_NOT_ALLOWED = 'הקטגוריה אינה זמינה במסגרת הזו';

/**
 * Whether an event of `unitId` ('' for a layer's event, which has no מסגרת) may have the category.
 * A category without an owner is for everyone. One with an owner: for that מסגרת only, or with
 * `ownerScope` 'tree' also for every מסגרת beneath it - never for a layer's event. An owner that no
 * longer exists (a backup restored without it, say) counts as no owner.
 */
export function categoryAllowed(category: Pick<Category, 'ownerUnit' | 'ownerScope'>, unitId: string, units: Unit[]) {
  const owner = category.ownerUnit ?? '';
  if (!owner) return true;
  const unitsById = new Map(units.map((unit) => [unit.id, unit]));
  if (!unitsById.has(owner)) return true;
  if (!unitId) return false;
  if (unitId === owner) return true;
  if (category.ownerScope !== 'tree') return false;
  const seen = new Set([unitId]);
  for (let unit = unitsById.get(unitsById.get(unitId)?.parentId ?? ''); unit && !seen.has(unit.id); unit = unitsById.get(unit.parentId)) {
    if (unit.id === owner) return true;
    seen.add(unit.id);
  }
  return false;
}

/**
 * Whether a save must check the event's category against its מסגרת: always for a new event; for a
 * changed one only when its category or owner (מסגרת or layer) changed, so an existing event keeps
 * the category it has.
 */
export const categoryNeedsCheck = (
  event: Pick<CalendarEvent, 'categoryId' | 'unitId' | 'layerId'>,
  before?: Pick<CalendarEvent, 'categoryId' | 'unitId' | 'layerId'>,
) =>
  !before || before.categoryId !== event.categoryId || before.unitId !== event.unitId || (before.layerId ?? '') !== (event.layerId ?? '');

/**
 * The categories offered in the event form for the event where it is now (`fields`: its מסגרת or
 * layer): those of every מסגרת and those of its own - and, while it stays where it was saved
 * (`saved`, the event as opened; a new one has no id), the category it was saved with, which an
 * existing event keeps.
 */
export function categoryChoices(
  fields: Pick<CalendarEvent, 'unitId'> & { layerId?: string },
  saved: Pick<CalendarEvent, 'categoryId' | 'unitId'> & { id?: string; layerId?: string },
  categories: Category[],
  units: Unit[],
) {
  const before = saved.id ? { categoryId: saved.categoryId, unitId: saved.unitId, layerId: saved.layerId ?? '' } : undefined;
  return categories.filter((category) =>
    !categoryNeedsCheck({ categoryId: category.id, unitId: fields.unitId, layerId: fields.layerId ?? '' }, before)
    || categoryAllowed(category, fields.layerId ? '' : fields.unitId, units));
}
