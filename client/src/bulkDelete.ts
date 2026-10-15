import type { CalendarEvent, Unit } from './types.ts';
import { unitTree } from './units.ts';

/** What an administrator chooses events to delete by. Empty means "any". */
export interface DeleteCriteria {
  /** `unit:<id>`, `layer:<id>`, or '' for any. */
  where: string;
  /** With a unit: the units beneath it too. */
  beneath: boolean;
  categoryId: string;
  status: string;
  /** Only events entirely inside the dates: from their first day to their last. */
  from: string;
  to: string;
}

export const NO_CRITERIA: DeleteCriteria = { where: '', beneath: true, categoryId: '', status: '', from: '', to: '' };

/** Whether anything was chosen at all - deleting every event is not offered. */
export const hasCriteria = (criteria: DeleteCriteria) =>
  !!(criteria.where || criteria.categoryId || criteria.status || criteria.from || criteria.to);

/** The events that match every chosen criterion. */
export function eventsToDelete(events: CalendarEvent[], units: Unit[], criteria: DeleteCriteria): CalendarEvent[] {
  if (!hasCriteria(criteria)) return [];
  const [kind, id] = criteria.where.split(':');
  let unitIds: Set<string> | null = null;
  if (kind === 'unit') {
    unitIds = new Set([id]);
    if (criteria.beneath) for (const { unit } of unitTree(units)) if (unitIds.has(unit.parentId)) unitIds.add(unit.id);
  }
  return events.filter(
    (event) =>
      (!unitIds || (!event.layerId && unitIds.has(event.unitId))) &&
      (kind !== 'layer' || event.layerId === id) &&
      (!criteria.categoryId || event.categoryId === criteria.categoryId) &&
      (!criteria.status || event.status === criteria.status) &&
      (!criteria.from || event.startDate >= criteria.from) &&
      (!criteria.to || event.endDate <= criteria.to),
  );
}
