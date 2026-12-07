import { ADMIN, HOLIDAYS, LAYER_EVENTS, type Layer, type Unit, type User } from './types.ts';

/** Units in tree order (parents before children, siblings by display order) with their depth. */
export function unitTree(units: Unit[]): { unit: Unit; depth: number }[] {
  const ids = new Set(units.map((unit) => unit.id));
  const children = new Map<string, Unit[]>();
  for (const unit of units) {
    // A unit whose parent is missing is shown at the top level rather than hidden.
    const parent = ids.has(unit.parentId) && unit.parentId !== unit.id ? unit.parentId : '';
    const siblings = children.get(parent);
    if (siblings) siblings.push(unit);
    else children.set(parent, [unit]);
  }

  const result: { unit: Unit; depth: number }[] = [];
  const seen = new Set<string>();
  const visit = (parent: string, depth: number) => {
    const siblings = [...(children.get(parent) ?? [])].sort(
      (a, b) => (a.order ?? 0) - (b.order ?? 0) || a.name.localeCompare(b.name, 'he'),
    );
    for (const unit of siblings) {
      if (seen.has(unit.id)) continue;
      seen.add(unit.id);
      result.push({ unit, depth });
      visit(unit.id, depth + 1);
    }
  };
  visit('', 0);
  return result;
}

/** The given unit ids together with every unit beneath them (by the stored parent). */
export function withDescendants(units: Unit[], ids: string[]) {
  const selected = new Set(ids);
  let grew = true;
  while (grew) {
    grew = false;
    for (const unit of units) {
      if (selected.has(unit.parentId) && !selected.has(unit.id)) {
        selected.add(unit.id);
        grew = true;
      }
    }
  }
  return selected;
}

/**
 * The ids above `id`, nearest first, by `parentOf` (the id above one, or nothing at the top); a
 * loop of parents ends where it comes round again.
 */
export function idsAbove(id: string, parentOf: (id: string) => string | undefined) {
  const above: string[] = [];
  const seen = new Set([id]);
  for (let at = parentOf(id); at && !seen.has(at); at = parentOf(at)) {
    seen.add(at);
    above.push(at);
  }
  return above;
}

/** How deep a unit is in the tree: 1 for a top unit, 2 for one beneath it, and so on. */
export function unitLevel(units: Map<string, Unit>, id: string) {
  let level = 0;
  const seen = new Set<string>();
  for (let unit = units.get(id); unit && !seen.has(unit.id); unit = units.get(unit.parentId)) {
    seen.add(unit.id);
    level += 1;
  }
  return level;
}

/**
 * The name of a unit's setting for how its new events start (`internalDefault` with
 * `audienceDefault`; user decision, 17.11): "מקומי" / "משותף" / "ציבורי רגיל (כולם)", a top מסגרת
 * "משותף" / "ציבורי רגיל (כולם)" (see newEventChoices).
 */
export const NEW_EVENT_LABEL = 'מופע חדש מתחיל כ:';

/**
 * The level rule (user decision, 25.10): a unit on the second level or deeper has its new events
 * start out internal. `parentId` is the unit it is (or would be) placed under.
 */
export const internalByLevel = (units: Map<string, Unit>, parentId: string) => unitLevel(units, parentId) + 1 >= 2;

/**
 * Whether a new event of the unit starts out internal: the unit's own setting (SharePoint
 * version, chosen by an administrator); without one, the level rule.
 */
export const internalByDefault = (units: Map<string, Unit>, unitId: string) =>
  units.get(unitId)?.internalDefault ?? unitLevel(units, unitId) >= 2;

/**
 * How a new event of the unit starts (see audience.ts): internal by internalByDefault; otherwise
 * at the parent level when the unit's setting says so (SharePoint version) and it has a unit
 * above - a top unit's "משותף" is its internal level, so a parent-level setting left on one (which
 * the rules never keep) starts internal.
 */
export function audienceByDefault(units: Map<string, Unit>, unitId: string): { internal: boolean; audience: '' | 'parent' } {
  const unit = units.get(unitId);
  if (unit && !unit.internalDefault && unit.audienceDefault === 'parent') {
    return units.has(unit.parentId) && unit.parentId !== unit.id ? { internal: false, audience: 'parent' } : { internal: true, audience: '' };
  }
  return { internal: internalByDefault(units, unitId), audience: '' };
}

/** The choice of the unit window, as the screens name it (see AudienceTerm in audience.ts). */
export type NewEventChoice = 'local' | 'shared' | 'all';

/** The choices a unit has: a top unit's internal level is "משותף", so it has no "מקומי". */
export const newEventChoices = (isTop: boolean): NewEventChoice[] => (isTop ? ['shared', 'all'] : ['local', 'shared', 'all']);

/** The unit's setting as a choice of the unit window. */
export function newEventChoiceOf(unit: Pick<Unit, 'internalDefault' | 'audienceDefault'>, isTop: boolean): NewEventChoice {
  if (unit.internalDefault) return isTop ? 'shared' : 'local';
  return unit.audienceDefault === 'parent' && !isTop ? 'shared' : 'all';
}

/**
 * The choice the unit window shows: the unit's setting, or - a new unit not chosen for (also an
 * editor's, read only) - the level rule where it is placed (`parentId`).
 */
export function shownNewEventChoice(
  units: Map<string, Unit>, form: { parentId: string; internalDefault?: boolean; audienceDefault?: Unit['audienceDefault'] | '' }, isTop: boolean,
): NewEventChoice {
  return newEventChoiceOf({
    internalDefault: form.internalDefault ?? internalByLevel(units, form.parentId),
    audienceDefault: form.audienceDefault || undefined,
  }, isTop);
}

/** A choice of the unit window as the unit's setting (`audienceDefault` '' clears it when saved). */
export function newEventSetting(choice: NewEventChoice, isTop: boolean): { internalDefault: boolean; audienceDefault: '' | 'parent' } {
  if (choice === 'local' || (choice === 'shared' && isTop)) return { internalDefault: true, audienceDefault: '' };
  return { internalDefault: false, audienceDefault: choice === 'shared' ? 'parent' : '' };
}

/** "הארגון › אגף › מדור" */
export function unitPath(units: Map<string, Unit>, id: string) {
  const names: string[] = [];
  const seen = new Set<string>();
  for (let unit = units.get(id); unit && !seen.has(unit.id); unit = units.get(unit.parentId)) {
    seen.add(unit.id);
    names.unshift(unit.name);
  }
  return names.join(' › ') || id;
}

/** Ids of the units whose events the user may change (the server enforces the same rule). */
export function editableUnitIds(user: User | null, units: Unit[]): Set<string> {
  if (!user) return new Set();
  if (user.role === ADMIN) return new Set(units.map((unit) => unit.id));
  const ids = new Set([user.unitId]);
  for (const { unit } of unitTree(units)) {
    if (ids.has(unit.parentId)) ids.add(unit.id);
  }
  return ids;
}

/** The ids of the units an event blocks (the event keeps them as comma-separated text). */
export const blockedUnitIds = (event: { blockedUnits?: string }) => (event.blockedUnits ?? '').split(',').filter(Boolean);

/**
 * The events that keep this user from adding events on their dates: those that block the user's
 * unit or a unit above it. Only editors are ever blocked (the server enforces the same rule).
 */
export function blockersFor<T extends { blockedUnits?: string }>(user: User | null, units: Map<string, Unit>, blocking: T[]): T[] {
  if (!user || user.role === ADMIN) return [];
  // The user's own unit and every unit above it: blocking any of them blocks the user.
  const chain = new Set<string>();
  for (let unit = units.get(user.unitId); unit && !chain.has(unit.id); unit = units.get(unit.parentId)) chain.add(unit.id);
  return blocking.filter((event) => blockedUnitIds(event).some((id) => chain.has(id)));
}

/**
 * The units a user may choose to block when editing an event: every unit for an administrator,
 * the units beneath their own for an editor.
 */
export function blockableUnits(user: User | null, units: Unit[]): Unit[] {
  if (!user) return [];
  if (user.role === ADMIN) return units;
  const editable = editableUnitIds(user, units);
  return units.filter((unit) => editable.has(unit.id) && unit.id !== user.unitId);
}

/**
 * The block an event keeps when the form moves it to another place (`layer`: the layer chosen,
 * none for a unit). A holidays layer blocks nothing. An events layer's block is set by an
 * administrator only: for anyone else, an event that was in an events layer when the form opened
 * (`originalInLayer`) goes back to the block it had then (`original`, set by an administrator), and
 * any other event - new, or from a unit - loses its block (the save does the same, see blockOnSave).
 */
export function blockAfterOwnerChange(
  user: User | null, layer: Pick<Layer, 'kind'> | undefined, current: string, original: string, originalInLayer: boolean,
) {
  if (layer?.kind === HOLIDAYS) return '';
  if (layer?.kind === LAYER_EVENTS && user?.role !== ADMIN) return originalInLayer ? original : '';
  return current;
}
