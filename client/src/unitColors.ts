// The colours editors choose for the units beneath their own (SharePoint version, user, 18.11).
//
// Layers and top units have the colour the system administrator gave them. Every other unit takes
// the colour of the unit above it, unless an editor above it chose another - and each user sees the
// choices of the editors of their own chain: their own unit and the units above it. The choices
// are kept in the settings, by the unit whose editors chose them (`unitColorChoices[editor unit]
// [unit] = colour`): they belong to the unit, not to the person.
//
// A choice counts only while it still makes sense (validChoices): the unit that chose it exists,
// the unit it colours is still beneath it, and its colour is a colour of the table that no layer
// or top unit holds. Saves drop those that do not (see pruneChoices in files/rules.ts).
import type { Layer, Unit } from './types.ts';
import { heldBy, isTableColor, LAYER_HOLDER, SIBLING_HOLDER, tableEntry, TOP_HOLDER, topUnitIds } from './palette.ts';
import { unitTree } from './units.ts';

/**
 * A choice of "כמו המסגרת שמעל" kept on purpose: the unit shows the colour of the unit above it,
 * as the viewer sees it - also when an editor higher in the chain chose another colour for it.
 * Kept only when such a higher choice exists (otherwise no choice says the same).
 */
export const SAME_AS_ABOVE_CHOICE = 'above';

/** The colours editors chose, by the unit whose editors chose them, then by the unit coloured. */
export type ColorChoices = { [editorUnitId: string]: { [unitId: string]: string } };

const key = (color: string | undefined) => String(color ?? '').toLowerCase();

/** The unit above each unit in the tree (a unit in a loop of parents is not in it). */
function parentsOf(units: Unit[]) {
  const tree = unitTree(units);
  const inTree = new Set(tree.map(({ unit }) => unit.id));
  const parent = new Map<string, string>();
  for (const { unit, depth } of tree) parent.set(unit.id, depth === 0 || !inTree.has(unit.parentId) ? '' : unit.parentId);
  return { tree, parent };
}

/** The units above `id`, nearest first (none for a top unit, or a unit not in the tree). */
function ancestorsOf(parent: Map<string, string>, id: string) {
  const result: string[] = [];
  for (let at = parent.get(id); at; at = parent.get(at)) result.push(at);
  return result;
}

/** Whether unit `id` is beneath unit `above` (not the unit itself). */
export function isBeneath(units: Unit[], above: string, id: string) {
  return ancestorsOf(parentsOf(units).parent, id).includes(above);
}

/** The colours held by layers and top units: never an editor's choice. */
export function heldColors(units: Unit[], layers: Layer[]) {
  const tops = topUnitIds(units);
  return new Set([...layers.map((layer) => key(layer.color)), ...units.filter((unit) => tops.has(unit.id)).map((unit) => key(unit.color))]);
}

/** The choices that still count (see the top of this file); the rest are left out. */
export function validChoices(units: Unit[], layers: Layer[], choices: ColorChoices | undefined): ColorChoices {
  const { parent } = parentsOf(units);
  const held = heldColors(units, layers);
  const valid: ColorChoices = {};
  for (const [editorUnitId, chosen] of Object.entries(choices ?? {})) {
    if (!parent.has(editorUnitId) || !chosen || typeof chosen !== 'object') continue;
    const kept: Record<string, string> = {};
    for (const [unitId, color] of Object.entries(chosen)) {
      const marker = color === SAME_AS_ABOVE_CHOICE;
      if (!marker && (typeof color !== 'string' || !isTableColor(color) || held.has(key(color)))) continue;
      if (!ancestorsOf(parent, unitId).includes(editorUnitId)) continue;
      kept[unitId] = marker ? color : key(color);
    }
    if (Object.keys(kept).length) valid[editorUnitId] = kept;
  }
  return valid;
}

/**
 * The colour of every unit as a user of unit `viewerUnitId` sees it (null: no unit - a system
 * administrator without one, or a visitor not logged in), from valid choices (validChoices): a top
 * unit its own colour; any other the choice of the nearest unit above it in the viewer's chain, if
 * one chose; otherwise the colour of the unit above it, as the viewer sees it.
 */
export function colorsForViewer(units: Unit[], choices: ColorChoices, viewerUnitId: string | null): Map<string, string> {
  const { tree, parent } = parentsOf(units);
  const chain = new Set(viewerUnitId && parent.has(viewerUnitId) ? [viewerUnitId, ...ancestorsOf(parent, viewerUnitId)] : []);
  const seen = new Map<string, string>();
  for (const { unit } of tree) {
    const above = parent.get(unit.id)!;
    if (!above) {
      seen.set(unit.id, unit.color);
      continue;
    }
    // The nearest editor above it in the viewer's chain who chose; "כמו המסגרת שמעל" on purpose
    // (SAME_AS_ABOVE_CHOICE) is the colour above, as the viewer sees it.
    const chooser = ancestorsOf(parent, unit.id).find((id) => chain.has(id) && choices[id]?.[unit.id]);
    const chosen = chooser ? choices[chooser][unit.id] : SAME_AS_ABOVE_CHOICE;
    seen.set(unit.id, chosen === SAME_AS_ABOVE_CHOICE ? seen.get(above)! : chosen);
  }
  return seen;
}

/** Every colour some editor chose (and that still counts). */
export function chosenColors(units: Unit[], layers: Layer[], choices: ColorChoices | undefined) {
  return new Set(Object.values(validChoices(units, layers, choices)).flatMap((chosen) => Object.values(chosen)).filter((color) => color !== SAME_AS_ABOVE_CHOICE));
}

/** `choices` without the choice of `editorUnitId`'s editors for `unitId`. */
export function withoutChoice(choices: ColorChoices, editorUnitId: string, unitId: string): ColorChoices {
  const { [unitId]: _dropped, ...rest } = choices[editorUnitId] ?? {};
  const { [editorUnitId]: _all, ...others } = choices;
  return Object.keys(rest).length ? { ...others, [editorUnitId]: rest } : others;
}

/**
 * The colours the editors of `editorUnitId` cannot choose for unit `targetId`, with who holds each:
 * those of the layers, of the top units and of the units beside it (under the same unit, as these
 * editors see them) - but the colour of the unit above it (choosing it is "כמו המסגרת שמעל").
 */
export function blockedWithHolders(units: Unit[], layers: Layer[], choices: ColorChoices | undefined, editorUnitId: string, targetId: string) {
  const valid = validChoices(units, layers, choices);
  const seen = colorsForViewer(units, valid, editorUnitId);
  const { tree, parent } = parentsOf(units);
  const above = parent.get(targetId) ?? '';
  const blocked = new Map<string, string>();
  for (const layer of layers) if (!blocked.has(key(layer.color))) blocked.set(key(layer.color), LAYER_HOLDER(layer.name));
  for (const { unit, depth } of tree) if (depth === 0 && !blocked.has(key(unit.color))) blocked.set(key(unit.color), TOP_HOLDER(unit.name));
  for (const { unit } of tree) {
    const color = key(seen.get(unit.id));
    if (unit.id !== targetId && above && parent.get(unit.id) === above && !blocked.has(color)) blocked.set(color, SIBLING_HOLDER(unit.name));
  }
  if (above) blocked.delete(key(seen.get(above)));
  return blocked;
}

/** The colours the editors of `editorUnitId` cannot choose for unit `targetId` (see blockedWithHolders). */
export const blockedFor = (units: Unit[], layers: Layer[], choices: ColorChoices | undefined, editorUnitId: string, targetId: string) =>
  new Set(blockedWithHolders(units, layers, choices, editorUnitId, targetId).keys());

/** The units whose editors' choices go when the colour of top unit `topId` changes: it and everything beneath it. */
export function resetScope(units: Unit[], choices: ColorChoices | undefined, topId: string): string[] {
  const { parent } = parentsOf(units);
  return Object.keys(choices ?? {}).filter((id) => id === topId || ancestorsOf(parent, id).includes(topId));
}

/** One choice: by the editors of `editorUnitId`, for `unitId`. */
export interface ChoiceRef {
  editorUnitId: string;
  unitId: string;
}

/**
 * The choices a system administrator's new colour clears (user, 22.11): a top unit given another
 * colour - every choice of the editors of it and of the units beneath it; and a layer or top unit
 * given a colour some editor chose - that choice, anywhere. For the warning before saving: the
 * choices, and how many units and which (by name, in display order) go back to "כמו המסגרת שמעל".
 */
export function choicesClearedBy(
  units: Unit[], layers: Layer[], choices: ColorChoices | undefined,
  change: { owner: 'layer' | 'top'; id?: string; color: string },
): { cleared: ChoiceRef[]; count: number; names: string[] } {
  const valid = validChoices(units, layers, choices);
  const current = change.owner === 'top'
    ? units.find((unit) => unit.id === change.id)?.color
    : layers.find((layer) => layer.id === change.id)?.color;
  if (change.id && key(current) === key(change.color)) return { cleared: [], count: 0, names: [] };
  const reset = new Set(change.owner === 'top' && change.id ? resetScope(units, valid, change.id) : []);
  const cleared: ChoiceRef[] = [];
  for (const [editorUnitId, chosen] of Object.entries(valid)) {
    for (const [unitId, color] of Object.entries(chosen)) {
      if (reset.has(editorUnitId) || color === key(change.color)) cleared.push({ editorUnitId, unitId });
    }
  }
  const ids = new Set(cleared.map((choice) => choice.unitId));
  const names = unitTree(units).filter(({ unit }) => ids.has(unit.id)).map(({ unit }) => unit.name);
  return { cleared, count: ids.size, names };
}

/** `choices` without the given ones (and without units left with no choice). */
export function withoutChoices(choices: ColorChoices, cleared: ChoiceRef[]): ColorChoices {
  return cleared.reduce((left, { editorUnitId, unitId }) => withoutChoice(left, editorUnitId, unitId), choices);
}

/**
 * The units as a user of unit `viewerUnitId` sees them (see colorsForViewer; null - a system
 * administrator without a unit, or a visitor not logged in - sees every unit in its top unit's
 * colour): what every view of the calendar shows. The settings screens keep the stored colours.
 */
export function unitsForViewer(units: Unit[], layers: Layer[], choices: ColorChoices | undefined, viewerUnitId: string | null): Unit[] {
  const seen = colorsForViewer(units, validChoices(units, layers, choices), viewerUnitId);
  return units.map((unit) => (seen.has(unit.id) && seen.get(unit.id) !== unit.color ? { ...unit, color: seen.get(unit.id)! } : unit));
}

/** What the "צבע" column of the units' settings tab shows in a unit's row (see UnitsTab). */
export type ColorColumn =
  | {
    kind: 'active';
    /** The colour shown (as the user sees it). */
    color: string;
    caption: string;
    /** The colour of its own for the picker: the administrator's for a top unit, the editor's choice; null for none. */
    value: string | null;
    /** The unit above, as the user sees it (offers "כמו המסגרת שמעל"); none for a top unit. */
    parent?: { name: string; color: string };
    /** The colours that cannot be chosen, with who holds each. */
    taken: Map<string, string>;
  }
  | { kind: 'locked' | 'disabled'; color: string; caption: string };

/** The words under a unit's colour that its editors set above (their own unit, for an editor). */
export const SET_ABOVE = 'נקבע מעל';
/** The words under a unit beneath the top level, for a system administrator. */
export const EDITORS_CHOOSE = 'העורכים בוחרים';
/** The words under a unit without a choice of its own. */
export const SAME_AS_ABOVE = 'כמו המסגרת שמעל';

/**
 * The "צבע" column for unit `unitId` (SharePoint version, user, 18.11): a system administrator
 * colours the top units (another top unit's or a layer's colour taken); the units beneath are the
 * editors'. An editor's own unit is set above them; the units beneath it they colour, among the
 * colours blockedWithHolders leaves free, in the colours their chain sees.
 */
export function colorColumn(
  user: { role: string; unitId: string }, isAdmin: boolean, units: Unit[], layers: Layer[], choices: ColorChoices | undefined, unitId: string,
): ColorColumn {
  const unit = units.find((candidate) => candidate.id === unitId);
  if (!unit) return { kind: 'disabled', color: '', caption: '' };
  const tops = topUnitIds(units);
  const name = (color: string) => tableEntry(color)?.name ?? color;
  if (isAdmin) {
    if (!tops.has(unitId)) return { kind: 'disabled', color: unit.color, caption: EDITORS_CHOOSE };
    return { kind: 'active', color: unit.color, caption: name(unit.color), value: unit.color, taken: heldBy(units, layers, { owner: 'top', id: unitId }) };
  }
  const valid = validChoices(units, layers, choices);
  const seen = colorsForViewer(units, valid, user.unitId || null);
  const color = seen.get(unitId) ?? unit.color;
  if (unitId === user.unitId) return { kind: 'locked', color, caption: SET_ABOVE };
  if (!user.unitId || !isBeneath(units, user.unitId, unitId)) return { kind: 'disabled', color, caption: SET_ABOVE };
  // "כמו המסגרת שמעל" on purpose counts as no colour of their own.
  const chosen = valid[user.unitId]?.[unitId];
  const own = chosen && chosen !== SAME_AS_ABOVE_CHOICE ? chosen : null;
  const above = units.find((candidate) => candidate.id === unit.parentId)!;
  return {
    kind: 'active', color, caption: own ? name(own) : SAME_AS_ABOVE, value: own,
    parent: { name: above.name, color: seen.get(above.id) ?? above.color },
    taken: blockedWithHolders(units, layers, choices, user.unitId, unitId),
  };
}

/**
 * The warning before a system administrator's colour that clears editors' choices (see
 * choicesClearedBy): "שינוי הצבע יאפס את הצבעים שהעורכים בחרו ל־N מסגרות תחת <top>. להמשיך?" -
 * without "תחת" when no top unit is given (a layer, or choices cleared beyond the top unit's branch).
 */
export function clearWarningTitle(count: number, topName?: string) {
  const howMany = count === 1 ? 'למסגרת אחת' : `ל־${count} מסגרות`;
  return `שינוי הצבע יאפס את הצבעים שהעורכים בחרו ${howMany}${topName ? ` תחת ${topName}` : ''}. להמשיך?`;
}

/** Each line of the warning's list (see clearWarningTitle). */
export const clearWarningLine = (name: string) => `${name} – תחזור לצבע של המסגרת שמעליה`;
