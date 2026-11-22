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
import { isTableColor, topUnitIds } from './palette.ts';
import { unitTree } from './units.ts';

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
      if (typeof color !== 'string' || !isTableColor(color) || held.has(key(color))) continue;
      if (!ancestorsOf(parent, unitId).includes(editorUnitId)) continue;
      kept[unitId] = key(color);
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
    const chooser = ancestorsOf(parent, unit.id).find((id) => chain.has(id) && choices[id]?.[unit.id]);
    seen.set(unit.id, chooser ? choices[chooser][unit.id] : seen.get(above)!);
  }
  return seen;
}

/** Every colour some editor chose (and that still counts). */
export function chosenColors(units: Unit[], layers: Layer[], choices: ColorChoices | undefined) {
  return new Set(Object.values(validChoices(units, layers, choices)).flatMap((chosen) => Object.values(chosen)));
}

/** `choices` without the choice of `editorUnitId`'s editors for `unitId`. */
export function withoutChoice(choices: ColorChoices, editorUnitId: string, unitId: string): ColorChoices {
  const { [unitId]: _dropped, ...rest } = choices[editorUnitId] ?? {};
  const { [editorUnitId]: _all, ...others } = choices;
  return Object.keys(rest).length ? { ...others, [editorUnitId]: rest } : others;
}

/**
 * The colours the editors of `editorUnitId` cannot choose for unit `targetId`: those of the layers,
 * of the top units and of the units beside it (under the same unit, as these editors see them) -
 * but the colour of the unit above it (choosing it is "כמו המסגרת שמעל").
 */
export function blockedFor(units: Unit[], layers: Layer[], choices: ColorChoices | undefined, editorUnitId: string, targetId: string) {
  const valid = validChoices(units, layers, choices);
  const seen = colorsForViewer(units, valid, editorUnitId);
  const { parent } = parentsOf(units);
  const above = parent.get(targetId) ?? '';
  const blocked = heldColors(units, layers);
  for (const unit of units) {
    if (unit.id !== targetId && above && parent.get(unit.id) === above && seen.has(unit.id)) blocked.add(key(seen.get(unit.id)));
  }
  if (above) blocked.delete(key(seen.get(above)));
  return blocked;
}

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
