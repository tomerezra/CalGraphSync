// The fixed colours of layers and units (SharePoint version).
//
// Layers and top units (those with no unit above them) share one list of named colours, and no two
// of them have the same colour. Some colours can head a "family": a top unit takes only one of
// those, and the units directly beneath it get, automatically, shades of it - each its own, kept
// for good (`Unit.shade`). Units further down take the colour of the unit on the second level
// above them. Categories are not part of this: they keep a free choice of colour.
//
// The colours in the files are corrected when they are read (applyPalette, called from
// fillSettings in files/dataDecode.ts), so data from before this existed - and old backups - work
// as they are, and everyone's page works out the same colours.
import type { Layer, Unit } from './types.ts';
import { unitTree } from './units.ts';

export interface PaletteColor {
  /** The colour's name, as shown to users. */
  name: string;
  /** "#rrggbb", lower case. */
  color: string;
  /**
   * The shades given to the units beneath a top unit of this colour, in the order they are handed
   * out: the first 7 are well apart from the base colour and from each other, the last 3 a little
   * less (see test/palette.test.ts); empty for a colour only a layer can take.
   */
  shades: string[];
}

/** How many shades each family has; the 11th unit beneath the same top unit starts over. */
export const SHADES = 10;

/**
 * The 13 colours, in the order they are offered. Chosen to be far apart: the families from the
 * layer colours and from each other, and a family's shades from every other colour in the list.
 */
export const PALETTE: PaletteColor[] = [
  { name: 'צהוב', color: '#f2c230', shades: [] },
  {
    name: 'כתום', color: '#e48300',
    shades: ['#3d290e', '#fbe4cc', '#836645', '#faaf5f', '#8d4303', '#b2580d', '#e6c2ad', '#b79060', '#dc9e79', '#c9733a'],
  },
  {
    name: 'אדום', color: '#d01d21',
    shades: ['#feaaad', '#5c0300', '#f75b6d', '#860001', '#fe886a', '#d2827e', '#632c30', '#914749', '#b65a60', '#a91804'],
  },
  {
    name: 'ורוד-בורדו', color: '#b51c79',
    shades: ['#fad5eb', '#f271cd', '#62074e', '#de96ac', '#fe3895', '#d96d92', '#fbaee1', '#854271', '#8e0049', '#d425ac'],
  },
  {
    name: 'סגול', color: '#7a38bf',
    shades: ['#d1ccf0', '#3b204a', '#cb85f4', '#9182cd', '#be58fd', '#aea5dd', '#38037c', '#8750fc', '#5a2b78', '#5600b8'],
  },
  { name: 'כחול כהה', color: '#1f3f8f', shades: [] },
  { name: 'תכלת', color: '#46b6e3', shades: [] },
  {
    name: 'טורקיז', color: '#009a9a',
    shades: ['#caf0f4', '#1f4142', '#82c6bf', '#25fdf9', '#375a5a', '#00ddef', '#93e3d7', '#4b7877', '#26bdae', '#6ba4a9'],
  },
  {
    name: 'ירוק עז', color: '#19a533',
    shades: ['#0f3620', '#d1f5bf', '#016807', '#76d724', '#a1ff63', '#7ecd8d', '#394f2d', '#639b77', '#4b7f28', '#00f48e'],
  },
  { name: 'ירוק חאקי', color: '#7b8a3e', shades: [] },
  { name: 'חום', color: '#6d4024', shades: [] },
  { name: 'אפור', color: '#82878c', shades: [] },
  { name: 'שחור', color: '#23272c', shades: [] },
];

/** The colours a top unit can take. */
export const FAMILIES = PALETTE.filter((entry) => entry.shades.length > 0);

export const NO_FREE_COLOR = 'אין צבע פנוי – יש לשחרר צבע ממסגרת או שכבה אחרת';
export const COLOR_TAKEN = 'הצבע שנבחר כבר תפוס על ידי מסגרת או שכבה אחרת. יש לבחור צבע פנוי.';
export const COLOR_NOT_OFFERED = 'יש לבחור צבע מהרשימה';

/** What takes a colour of the list: a layer, or a top unit. */
export type ColorOwner = 'layer' | 'top';

const key = (color: string | undefined) => String(color ?? '').toLowerCase();

/** The colour of the list, if `color` is one (any case). */
export const paletteEntry = (color: string | undefined) => PALETTE.find((entry) => entry.color === key(color));

/**
 * The colours `owner` may take at all, in the order offered: a layer is offered the colours only a
 * layer can take first, so that the family colours stay free for top units as long as possible.
 */
const FOR_LAYERS = [...PALETTE.filter((entry) => !entry.shades.length), ...FAMILIES];
const offeredTo = (owner: ColorOwner) => (owner === 'top' ? FAMILIES : FOR_LAYERS);

/**
 * Whether a unit is a top unit: no unit above it, or one that is missing (as unitTree places it).
 * The one rule for the colour field, the saves and applyPalette.
 */
export const isTopUnit = (units: Pick<Unit, 'id'>[], unit: Pick<Unit, 'id' | 'parentId'>) =>
  !unit.parentId || unit.parentId === unit.id || !units.some((other) => other.id === unit.parentId);

/** The ids of the top units: those with no unit above them (or whose unit above is missing). */
export function topUnitIds(units: Unit[]) {
  return new Set(unitTree(units).filter(({ depth }) => depth === 0).map(({ unit }) => unit.id));
}

/**
 * The colours of the list already taken by a layer or a top unit - except by the one being
 * edited (`self`), whose own colour is still free to it.
 */
export function takenColors(units: Unit[], layers: Layer[], self?: { owner: ColorOwner; id: string }) {
  const tops = topUnitIds(units);
  const taken = new Set<string>();
  for (const layer of layers) if (!(self?.owner === 'layer' && self.id === layer.id)) taken.add(key(layer.color));
  for (const unit of units) if (tops.has(unit.id) && !(self?.owner === 'top' && self.id === unit.id)) taken.add(key(unit.color));
  return taken;
}

/** The colours `owner` may choose now: those of its kind nobody else has. */
export function freeColors(units: Unit[], layers: Layer[], owner: ColorOwner, id?: string) {
  const taken = takenColors(units, layers, id ? { owner, id } : undefined);
  return offeredTo(owner).filter((entry) => !taken.has(entry.color));
}

/** The first colour `owner` may take now, for a new layer or top unit ("" when none is free). */
export const firstFreeColor = (units: Unit[], layers: Layer[], owner: ColorOwner, id?: string) =>
  freeColors(units, layers, owner, id)[0]?.color ?? '';

/**
 * The message the colour field shows when no colour is free for `owner`, if it does: a save that
 * fails with it does not repeat it (see EditDialog's `shownInForm`).
 */
export const noFreeColorShown = (units: Unit[], layers: Layer[], owner: ColorOwner, id?: string) =>
  freeColors(units, layers, owner, id).length === 0 ? NO_FREE_COLOR : undefined;

// ---------- distance between colours ----------

const linear = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);

/** A colour in the OKLab space, where distance follows how different colours look. */
function oklab(color: string): [number, number, number] | null {
  if (!/^#[0-9a-f]{6}$/i.test(color)) return null;
  const [r, g, b] = [1, 3, 5].map((i) => linear(parseInt(color.slice(i, i + 2), 16) / 255));
  const l = Math.cbrt(0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b);
  const m = Math.cbrt(0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b);
  const s = Math.cbrt(0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b);
  return [
    0.2104542553 * l + 0.793617785 * m - 0.0040720468 * s,
    1.9779984951 * l - 2.428592205 * m + 0.4505937099 * s,
    0.0259040371 * l + 0.7827717662 * m - 0.808675766 * s,
  ];
}

/** How different two colours look (0 for the same colour). */
export function colorDistance(a: string, b: string) {
  const [x, y] = [oklab(a), oklab(b)];
  if (!x || !y) return Infinity;
  return Math.hypot(x[0] - y[0], x[1] - y[1], x[2] - y[2]);
}

/** The colour among `candidates` that looks most like `color` (the first one, for no colour at all). */
export function nearestColor(color: string, candidates: PaletteColor[]) {
  let best = candidates[0];
  let bestDistance = Infinity;
  for (const candidate of candidates) {
    const distance = colorDistance(key(color), candidate.color);
    if (distance < bestDistance) {
      best = candidate;
      bestDistance = distance;
    }
  }
  return best;
}

/**
 * The colour a layer or top unit is saved with, for the colour asked for: its `current` colour
 * stays; a free colour of its
 * kind is taken as it is; a colour from outside the list (from an earlier version, say) becomes
 * the nearest free one. Gives the reason instead when no colour is free, or when the one asked
 * for is taken - or, with `strict` (an editor's request), is not one offered at all.
 */
export function chooseColor(
  units: Unit[], layers: Layer[], owner: ColorOwner, id: string, wanted: string, strict = false, current?: string,
): { color: string } | { error: string } {
  // Kept as it is when not changed - even when nothing else is free, or another has it too (old
  // data with more layers and top units than colours): only choosing a new colour is checked.
  if (current && key(wanted) === key(current)) return { color: current };
  const free = freeColors(units, layers, owner, id);
  if (!free.length) return { error: NO_FREE_COLOR };
  const entry = paletteEntry(wanted);
  if (entry && offeredTo(owner).includes(entry)) {
    return free.includes(entry) ? { color: entry.color } : { error: COLOR_TAKEN };
  }
  if (strict) return { error: COLOR_NOT_OFFERED };
  return { color: nearestColor(wanted, free).color };
}

/** The position of `color` among the shades of any family, or -1. */
function shadeIndexOf(color: string) {
  for (const family of FAMILIES) {
    const index = family.shades.indexOf(key(color));
    if (index !== -1) return index;
  }
  return -1;
}

/** Layers in the order they are shown: by display order, and as kept for the same order. */
const inDisplayOrder = (layers: Layer[]) =>
  layers.map((layer, index) => ({ layer, index })).sort((a, b) => (a.layer.order ?? 0) - (b.layer.order ?? 0) || a.index - b.index);

/**
 * The colours of every layer and unit, made to follow the rules - the same way on every page, so
 * nothing needs to be saved first. Whatever already follows them is left as it is:
 *   - Layers, in display order: a colour of the list no layer before it has stays; any other
 *     becomes the nearest colour still free (from the whole list, if none is).
 *   - Top units, in display order: the same, among the family colours not taken by a layer or by a
 *     top unit before it.
 *   - Units on the second level: each keeps its shade number (`shade`); one without it (new, moved
 *     under another top unit, or from before shades were kept) gets the position of its colour
 *     among a family's shades if no sibling has it, and otherwise the lowest number no sibling has.
 *     The colour is that shade of the top unit's family (the 11th number starts over).
 *   - Units further down: the colour of the unit on the second level above them, and no shade.
 */
export function applyPalette(units: Unit[], layers: Layer[]): { units: Unit[]; layers: Layer[] } {
  const taken = new Set<string>();
  const pick = (color: string, offered: PaletteColor[]) => {
    const entry = paletteEntry(color);
    const free = offered.filter((candidate) => !taken.has(candidate.color));
    const chosen = entry && free.includes(entry) ? entry : nearestColor(color, free.length ? free : offered);
    taken.add(chosen.color);
    return chosen;
  };

  const layerColors = new Map<string, string>();
  for (const { layer } of inDisplayOrder(layers)) layerColors.set(layer.id, pick(layer.color, FOR_LAYERS).color);

  const tree = unitTree(units);
  const families = new Map<string, PaletteColor>();
  const colors = new Map<string, string>();
  const shades = new Map<string, number>();
  for (const { unit, depth } of tree) {
    if (depth !== 0) continue;
    const family = pick(unit.color, FAMILIES);
    families.set(unit.id, family);
    colors.set(unit.id, family.color);
  }

  // The second level, sibling by sibling in display order (tree order keeps them together).
  const secondLevel = tree.filter(({ depth }) => depth === 1).map(({ unit }) => unit);
  const byTop = new Map<string, Unit[]>();
  for (const unit of secondLevel) byTop.set(unit.parentId, [...(byTop.get(unit.parentId) ?? []), unit]);
  for (const [topId, siblings] of byTop) {
    const used = new Set<number>();
    const waiting: Unit[] = [];
    for (const unit of siblings) {
      if (Number.isInteger(unit.shade) && unit.shade! >= 0 && !used.has(unit.shade!)) {
        used.add(unit.shade!);
        shades.set(unit.id, unit.shade!);
      } else {
        waiting.push(unit);
      }
    }
    for (const unit of waiting) {
      let shade = shadeIndexOf(unit.color);
      if (shade === -1 || used.has(shade)) for (shade = 0; used.has(shade); shade++);
      used.add(shade);
      shades.set(unit.id, shade);
    }
    const family = families.get(topId)!;
    for (const unit of siblings) colors.set(unit.id, family.shades[shades.get(unit.id)! % SHADES]);
  }

  // Deeper: the colour of the second-level unit above (tree order puts it first).
  const parentOf = new Map(tree.map(({ unit }) => [unit.id, unit.parentId]));
  for (const { unit, depth } of tree) {
    if (depth >= 2) colors.set(unit.id, colors.get(parentOf.get(unit.id)!)!);
  }

  return {
    layers: layers.map((layer) => (layerColors.get(layer.id) === layer.color ? layer : { ...layer, color: layerColors.get(layer.id)! })),
    units: units.map((unit) => {
      // A unit outside the tree (in a loop of parents) is left as it is.
      if (!colors.has(unit.id)) return unit;
      const { shade, ...rest } = unit;
      const color = colors.get(unit.id)!;
      if (shades.has(unit.id)) {
        return shade === shades.get(unit.id) && unit.color === color ? unit : { ...rest, color, shade: shades.get(unit.id) };
      }
      return shade === undefined && unit.color === color ? unit : { ...rest, color };
    }),
  };
}
