// The one-time move from the earlier fixed colours to the colour table (SharePoint version).
//
// Before the table, layers and top units took one of 13 fixed colours, and the units on the second
// level took, automatically, a shade of their top unit's colour, kept in `shade`. Data saved before
// the table (no `settings.colorModel`) is moved over when read - the same way on every page, and
// for old backups too - and the next save writes it with `colorModel: 2`, so it is never moved again:
//   1. The colours as they were shown, worked out by the earlier rules (legacyPalette).
//   2. Layers, then top units, each in display order: the nearest table colour not yet taken.
//   3. For each top unit T, its second-level units in display order: the nearest table colour still
//      free to the old shade - not a layer's or top unit's colour, not one given to a sibling before
//      it, and not T's - kept as the choice of T's editors (settings.unitColorChoices[T][unit]);
//      none when nothing is free. Units further down get no choice: they show the colour above them.
//   4. Categories: the nearest table colour (two may share one).
//   5. `shade` leaves the units.
import type { Category, Layer, SiteSettings, Unit } from './types.ts';
import { unitTree } from './units.ts';
import { colorDistance, layersInDisplayOrder, nearestTableColor, OFFER_ORDER, type TableColor } from './palette.ts';

/** The colour model of data saved with the colour table (see SiteSettings.colorModel). */
export const COLOR_MODEL = 2;

/** A unit as saved before the colour table: with its shade number on the second level. */
export type LegacyUnit = Unit & { shade?: number };

// ---------- the earlier colours ----------

interface LegacyColor {
  name: string;
  color: string;
  /** The shades given to the units beneath a top unit of this colour; none for a layer-only colour. */
  shades: string[];
}

/** How many shades each family had; the 11th unit beneath the same top unit started over. */
const LEGACY_SHADES = 10;

/** The 13 earlier fixed colours, in the order they were offered. */
export const LEGACY_PALETTE: LegacyColor[] = [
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

const LEGACY_FAMILIES = LEGACY_PALETTE.filter((entry) => entry.shades.length > 0);
const LEGACY_FOR_LAYERS = [...LEGACY_PALETTE.filter((entry) => !entry.shades.length), ...LEGACY_FAMILIES];

const key = (color: string | undefined) => String(color ?? '').toLowerCase();

function nearestOf<T extends { color: string }>(color: string, candidates: T[]): T {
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

/** The position of `color` among the shades of any earlier family, or -1. */
function legacyShadeIndexOf(color: string) {
  for (const family of LEGACY_FAMILIES) {
    const index = family.shades.indexOf(key(color));
    if (index !== -1) return index;
  }
  return -1;
}

/**
 * The colours of every layer and unit as the earlier rules showed them (the former applyPalette):
 * layers, then top units, in display order, each a colour of the earlier list nobody before it had;
 * second-level units a shade of their top unit's colour, by their shade number; units further down
 * the colour of the second-level unit above them. Gives the colour of each layer and unit by id
 * (a unit in a loop of parents has none).
 */
export function legacyColors(units: LegacyUnit[], layers: Layer[]): Map<string, string> {
  const taken = new Set<string>();
  const pick = (color: string, offered: LegacyColor[]) => {
    const exact = offered.find((entry) => entry.color === key(color));
    const free = offered.filter((candidate) => !taken.has(candidate.color));
    const chosen = exact && free.includes(exact) ? exact : nearestOf(color, free.length ? free : offered);
    taken.add(chosen.color);
    return chosen;
  };

  const colors = new Map<string, string>();
  for (const layer of layersInDisplayOrder(layers)) colors.set(layer.id, pick(layer.color, LEGACY_FOR_LAYERS).color);

  const tree = unitTree(units);
  const families = new Map<string, LegacyColor>();
  for (const { unit, depth } of tree) {
    if (depth !== 0) continue;
    const family = pick(unit.color, LEGACY_FAMILIES);
    families.set(unit.id, family);
    colors.set(unit.id, family.color);
  }

  const byTop = new Map<string, LegacyUnit[]>();
  for (const { unit, depth } of tree) if (depth === 1) byTop.set(unit.parentId, [...(byTop.get(unit.parentId) ?? []), unit]);
  for (const [topId, siblings] of byTop) {
    const used = new Set<number>();
    const shades = new Map<string, number>();
    const waiting: LegacyUnit[] = [];
    for (const unit of siblings) {
      if (Number.isInteger(unit.shade) && unit.shade! >= 0 && !used.has(unit.shade!)) {
        used.add(unit.shade!);
        shades.set(unit.id, unit.shade!);
      } else {
        waiting.push(unit);
      }
    }
    for (const unit of waiting) {
      let shade = legacyShadeIndexOf(unit.color);
      if (shade === -1 || used.has(shade)) for (shade = 0; used.has(shade); shade++);
      used.add(shade);
      shades.set(unit.id, shade);
    }
    const family = families.get(topId)!;
    for (const unit of siblings) colors.set(unit.id, family.shades[shades.get(unit.id)! % LEGACY_SHADES]);
  }

  for (const { unit, depth } of tree) if (depth >= 2) colors.set(unit.id, colors.get(unit.parentId)!);
  return colors;
}

// ---------- the move ----------

/** What the move works on: the settings file's lists, filled in as read. */
interface ColorData {
  units: Unit[];
  layers: Layer[];
  categories: Category[];
  settings: SiteSettings;
}

/** Whether data was saved before the colour table, judged by the settings as found in the file itself. */
export const needsColorMigration = (settings: Partial<SiteSettings> | undefined | null) =>
  settings?.colorModel !== COLOR_MODEL;

/**
 * The data moved to the colour table (see the top of this file). Gives new lists; `data` is left
 * as it is. Called only for data saved before the table (needsColorMigration).
 */
export function migrateColors<T extends ColorData>(data: T): T {
  const old = legacyColors(data.units as LegacyUnit[], data.layers);
  const shown = (id: string, stored: string) => old.get(id) ?? stored;

  // Layers, then top units, in display order: the nearest table colour still free.
  const taken = new Set<string>();
  const takeNearest = (color: string) => {
    const free = OFFER_ORDER.filter((entry) => !taken.has(entry.color));
    const chosen = nearestTableColor(color, free.length ? free : OFFER_ORDER)!;
    taken.add(chosen.color);
    return chosen.color;
  };
  const colors = new Map<string, string>();
  for (const layer of layersInDisplayOrder(data.layers)) colors.set(layer.id, takeNearest(shown(layer.id, layer.color)));
  const tree = unitTree(data.units);
  for (const { unit, depth } of tree) if (depth === 0) colors.set(unit.id, takeNearest(shown(unit.id, unit.color)));

  // The second level: the choices of each top unit's editors, sibling by sibling in display order.
  const choices: Record<string, Record<string, string>> = { ...(data.settings.unitColorChoices ?? {}) };
  for (const { unit: top, depth } of tree) {
    if (depth !== 0) continue;
    const given = new Set<string>();
    const chosen: Record<string, string> = {};
    for (const { unit, depth: level } of tree) {
      if (level !== 1 || unit.parentId !== top.id) continue;
      const free: TableColor[] = OFFER_ORDER.filter((entry) => !taken.has(entry.color) && !given.has(entry.color));
      // None free: no choice; the unit shows its top unit's colour.
      if (!free.length) continue;
      const color = nearestTableColor(shown(unit.id, unit.color), free)!.color;
      given.add(color);
      chosen[unit.id] = color;
    }
    if (Object.keys(chosen).length) choices[top.id] = { ...(choices[top.id] ?? {}), ...chosen };
  }

  return {
    ...data,
    layers: data.layers.map((layer) => ({ ...layer, color: colors.get(layer.id) ?? layer.color })),
    // Every unit beneath a top unit is stored with its colour by applyColors, which runs next.
    units: data.units.map((unit) => {
      const { shade: _shade, ...rest } = unit as LegacyUnit;
      return colors.has(unit.id) ? { ...rest, color: colors.get(unit.id)! } : rest;
    }),
    categories: data.categories.map((category) => ({ ...category, color: nearestTableColor(category.color)!.color })),
    settings: {
      ...data.settings,
      colorModel: COLOR_MODEL,
      ...(Object.keys(choices).length ? { unitColorChoices: choices } : {}),
    },
  };
}
