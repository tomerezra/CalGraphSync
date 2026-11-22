// The colour table of layers, units and categories (SharePoint version).
//
// One table of 52 colours (user, 18.11): 12 columns of 4 shades each - pale, light, base and dark,
// the same lightness along each row - and a separate row of 4 dark colours. Layers and top units
// (those with no unit above them) take colours of the table, and no two of them have the same
// colour. Every unit beneath a top unit is stored with its top unit's colour. Categories take any
// colour of the table, shared or not.
//
// The colours in the files are corrected when they are read (applyColors, called from fillSettings
// in files/dataDecode.ts, after the one-time move from the earlier colours in colorMigration.ts),
// so everyone's page works out the same colours.
import type { Layer, Unit } from './types.ts';
import { unitTree } from './units.ts';

/** The rows of the table, from the palest down. */
export type TableRow = 'pale' | 'light' | 'base' | 'dark';

export interface TableColor {
  /** The colour's name, as shown to users. */
  name: string;
  /** "#rrggbb", lower case. */
  color: string;
  /** The text drawn on the colour: dark or white, whichever reads better. */
  text: string;
  /** The column's name (the name of the base shade), or "צבעים כהים" for the separate row. */
  column: string;
  /** Its row in the table; the separate row of dark colours has none. */
  row?: TableRow;
}

/** The text colours used on the table's colours. */
export const DARK_TEXT = '#1f2328';
export const WHITE_TEXT = '#ffffff';

export const ROWS: TableRow[] = ['pale', 'light', 'base', 'dark'];

/** The name of each shade: the column's name, with this word after it (none for the base). */
const ROW_WORDS: Record<TableRow, string> = { pale: 'חיוור', light: 'בהיר', base: '', dark: 'עמוק' };

/** The 12 columns, each with its 4 shades in the order of ROWS. */
export const TABLE_COLUMNS: { name: string; colors: [string, string, string, string] }[] = [
  { name: 'אדום', colors: ['#ffcdc8', '#ff9b93', '#ff4a4b', '#bc001d'] },
  { name: 'כתום', colors: ['#ffd0b1', '#ffa05c', '#e07400', '#974c00'] },
  { name: 'ענבר', colors: ['#fff0d2', '#ffdd95', '#fec000', '#d6a200'] },
  { name: 'ליים', colors: ['#c7ea88', '#a2cd42', '#7ea600', '#536f00'] },
  { name: 'ירוק', colors: ['#99f3ad', '#5ad87e', '#00b352', '#007835'] },
  { name: 'טורקיז', colors: ['#5ff7e6', '#00d7c6', '#00ac9f', '#00736a'] },
  { name: 'תכלת', colors: ['#a7e6ff', '#27cdff', '#00a4d0', '#006e8c'] },
  { name: 'כחול', colors: ['#c4e2ff', '#8bbeff', '#3c95ff', '#0061be'] },
  { name: 'אינדיגו', colors: ['#c7cdff', '#afb2ff', '#8782ff', '#5c11ff'] },
  { name: 'סגול', colors: ['#f9ccff', '#d79fff', '#c15dff', '#8f00cb'] },
  { name: "ורוד-מג'נטה", colors: ['#ffc9e1', '#ff92c8', '#ff26ab', '#b10074'] },
  { name: 'אפור-כחלחל', colors: ['#d7dfe8', '#afbcca', '#8897a7', '#546577'] },
];

/** The name of the separate row of dark colours. */
export const DARK_COLORS_ROW = 'צבעים כהים';

/** The separate row of dark colours. */
export const DARK_COLORS: { name: string; color: string }[] = [
  { name: 'כחול כהה', color: '#1f3f8f' },
  { name: 'חום', color: '#6d4024' },
  { name: 'ירוק חאקי', color: '#7b8a3e' },
  { name: 'שחור', color: '#23272c' },
];

const channel = (c: number) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);

/** The relative luminance of a "#rrggbb" colour (WCAG). */
function luminance(color: string) {
  const [r, g, b] = [1, 3, 5].map((i) => channel(parseInt(color.slice(i, i + 2), 16) / 255));
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

/** The WCAG contrast ratio between two "#rrggbb" colours. */
export function contrastRatio(a: string, b: string) {
  const [light, dark] = [luminance(a), luminance(b)].sort((x, y) => y - x);
  return (light + 0.05) / (dark + 0.05);
}

/**
 * The text on a colour of the table: dark on the pale and light rows, white on the dark rows,
 * and on the base row whichever reads better. On the two dark-row colours where white reads worse
 * than dark (ענבר עמוק, ירוק חאקי), dark text.
 */
function textOn(color: string) {
  return contrastRatio(color, WHITE_TEXT) >= contrastRatio(color, DARK_TEXT) ? WHITE_TEXT : DARK_TEXT;
}

/** Every colour of the table, row by row as shown (pale, light, base, dark), then the dark colours. */
export const COLOR_TABLE: TableColor[] = [
  ...ROWS.flatMap((row, index) => TABLE_COLUMNS.map(({ name, colors }) => ({
    name: ROW_WORDS[row] ? `${name} ${ROW_WORDS[row]}` : name, color: colors[index], text: textOn(colors[index]), column: name, row,
  }))),
  ...DARK_COLORS.map(({ name, color }) => ({ name, color, text: textOn(color), column: DARK_COLORS_ROW })),
];

/**
 * The order in which colours are handed out automatically (a new layer or top unit without a
 * colour, or one corrected to the first free colour): the base row first, then the dark row and
 * the dark colours, then the light and pale rows.
 */
export const OFFER_ORDER: TableColor[] = [
  ...COLOR_TABLE.filter((entry) => entry.row === 'base'),
  ...COLOR_TABLE.filter((entry) => entry.row === 'dark'),
  ...COLOR_TABLE.filter((entry) => !entry.row),
  ...COLOR_TABLE.filter((entry) => entry.row === 'light'),
  ...COLOR_TABLE.filter((entry) => entry.row === 'pale'),
];

export const NO_FREE_COLOR = 'אין צבע פנוי – יש לשחרר צבע משכבה או ממסגרת אחרת';
export const COLOR_TAKEN = 'הצבע שנבחר כבר תפוס על ידי שכבה או מסגרת אחרת. יש לבחור צבע פנוי.';
export const COLOR_NOT_OFFERED = 'יש לבחור צבע מהרשימה';

/** What takes a unique colour of the table: a layer, or a top unit. */
export type ColorOwner = 'layer' | 'top';

const key = (color: string | undefined) => String(color ?? '').toLowerCase();

/** The colour of the table, if `color` is one (any case). */
export const tableEntry = (color: string | undefined) => COLOR_TABLE.find((entry) => entry.color === key(color));

/** Whether `color` is a colour of the table (any case). */
export const isTableColor = (color: string | undefined) => !!tableEntry(color);

/**
 * Whether a unit is a top unit: no unit above it, or one that is missing (as unitTree places it).
 * The one rule for the colour field, the saves and applyColors.
 */
export const isTopUnit = (units: Pick<Unit, 'id'>[], unit: Pick<Unit, 'id' | 'parentId'>) =>
  !unit.parentId || unit.parentId === unit.id || !units.some((other) => other.id === unit.parentId);

/** The ids of the top units: those with no unit above them (or whose unit above is missing). */
export function topUnitIds(units: Unit[]) {
  return new Set(unitTree(units).filter(({ depth }) => depth === 0).map(({ unit }) => unit.id));
}

/**
 * The colours of the table already taken by a layer or a top unit - except by the one being
 * edited (`self`), whose own colour is still free to it.
 */
export function takenColors(units: Unit[], layers: Layer[], self?: { owner: ColorOwner; id: string }) {
  const tops = topUnitIds(units);
  const taken = new Set<string>();
  for (const layer of layers) if (!(self?.owner === 'layer' && self.id === layer.id)) taken.add(key(layer.color));
  for (const unit of units) if (tops.has(unit.id) && !(self?.owner === 'top' && self.id === unit.id)) taken.add(key(unit.color));
  return taken;
}

/** The colours a layer or top unit may choose now, in the order handed out: those nobody else has. */
export function freeColors(units: Unit[], layers: Layer[], owner: ColorOwner, id?: string) {
  const taken = takenColors(units, layers, id ? { owner, id } : undefined);
  return OFFER_ORDER.filter((entry) => !taken.has(entry.color));
}

/**
 * The first colour a new layer or top unit takes now ("" when none is free): one not in `avoid`
 * (the colours editors chose beneath, which it would clear) while there is one.
 */
export function firstFreeColor(units: Unit[], layers: Layer[], owner: ColorOwner, id?: string, avoid?: Set<string>) {
  const free = freeColors(units, layers, owner, id);
  return (free.find((entry) => !avoid?.has(entry.color)) ?? free[0])?.color ?? '';
}

/**
 * The message the colour field shows when no colour is free for `owner`, if it does: a save that
 * fails with it does not repeat it (see EditDialog's `shownInForm`).
 */
export const noFreeColorShown = (units: Unit[], layers: Layer[], owner: ColorOwner, id?: string) =>
  freeColors(units, layers, owner, id).length === 0 ? NO_FREE_COLOR : undefined;

// ---------- distance between colours ----------

/** A colour in the OKLab space, where distance follows how different colours look. */
function oklab(color: string): [number, number, number] | null {
  if (!/^#[0-9a-f]{6}$/i.test(color)) return null;
  const [r, g, b] = [1, 3, 5].map((i) => channel(parseInt(color.slice(i, i + 2), 16) / 255));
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

/**
 * The colour among `candidates` that looks most like `color` - the first one for no colour at all
 * (or one that is not "#rrggbb"); undefined when there are no candidates.
 */
export function nearestColor<T extends { color: string }>(color: string, candidates: T[]): T | undefined {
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

/** The colour of the table that looks most like `color` (among `candidates`, the whole table by default). */
export const nearestTableColor = (color: string, candidates: TableColor[] = OFFER_ORDER) => nearestColor(color, candidates);

/**
 * The colour a layer or top unit is saved with, for the colour asked for: its `current` colour
 * stays; a free colour of the table is taken as it is; a colour from outside the table becomes the
 * nearest free one. Gives the reason instead when no colour is free, or when the one asked for is
 * taken - or, with `strict` (an editor's request), is not one of the table.
 */
export function chooseColor(
  units: Unit[], layers: Layer[], owner: ColorOwner, id: string, wanted: string, strict = false, current?: string,
): { color: string } | { error: string } {
  // Kept as it is when not changed - even when nothing else is free, or another has it too (old
  // data with more layers and top units than colours): only choosing a new colour is checked.
  if (current && key(wanted) === key(current)) return { color: current };
  const free = freeColors(units, layers, owner, id);
  if (!free.length) return { error: NO_FREE_COLOR };
  const entry = tableEntry(wanted);
  if (entry) return free.includes(entry) ? { color: entry.color } : { error: COLOR_TAKEN };
  if (strict) return { error: COLOR_NOT_OFFERED };
  return { color: nearestTableColor(wanted, free)!.color };
}

/** Layers in the order they are shown: by display order, and as kept for the same order. */
export const layersInDisplayOrder = (layers: Layer[]) =>
  layers.map((layer, index) => ({ layer, index })).sort((a, b) => (a.layer.order ?? 0) - (b.layer.order ?? 0) || a.index - b.index)
    .map(({ layer }) => layer);

/**
 * The colours of every layer and unit, made to follow the rules - the same way on every page, so
 * nothing needs to be saved first. Whatever already follows them is left as it is:
 *   - Layers, then top units, each in display order: a colour of the table that no layer or top
 *     unit before it has stays; any other becomes the nearest colour still free (from the whole
 *     table, if none is).
 *   - Every unit beneath: stored with its top unit's colour (what each viewer sees beneath their
 *     own branch is worked out apart, from the editors' choices in the settings).
 */
export function applyColors(units: Unit[], layers: Layer[]): { units: Unit[]; layers: Layer[] } {
  const taken = new Set<string>();
  const pick = (color: string) => {
    const entry = tableEntry(color);
    const free = OFFER_ORDER.filter((candidate) => !taken.has(candidate.color));
    const chosen = entry && free.includes(entry) ? entry : nearestTableColor(color, free.length ? free : OFFER_ORDER)!;
    taken.add(chosen.color);
    return chosen.color;
  };

  const layerColors = new Map<string, string>();
  for (const layer of layersInDisplayOrder(layers)) layerColors.set(layer.id, pick(layer.color));

  // Tree order puts each unit after the one above it.
  const tree = unitTree(units);
  const colors = new Map<string, string>();
  for (const { unit, depth } of tree) if (depth === 0) colors.set(unit.id, pick(unit.color));
  for (const { unit, depth } of tree) if (depth > 0) colors.set(unit.id, colors.get(unit.parentId)!);

  return {
    layers: layers.map((layer) => (layerColors.get(layer.id) === layer.color ? layer : { ...layer, color: layerColors.get(layer.id)! })),
    // A unit outside the tree (in a loop of parents) is left as it is.
    units: units.map((unit) => (!colors.has(unit.id) || colors.get(unit.id) === unit.color ? unit : { ...unit, color: colors.get(unit.id)! })),
  };
}

// ---------- the colour picker (ColorPicker.tsx) ----------

/** One cell of the colour picker. */
export interface PickerCell extends TableColor {
  /** Who holds the colour, when it is taken (a layer or top unit, or a unit beside it): it cannot be chosen. */
  holder?: string;
  /** The colour chosen now. */
  selected: boolean;
  /** The colour of the unit above (marked with a ring). */
  parentColor: boolean;
}

/** The rows of the colour picker: the table's 4 rows of 12, then "צבעים כהים" with its 4. */
export function pickerCells(
  value: string | null, taken: Map<string, string>, parent?: { name: string; color: string },
): { label?: string; cells: PickerCell[] }[] {
  const cell = (entry: TableColor): PickerCell => ({
    ...entry,
    ...(taken.has(entry.color) ? { holder: taken.get(entry.color)! } : {}),
    selected: !!value && key(value) === entry.color,
    parentColor: !!parent && key(parent.color) === entry.color,
  });
  return [
    ...ROWS.map((row) => ({ cells: COLOR_TABLE.filter((entry) => entry.row === row).map(cell) })),
    { label: DARK_COLORS_ROW, cells: COLOR_TABLE.filter((entry) => !entry.row).map(cell) },
  ];
}

/** The words for "כמו המסגרת שמעל", with the name of the unit above. */
export const sameAsAbove = (parentName: string) => `כמו המסגרת שמעל (${parentName})`;

/**
 * The status line at the bottom of the colour picker: for the cell the mouse is on - its name,
 * free or taken (and by whom), and whether it is the colour of the unit above; otherwise, the
 * colour chosen now.
 */
export function pickerStatus(
  hovered: PickerCell | null, value: string | null, parent?: { name: string; color: string },
): string[] {
  if (hovered) {
    const lines = hovered.holder ? [`${hovered.name} – תפוס`, `מחזיק בו: ${hovered.holder}`] : [`${hovered.name} – פנוי`];
    if (hovered.parentColor) lines.push('זה הצבע של המסגרת שמעל (= "כמו המסגרת שמעל")');
    return lines;
  }
  if (!value) return parent ? [`${sameAsAbove(parent.name)} – הצבע הנוכחי`] : [];
  const current = tableEntry(value);
  return current ? [`${current.name} – הצבע הנוכחי`] : [];
}

/** Who holds a taken colour, in the picker's words (its title and status line). */
export const LAYER_HOLDER = (name: string) => `שכבה "${name}"`;
export const TOP_HOLDER = (name: string) => `המסגרת העליונה ${name}`;
export const SIBLING_HOLDER = (name: string) => `המסגרת המקבילה ${name}`;

/** The colours held by layers and top units - but `self` - with who holds each (for ColorPicker). */
export function heldBy(units: Unit[], layers: Layer[], self?: { owner: ColorOwner; id: string }) {
  const tops = topUnitIds(units);
  const held = new Map<string, string>();
  for (const layer of layers) {
    if (!(self?.owner === 'layer' && self.id === layer.id) && !held.has(key(layer.color))) held.set(key(layer.color), LAYER_HOLDER(layer.name));
  }
  for (const unit of units) {
    if (tops.has(unit.id) && !(self?.owner === 'top' && self.id === unit.id) && !held.has(key(unit.color))) held.set(key(unit.color), TOP_HOLDER(unit.name));
  }
  return held;
}
