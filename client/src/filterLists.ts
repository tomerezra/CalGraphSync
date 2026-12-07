// The filter panel (SharePoint version, see FilterPanel.tsx) for the plain lists - layers,
// categories and statuses - and for the export picker ("מה לייצא" in "ייבוא וגיבוי"). Pure logic
// only, so that it can be tested. A list's filter is the items left unticked, in the list's order:
// an item added later is ticked.
import type { PanelColumn, PanelRow } from './filterPanelModel.ts';
import { exactTicks, stateOf, treeColumns } from './filterTree.ts';
import type { Category, Unit } from './types.ts';
import { unitPath, unitTree } from './units.ts';

/** An item of a plain list: its id, name and (layers, categories) colour. */
export interface ListItem {
  id: string;
  name: string;
  color?: string;
  /** Shown on hover instead of the name (a category's owner). */
  title?: string;
}

/** How many of `ids` are shown out of how many; hidden ids of items that are gone are not counted. */
export function listCounts(ids: string[], hidden: string[]) {
  const off = new Set(hidden);
  return { shown: ids.filter((id) => !off.has(id)).length, total: ids.length };
}

/**
 * A click on a box that stands for `group` (one item, or a column's head): when all of them are
 * shown, all are hidden; otherwise all are shown. The result in the list's order.
 */
export function toggleItems(ids: string[], hidden: string[], group: string[]): string[] {
  const off = new Set(hidden.filter((id) => ids.includes(id)));
  const hide = stateOf(off, group) === 'on';
  for (const id of group) {
    if (hide) off.add(id);
    else off.delete(id);
  }
  return ids.filter((id) => off.has(id));
}

/** "סמן הכל" (nothing unticked) or "נקה הכל" (everything unticked). */
export const setAllItems = (ids: string[], show: boolean): string[] => (show ? [] : [...ids]);

/** The rows of a plain list, each with its box and (if it has one) its colour. */
function itemRows(items: ListItem[], ids: string[], hidden: string[], set: (hidden: string[]) => void, prefix = ''): PanelRow[] {
  const off = new Set(hidden);
  return items.map((item) => ({
    key: `${prefix}${item.id}`,
    label: item.name,
    title: item.title,
    swatch: item.color,
    state: off.has(item.id) ? 'off' : 'on',
    onToggle: () => set(toggleItems(ids, hidden, [item.id])),
  }));
}

/** A plain list (layers, statuses) as one column without a head. */
export function listColumns(items: ListItem[], hidden: string[], set: (hidden: string[]) => void): PanelColumn[] {
  const ids = items.map((item) => item.id);
  return [{ key: 'list', rows: itemRows(items, ids, hidden, set) }];
}

/** The column of the categories that belong to no מסגרת (or to one that was deleted). */
export const GENERAL_CATEGORIES = 'כלליות';

/** The top מסגרת above `id` (or itself), as the tree shows it; '' when it does not exist. */
function topOf(byId: Map<string, Unit>, id: string): string {
  const seen = new Set<string>();
  let unit = byId.get(id);
  if (!unit) return '';
  while (byId.has(unit.parentId) && unit.parentId !== unit.id && !seen.has(unit.id)) {
    seen.add(unit.id);
    unit = byId.get(unit.parentId)!;
  }
  return unit.id;
}

/**
 * The categories by group: "כלליות" (no owner, or an owner that was deleted), then a column per top
 * מסגרת that has categories of its own (an owner's top, in tree order, in the top's colour; the
 * owner's path shows on hover). When no category has an owner: one column without a head.
 * Filtering stays one flat list; each column's head ticks its categories.
 */
export function categoryColumns(categories: Category[], units: Unit[], hidden: string[], set: (hidden: string[]) => void): PanelColumn[] {
  const byId = new Map(units.map((unit) => [unit.id, unit]));
  const ids = categories.map((category) => category.id);
  const owned = categories.map((category) => ({ category, top: category.ownerUnit ? topOf(byId, category.ownerUnit) : '' }));
  const item = ({ category, top }: (typeof owned)[number]): ListItem => ({
    id: category.id,
    name: category.name,
    color: category.color,
    title: top ? `${category.name} (${unitPath(byId, category.ownerUnit!)})` : undefined,
  });
  if (owned.every(({ top }) => !top)) return [{ key: 'list', rows: itemRows(owned.map(item), ids, hidden, set) }];

  const off = new Set(hidden);
  const column = (key: string, name: string, color: string | undefined, members: typeof owned): PanelColumn => {
    const group = members.map(({ category }) => category.id);
    return {
      key,
      head: {
        name,
        color,
        state: stateOf(off, group),
        onToggle: () => set(toggleItems(ids, hidden, group)),
        ...listCounts(group, hidden),
      },
      rows: itemRows(members.map(item), ids, hidden, set, `${key}:`),
    };
  };
  const general = owned.filter(({ top }) => !top);
  const columns = general.length ? [column('general', GENERAL_CATEGORIES, undefined, general)] : [];
  for (const { unit, depth } of unitTree(units)) {
    if (depth > 0) continue;
    const members = owned.filter(({ top }) => top === unit.id);
    if (members.length) columns.push(column(unit.id, unit.name, unit.color, members));
  }
  return columns;
}

/**
 * The filter "סיווג" (SharePoint version) as a plain list: its four ticks, kept as the ids left
 * unticked. "מקומי" and "משותף" add the other מסגרות' events of that term (one's own are always
 * shown); the two public ticks show or hide every everyone's event of a מסגרת of their kind.
 */
export const CLASS_ITEMS: ListItem[] = [
  { id: 'local', name: 'מקומי' },
  { id: 'shared', name: 'משותף' },
  { id: 'seniors', name: 'ציבורי בכירים' },
  { id: 'public', name: 'ציבורי רגיל' },
];
export const CLASS_IDS = CLASS_ITEMS.map((item) => item.id);
type ClassTicks = { local: boolean; shared: boolean; hideSeniors: boolean; hidePublic: boolean };

/** The ticks left clear, in the list's order. */
export const classHidden = (filters: ClassTicks): string[] =>
  CLASS_IDS.filter((id) => (id === 'local' ? !filters.local : id === 'shared' ? !filters.shared : id === 'seniors' ? filters.hideSeniors : filters.hidePublic));

/** The ticks left clear as the filters keep them. */
export const classFilter = (hidden: string[]): ClassTicks => ({
  local: !hidden.includes('local'),
  shared: !hidden.includes('shared'),
  hideSeniors: hidden.includes('seniors'),
  hidePublic: hidden.includes('public'),
});

/** The start: "מקומי" and "משותף" clear, both public ticks on. The button is "active" only when it differs. */
const CLASS_START = ['local', 'shared'];
export const classActive = (hidden: string[]) => CLASS_IDS.some((id) => hidden.includes(id) !== CLASS_START.includes(id));

/** The summary lines at the panels' heads. */
export const layerSummary = (shown: number, total: number) => `מוצגות ${shown} מתוך ${total} שכבות`;
export const categorySummary = (shown: number, total: number) => `מוצגות ${shown} מתוך ${total} קטגוריות`;
export const statusSummary = (shown: number, total: number) => `מוצגים ${shown} מתוך ${total} סטטוסים`;
export const classSummary = (shown: number, total: number) => `מוצגים ${shown} מתוך ${total} סיווגים`;
export const exportSummary = (shown: number, total: number) => `נבחרו ${shown} מתוך ${total}`;

/** Added to the export picker's summary when nothing is chosen (the filters say " - לא יוצג דבר"). */
export const NOTHING_EXPORTED = ' - לא ייוצא דבר';

/**
 * The export picker's wording: with layers to export (an administrator's) it speaks of שכבות
 * ומסגרות; without (an editor's) of מסגרות only.
 */
export function exportWording(hasLayers: boolean) {
  return hasLayers
    ? {
        label: 'שכבות ומסגרות',
        hint: 'הקובץ יכלול את המופעים של השכבות והמסגרות שנבחרו, בטווח התאריכים.',
        pickOne: 'יש לבחור לפחות שכבה או מסגרת אחת.',
      }
    : {
        label: 'מסגרות',
        hint: 'הקובץ יכלול את המופעים של המסגרות שנבחרו, בטווח התאריכים.',
        pickOne: 'יש לבחור לפחות מסגרת אחת.',
      };
}

/** The export picker's first column. */
export const EXPORT_LAYERS = 'שכבות';

/** The export picker's keys, layers first: "layer:<id>", then "unit:<id>" in tree order. */
export const exportKeys = (layers: { id: string }[], units: Unit[]) => [
  ...layers.map((layer) => `layer:${layer.id}`),
  ...unitTree(units).map(({ unit }) => `unit:${unit.id}`),
];

/**
 * The export picker "מה לייצא": a column "שכבות" (only when there are layers to export - an
 * administrator's), then a column per top מסגרת. Every row exports its own שכבה or מסגרת only; a
 * bold row or a column's head ticks all of its block. `unticked`: the keys left out (see
 * exportKeys); each click hands `set` the new list, in the keys' order.
 */
export function exportColumns(layers: ListItem[], units: Unit[], unticked: string[], set: (unticked: string[]) => void): PanelColumn[] {
  const keys = exportKeys(layers, units);
  const off = new Set(unticked);
  const layerIds = layers.map((layer) => layer.id);
  const hiddenLayers = layerIds.filter((id) => off.has(`layer:${id}`));
  const hiddenUnits = new Set(units.map((unit) => unit.id).filter((id) => off.has(`unit:${id}`)));
  const ordered = (next: Set<string>) => keys.filter((key) => next.has(key));
  const setLayers = (hidden: string[]) =>
    set(ordered(new Set([...unticked.filter((key) => !key.startsWith('layer:')), ...hidden.map((id) => `layer:${id}`)])));
  const setUnits = (hidden: Set<string>) =>
    set(ordered(new Set([...unticked.filter((key) => !key.startsWith('unit:')), ...[...hidden].map((id) => `unit:${id}`)])));

  const columns: PanelColumn[] = [];
  if (layers.length) {
    columns.push({
      key: 'layers',
      head: {
        name: EXPORT_LAYERS,
        state: stateOf(new Set(hiddenLayers), layerIds),
        onToggle: () => setLayers(toggleItems(layerIds, hiddenLayers, layerIds)),
        ...listCounts(layerIds, hiddenLayers),
      },
      rows: itemRows(layers, layerIds, hiddenLayers, setLayers, 'layer:'),
    });
  }
  return [...columns, ...treeColumns(units, exactTicks(units, hiddenUnits, setUnits))];
}

/** The chosen keys as the export asks for them: exactly these מסגרות and layers. */
export const exportChoice = (chosen: string[]) => ({
  units: chosen.filter((key) => key.startsWith('unit:')).map((key) => key.slice(5)),
  layers: chosen.filter((key) => key.startsWith('layer:')).map((key) => key.slice(6)),
});
