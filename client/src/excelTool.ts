// SharePoint version: the Excel events tool ("ייבוא וייצוא לאקסל" in the settings). Who may export,
// download the empty file and import, and into which מסגרות and layers. Used both by the rules
// (files/excel.ts) and by the settings screen, so the two always agree.
import { ADMIN, HOLIDAYS, type Layer, type Unit } from './types.ts';
import { unitTree } from './units.ts';
import { withDescendants } from './files/rules.ts';

type Who = { role: string; unitId: string };

/** A מסגרת as the Excel file names it: its path from the top, "פיקוד / חטיבה א". */
export interface ExcelUnit { id: string; path: string[]; label: string }
export interface ExcelLayer { id: string; name: string; label: string }

/** Between the names of a מסגרת's path in the file. */
export const PATH_SEPARATOR = ' / ';
/** Before a layer's name in the file: "שכבה: אירועי פיקוד". */
export const LAYER_PREFIX = 'שכבה: ';

export function unitPathNames(units: Map<string, Unit>, id: string): string[] {
  const names: string[] = [];
  const seen = new Set<string>();
  for (let unit = units.get(id); unit && !seen.has(unit.id); unit = units.get(unit.parentId)) {
    seen.add(unit.id);
    names.unshift(unit.name);
  }
  return names;
}

export const layerLabel = (name: string) => `${LAYER_PREFIX}${name}`;

/**
 * The מסגרות and layers whose events the user may export and import, in the order of the tree.
 * A system administrator: every מסגרת and every events layer (never a holidays layer). An editor:
 * their own מסגרת and the ones beneath it, and no layer (only an administrator imports into layers).
 * Anyone else (a visitor who is not logged in): nothing.
 */
export function excelOwners(user: Who | null, units: Unit[], layers: Layer[]): { units: ExcelUnit[]; layers: ExcelLayer[] } {
  if (!user) return { units: [], layers: [] };
  const byId = new Map(units.map((unit) => [unit.id, unit]));
  const reach = user.role === ADMIN ? null : withDescendants(units, [user.unitId]);
  const ownUnits = unitTree(units)
    .filter(({ unit }) => !reach || reach.has(unit.id))
    .map(({ unit }) => {
      const path = unitPathNames(byId, unit.id);
      return { id: unit.id, path, label: path.join(PATH_SEPARATOR) };
    });
  const ownLayers = user.role !== ADMIN ? [] : [...layers]
    .filter((layer) => layer.kind !== HOLIDAYS)
    .sort((a, b) => (a.order ?? 0) - (b.order ?? 0) || a.name.localeCompare(b.name, 'he'))
    .map((layer) => ({ id: layer.id, name: layer.name, label: layerLabel(layer.name) }));
  return { units: ownUnits, layers: ownLayers };
}

/**
 * The מסגרות of the export picker "מה לייצא" (SharePoint version): those the user may export
 * (`ownIds`, see excelOwners), in the colours the user sees them everywhere else (`seen`, see
 * unitsForViewer) - the picker matches the filter bar, while the rest of the settings keep the
 * stored colours. A מסגרת missing from `seen` keeps its stored colour.
 */
export function exportPickUnits(units: Unit[], seen: Unit[], ownIds: Set<string>): Unit[] {
  const colors = new Map(seen.map((unit) => [unit.id, unit.color]));
  return units
    .filter((unit) => ownIds.has(unit.id))
    .map((unit) => {
      const color = colors.get(unit.id);
      return color && color !== unit.color ? { ...unit, color } : unit;
    });
}

/** The export's dates at first: the current month (`today` is YYYY-MM-DD). */
export function currentMonthRange(today: string) {
  const [year, month] = today.split('-').map(Number);
  const last = new Date(Date.UTC(year, month, 0)).getUTCDate();
  const pad = (n: number) => String(n).padStart(2, '0');
  return { from: `${year}-${pad(month)}-01`, to: `${year}-${pad(month)}-${pad(last)}` };
}

/**
 * The settings tab of import, export and backups. In the SharePoint version an editor has it too,
 * with the Excel part only, under its own name; in the server version it is an administrator's.
 */
export function transferTab(role: string, fileOnly: boolean): { shown: boolean; label: string; excelOnly: boolean } {
  if (role === ADMIN) return { shown: true, label: 'ייבוא וגיבוי', excelOnly: false };
  return fileOnly ? { shown: true, label: 'ייבוא וייצוא לאקסל', excelOnly: true } : { shown: false, label: 'ייבוא וגיבוי', excelOnly: false };
}

/**
 * The header button that opens the settings. In the SharePoint version it is "הגדרות" for everyone
 * (an editor has the Excel tool there too); the server version keeps its editors' names.
 */
export function settingsButtonLabel(isAdmin: boolean, managesPlaces: boolean, fileOnly: boolean) {
  if (isAdmin || fileOnly) return 'הגדרות';
  return managesPlaces ? 'ניהול מסגרות ומיקומים' : 'ניהול מסגרות';
}
