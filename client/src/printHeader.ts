// The words at the top of a printed page that say what is shown (SharePoint version), so that
// whoever holds the paper knows which filters were on.
import { showStamp } from './dates.ts';
import type { Filters } from './filters.ts';
import { DELETED_LAYER, DELETED_UNIT } from './orphans.ts';

export interface FilterNames {
  /** With their parents, so a hidden group or subtree is named as one. */
  units: Map<string, { name: string; parentId?: string }>;
  categories: Map<string, { name: string }>;
  layers: Map<string, { name: string }>;
}

/** The names of the ids; one that is gone is `gone` (a מסגרת or layer deleted since it was chosen), or its id. */
const named = (map: Map<string, { name: string }>, ids: string[], gone?: string) =>
  ids.map((id) => map.get(id)?.name ?? gone ?? id).join(', ');

/**
 * The hidden מסגרות (SharePoint version): a whole group (a top מסגרת with everything beneath it) as
 * "קבוצה X מוסתרת", a whole subtree lower down as "X והמסגרות שמתחתיה מוסתרות", and in
 * "מסגרות מוסתרות:" a hidden מסגרת with nothing beneath it by name, and one whose own events alone
 * are hidden as "X (עצמה)". An old link's "exact" hid the units' own events only.
 */
function hiddenUnitPhrases(filters: Filters, units: FilterNames['units']): string[] {
  const parents = new Set([...units.values()].map((unit) => unit.parentId ?? ''));
  const groups: string[] = [];
  const subtrees: string[] = [];
  const listed: string[] = [];
  const own = (id: string) => {
    const unit = units.get(id);
    listed.push(!unit ? DELETED_UNIT : parents.has(id) ? `${unit.name} (עצמה)` : unit.name);
  };
  for (const id of filters.hideUnits) {
    const unit = units.get(id);
    if (!unit) listed.push(DELETED_UNIT);
    else if (filters.unitsExact) own(id);
    // A top מסגרת: its parent, if any, is not known (as the tree shows it, see unitTree).
    else if (!units.has(unit.parentId ?? '') || unit.parentId === id) groups.push(`קבוצה ${unit.name} מוסתרת`);
    else if (parents.has(id)) subtrees.push(`${unit.name} והמסגרות שמתחתיה מוסתרות`);
    else listed.push(unit.name);
  }
  for (const id of filters.hideOwn) own(id);
  return [...groups, ...subtrees, ...(listed.length ? [`מסגרות מוסתרות: ${listed.join(', ')}`] : [])];
}

/**
 * One phrase per active filter, in the order of the filter bar; empty when nothing is filtered.
 * `fileOnly` false: the server build, which keeps the old phrases ("מסגרות מוסתרות:" by name, and
 * "בלי המסגרות שמתחת" with "exact") and knows no groups, subtrees or "(עצמה)" rows.
 */
export function describeFilters(filters: Filters, names: FilterNames, fileOnly = true): string[] {
  const phrases: string[] = [];
  if (filters.q) phrases.push(`חיפוש: "${filters.q}"`);
  // Layers always come before מסגרות.
  if (filters.layers.length) phrases.push(`שכבות: ${named(names.layers, filters.layers, DELETED_LAYER)}`);
  if (filters.hideLayers.length) phrases.push(`שכבות מוסתרות: ${named(names.layers, filters.hideLayers, DELETED_LAYER)}`);
  if (filters.units.length) phrases.push(`מסגרות: ${named(names.units, filters.units, DELETED_UNIT)}`);
  if (fileOnly) phrases.push(...hiddenUnitPhrases(filters, names.units));
  else {
    if (filters.hideUnits.length) phrases.push(`מסגרות מוסתרות: ${named(names.units, filters.hideUnits, DELETED_UNIT)}`);
    if ((filters.units.length || filters.hideUnits.length) && filters.unitsExact) phrases.push('בלי המסגרות שמתחת');
  }
  if (filters.categories.length) phrases.push(`קטגוריות: ${named(names.categories, filters.categories)}`);
  if (filters.hideCategories.length) phrases.push(`קטגוריות מוסתרות: ${named(names.categories, filters.hideCategories)}`);
  if (filters.statuses.length) phrases.push(`סטטוסים: ${filters.statuses.join(', ')}`);
  if (filters.hideStatuses.length) phrases.push(`סטטוסים מוסתרים: ${filters.hideStatuses.join(', ')}`);
  // SharePoint version (print is SharePoint only): the two boxes of other מסגרות' events.
  if (filters.local && filters.shared) phrases.push('כולל מופעים מקומיים ומשותפים');
  else if (filters.local) phrases.push('כולל מופעים מקומיים');
  else if (filters.shared) phrases.push('כולל מופעים משותפים');
  // The public ticks of "סיווג", as its window names them.
  const hiddenPublic = [filters.hideSeniors && 'ציבורי בכירים', filters.hidePublic && 'ציבורי רגיל'].filter(Boolean);
  if (hiddenPublic.length) phrases.push(`סיווגים מוסתרים: ${hiddenPublic.join(', ')}`);
  return phrases;
}

/** "סינון: ..." as printed. */
export function filterLine(filters: Filters, names: FilterNames, fileOnly = true) {
  const phrases = describeFilters(filters, names, fileOnly);
  return phrases.length ? phrases.join(' · ') : 'ללא - כל המופעים';
}

/** "22/10/2026 14:05" - when the page was printed, in Israel time. */
export const printedAt = (date: Date) => showStamp(date);

/**
 * How many events a day of the month view shows before "+N נוספים": on screen as many as fit in the
 * day (`true`: the weeks have a fixed height and never grow), all of them on paper.
 */
export const dayMaxEventsFor = (printing: boolean): boolean => !printing;

/**
 * A text as a CSS string literal ("..."), for `content:` of a page margin box: quotes, backslashes
 * and control characters are escaped, so a name can never break out of the string or the rule.
 */
export function cssString(text: string): string {
  const escaped = text.replace(/[\\"\u0000-\u001f\u007f\u2028\u2029]/g, (char) =>
    char === '\\' || char === '"' ? `\\${char}` : `\\${char.charCodeAt(0).toString(16)} `,
  );
  return `"${escaped}"`;
}

/** Right-to-left embedding around Hebrew text in a margin box, so the date, time and name read in order. */
const RTL_START = '\u202b';
const RTL_END = '\u202c';

/** "הודפס ב-22/10/2026 14:05 · ישראל ישראלי" - the line at the foot of the first printed page. */
export const printStamp = (date: Date, fullName?: string) => `הודפס ב-${printedAt(date)}${fullName ? ` · ${fullName}` : ''}`;

/** "CalGraphSync v1.4" - the site's name and version at the foot of the first printed page. */
export const printBrand = (version: string) => `CalGraphSync v${version}`;

/** The dark navy of the site's name on paper. */
export const PRINT_BRAND_COLOR = '#1b2631';

/** An A4 page, in mm. */
export const A4_MM = { long: 297, short: 210 };

/**
 * The margins of a printed page, in mm: too small at the top for the browser's own header; at the
 * bottom wide enough that the line at the foot of the first page is clear of the printer's own
 * unprinted edge (at 10mm "CalGraphSync v1.4" was cut, user's print of 3.11).
 */
export const PAGE_MARGIN_MM = { top: 5, side: 10, bottom: 15 };

/**
 * The page rule of a print (SharePoint version): the paper's size and margins, and on the FIRST
 * page only, the time of printing and who printed (bottom right) and the site's name and version
 * (bottom left). Being in the page's margin, that line can never push the content to another page.
 * The page number (bottom centre, every page) is in styles.css; the month (`pageNumbers: false`)
 * is always one page, so it has none - this rule, added after styles.css, takes it away. The top
 * margin is too small for the browser's own header (date and title), so it is not printed.
 */
export function pageRule(options: {
  orientation: 'portrait' | 'landscape';
  foot: { stamp: string; brand: string } | null;
  pageNumbers: boolean;
}): string {
  const { top, side, bottom } = PAGE_MARGIN_MM;
  const size = `@page { size: A4 ${options.orientation}; margin: ${top}mm ${side}mm ${bottom}mm ${side}mm; }`;
  const page = options.pageNumbers ? size : `${size}\n@page { @bottom-center { content: none; } }`;
  if (!options.foot) return page;
  const box = "font-family: system-ui, -apple-system, 'Segoe UI', Arial, sans-serif; font-size: 8pt;";
  return [
    page,
    '@page :first {',
    `  @bottom-right { content: ${cssString(RTL_START + options.foot.stamp + RTL_END)}; direction: rtl; color: #555; ${box} }`,
    `  @bottom-left { content: ${cssString(options.foot.brand)}; direction: ltr; color: ${PRINT_BRAND_COLOR}; font-weight: 700; ${box} }`,
    '}',
  ].join('\n');
}
