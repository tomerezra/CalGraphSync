// The links of an event (SharePoint version): up to 5, each an http/https address with an optional
// name. Pure logic shared by the form, the details card, the checks on saving (files/rules.ts),
// Excel (one link per line in the cell) and Outlook (.ics).
import type { EventLink } from './types.ts';

export const MAX_LINKS = 5;
export const MAX_LINK_NAME = 100;
export const MAX_LINK_URL = 2000;

export const TOO_MANY_LINKS = `אפשר להוסיף עד ${MAX_LINKS} קישורים למופע`;
// Without "://" (drawn on the wrong side of "http" in a right-to-left line) and without "ב-http"
// (a line may break after the hyphen). The brackets stay on one line (no-break spaces).
export const ONLY_WEB_LINKS = 'אפשר להוסיף רק קישורים לאתרים (http\u00a0או\u00a0https)';
export const BAD_LINK = 'כתובת הקישור אינה תקינה';
export const LINK_WITHOUT_URL = 'לקישור חסרה כתובת';
export const LINK_NAME_TOO_LONG = `שם הקישור ארוך מדי (עד ${MAX_LINK_NAME} תווים)`;
export const LINK_URL_TOO_LONG = `כתובת הקישור ארוכה מדי (עד ${MAX_LINK_URL} תווים)`;

/** The links of an event; an event saved before links existed has none. Each as text, whatever the file holds. */
export const linksOf = (event: { links?: EventLink[] } | null | undefined): EventLink[] =>
  Array.isArray(event?.links)
    ? event!.links.map((link) => ({ url: String(link?.url ?? ''), name: String(link?.name ?? '') }))
    : [];

/** What a link is shown as: its name, or its address when it has none. */
export const linkLabel = (link: EventLink) => link.name || link.url;

/** Why a link cannot be saved, or "" when it can. Only http:// and https:// addresses are taken. */
export function linkProblem(link: EventLink) {
  if (!link.url) return LINK_WITHOUT_URL;
  if (link.name.length > MAX_LINK_NAME) return LINK_NAME_TOO_LONG;
  if (link.url.length > MAX_LINK_URL) return LINK_URL_TOO_LONG;
  if (!/^https?:\/\//i.test(link.url)) return ONLY_WEB_LINKS;
  try {
    const parsed = new URL(link.url);
    if (parsed.protocol !== 'http:' && parsed.protocol !== 'https:') return ONLY_WEB_LINKS;
    if (!parsed.hostname) return BAD_LINK;
  } catch {
    return BAD_LINK;
  }
  return '';
}

/** Why a list of links cannot be saved (the first problem), or "". */
export function linksProblem(links: EventLink[]) {
  if (links.length > MAX_LINKS) return TOO_MANY_LINKS;
  for (const link of links) {
    const problem = linkProblem(link);
    if (problem) return problem;
  }
  return '';
}

/** Whether two lists of links are the same (a missing list is an empty one). */
export function sameLinks(a: EventLink[] | undefined, b: EventLink[] | undefined) {
  const left = a ?? [];
  const right = b ?? [];
  return left.length === right.length && left.every((link, index) => link.url === right[index].url && link.name === right[index].name);
}

/** A link as one line of text: "name | address", or just the address when it has no name. */
export const linkLine = (link: EventLink) => (link.name ? `${link.name} | ${link.url}` : link.url);

/** The links as the text of an Excel cell: one per line. */
export const linksCell = (links: EventLink[] | undefined) => (links ?? []).map(linkLine).join('\n');

/**
 * The links of an Excel cell (see linksCell): one per line, empty lines skipped. A line with "|"
 * is "name | address" (split at the last "|"); without one, it is an address alone.
 */
export function parseLinksCell(cell: string): EventLink[] {
  return cell
    .split(/\r\n|\r|\n/)
    .map((line) => line.trim())
    .filter(Boolean)
    .map((line) => {
      const bar = line.lastIndexOf('|');
      return bar === -1 ? { name: '', url: line } : { name: line.slice(0, bar).trim(), url: line.slice(bar + 1).trim() };
    });
}

/** Links as a request shows them (RequestsDialog): "name | address; ..." - or "—" for none. */
export const linksReadable = (value: unknown) =>
  linksOf({ links: Array.isArray(value) ? (value as EventLink[]) : undefined }).map(linkLine).join('; ') || '—';
