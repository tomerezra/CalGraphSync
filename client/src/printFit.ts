// The month on paper fits one landscape page (SharePoint version): every event is printed (no
// "+N נוספים"), and a month that would run over the page is scaled down until it fits.
//
// How: the print layout cannot be measured while printing (changes made then are not printed), so it
// is measured just before, in `beforeprint`. For that moment the page is laid out as on paper: the
// site's `@media print` rules are copied into a stylesheet that applies on screen too, the text size
// is the one of a page (a page is narrower than the wide-screen sizes), and the site is as wide as the
// page's printable area divided by the scale. The calendar is laid out unscaled at that width (it
// measures itself to place its events), then the whole printed content (the header, the month and
// what its colours stand for) is measured with CSS `zoom` at the scale. While it is taller than the
// page, the scale is lowered and all is done again. The page's own print rule then applies the same
// `zoom` (styles.css), so the month still fills the page's width.
// Limits: the measurement is Chrome's screen layout with the print rules - a few pixels may differ
// from the printed page, hence a 2% safety margin; there is no minimum size, so a very busy month
// gets very small letters; the search stops after 10 rounds (each lays the calendar out once).
import { A4_MM, PAGE_MARGIN_MM } from './printHeader.ts';

/** CSS pixels in a millimetre. */
export const PX_PER_MM = 96 / 25.4;

/** The printable area of a landscape A4 page, in mm: 277 x 190. */
export const LANDSCAPE_AREA_MM = {
  width: A4_MM.long - 2 * PAGE_MARGIN_MM.side,
  height: A4_MM.short - PAGE_MARGIN_MM.top - PAGE_MARGIN_MM.bottom,
};

/** The part of the page the content may use, so rounding never pushes a line to a second page. */
export const FIT_SAFETY = 0.98;

/** The room the content may take on the page, in CSS pixels (less the safety margin). */
export const ROOM_PX = LANDSCAPE_AREA_MM.height * PX_PER_MM * FIT_SAFETY;

/**
 * The scale the month is printed at. `heightAt(scale)` lays the content out for that scale and
 * returns its height on paper (after scaling). Starting at 1 (no change), the scale is lowered in
 * proportion to the overflow until the content fits; the height does not shrink exactly in
 * proportion (a 1px line stays 1px), hence the rounds. Rounded down to 0.001. After the last round
 * the last scale is kept (laid out, and fitting unless a month is extreme beyond those rounds).
 */
export function findScale(heightAt: (scale: number) => number, roomPx = ROOM_PX, rounds = 10): number {
  let scale = 1;
  for (let round = 0; round < rounds; round++) {
    const height = heightAt(scale);
    if (!(height > roomPx)) return scale;
    scale = Math.max(0.001, Math.min(scale - 0.001, Math.floor(((scale * roomPx) / height) * 1000) / 1000));
  }
  heightAt(scale);
  return scale;
}

interface RuleLike {
  cssText: string;
  media?: { mediaText: string };
  cssRules?: Iterable<RuleLike>;
}

/** The text of every rule inside `@media print` of these stylesheets, to apply on screen. */
export function printRulesText(sheets: Iterable<{ cssRules: Iterable<RuleLike> }>): string {
  const texts: string[] = [];
  for (const sheet of sheets) {
    let rules: Iterable<RuleLike>;
    try {
      rules = sheet.cssRules;
    } catch {
      continue; // a stylesheet of another site cannot be read
    }
    for (const rule of rules) {
      if (rule.media && rule.cssRules && rule.media.mediaText.trim() === 'print') {
        for (const inner of rule.cssRules) texts.push(inner.cssText);
      }
    }
  }
  return texts.join('\n');
}

/** The class and variable on the site's root element while the month is fitted (see styles.css). */
export const FITTING_CLASS = 'print-fitting';
export const SCALE_VARIABLE = '--print-scale';
const MEASURE_ZOOM = '--print-fit-zoom';

/**
 * Just before printing the month: finds the scale at which `app` (all that is printed) fits the
 * page, using `relayout` to lay the month out again after each change of width. Leaves the scale on
 * `app` for the print; `unfitMonth` takes it away after.
 */
export function fitMonth(app: HTMLElement, relayout: () => void): number {
  const emulate = document.createElement('style');
  emulate.textContent = [
    printRulesText(document.styleSheets as unknown as Iterable<{ cssRules: Iterable<RuleLike> }>),
    // The normal text size, and the whole-pixel mark sizes that go with it (styles.css, :root).
    ':root { --text-scale: 1 !important; --mark: 15px !important; --mark-draw: 11px !important; --mark-dot: 9px !important; --mark-icon: 11px !important; }',
    // As wide as the page's printable area, and scaled only once the month is laid out (below).
    `.app.${FITTING_CLASS} { width: calc(${LANDSCAPE_AREA_MM.width}mm / var(${SCALE_VARIABLE}, 1)) !important; zoom: var(${MEASURE_ZOOM}, 1) !important; }`,
  ].join('\n');
  app.classList.add(FITTING_CLASS);
  document.head.appendChild(emulate);
  try {
    return findScale((scale) => {
      app.style.setProperty(SCALE_VARIABLE, String(scale));
      // The calendar measures itself to place its events: laid out unscaled, then measured scaled.
      app.style.removeProperty(MEASURE_ZOOM);
      relayout();
      app.style.setProperty(MEASURE_ZOOM, String(scale));
      return app.getBoundingClientRect().height;
    });
  } finally {
    app.style.removeProperty(MEASURE_ZOOM);
    emulate.remove();
    app.classList.remove(FITTING_CLASS);
  }
}

export function unfitMonth(app: HTMLElement) {
  app.style.removeProperty(SCALE_VARIABLE);
}
