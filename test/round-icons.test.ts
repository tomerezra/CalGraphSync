// Package 4 stage 1 (SharePoint version): the icon of a month bar is shown whole inside its white
// circle (cut of white margins and a faint shadow, fitted by its shape), the browser tab always says
// CalGraphSync, and the user guide window keeps one size on every tab.
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { test } from 'node:test';
import { FAINT_ALPHA, fitInCircle, NEAR_WHITE, opaqueBounds, roundBounds } from '../client/src/iconTrim.ts';

const read = (file: string) => fs.readFileSync(new URL(file, import.meta.url), 'utf8');
const css = read('../client/src/styles.css');
/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string) {
  const escaped = selector.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const match = css.match(new RegExp(`(?:^|\\n)${escaped}\\s*\\{([^}]*)\\}`));
  assert.ok(match, `missing rule ${selector}`);
  return match[1];
}

type Pixel = [number, number, number, number];
/** RGBA bytes of a w x h picture, each pixel from `at(x, y)`. */
function picture(width: number, height: number, at: (x: number, y: number) => Pixel) {
  const bytes = new Uint8ClampedArray(width * height * 4);
  for (let y = 0; y < height; y += 1) for (let x = 0; x < width; x += 1) bytes.set(at(x, y), (y * width + x) * 4);
  return bytes;
}
const CLEAR: Pixel = [0, 0, 0, 0];
const WHITE: Pixel = [255, 255, 255, 255];
const BLUE: Pixel = [20, 60, 200, 255];
const inside = (x: number, y: number, left: number, top: number, width: number, height: number) =>
  x >= left && x < left + width && y >= top && y < top + height;

test('round icon: transparent margins are cut, as before', () => {
  const off = picture(64, 64, (x, y) => (inside(x, y, 4, 6, 30, 30) ? BLUE : CLEAR));
  assert.deepEqual(roundBounds(off, 64, 64), { x: 4, y: 6, width: 30, height: 30 });
  assert.equal(roundBounds(picture(4, 4, () => CLEAR), 4, 4), null);
});

test('round icon: the white margins of a picture on a white background are cut', () => {
  // A photo-like icon: a white square (as the icon chooser leaves it, on transparent) with a blue
  // drawing that does not touch its edges.
  const onWhite = picture(64, 64, (x, y) =>
    inside(x, y, 20, 24, 10, 6) ? BLUE : inside(x, y, 8, 8, 48, 48) ? WHITE : CLEAR,
  );
  assert.deepEqual(roundBounds(onWhite, 64, 64), { x: 20, y: 24, width: 10, height: 6 });
  // Nearly white (JPEG-like noise, all channels at least NEAR_WHITE) is background too.
  const nearly: Pixel = [NEAR_WHITE, 250, 245, 255];
  const noisy = picture(20, 20, (x, y) => (inside(x, y, 5, 5, 4, 8) ? BLUE : nearly));
  assert.deepEqual(roundBounds(noisy, 20, 20), { x: 5, y: 5, width: 4, height: 8 });
  // Light grey below NEAR_WHITE is part of the picture.
  const grey: Pixel = [NEAR_WHITE - 1, 255, 255, 255];
  const framed = picture(20, 20, (x, y) => (inside(x, y, 5, 5, 4, 8) ? BLUE : inside(x, y, 2, 2, 16, 16) ? grey : WHITE));
  assert.deepEqual(roundBounds(framed, 20, 20), { x: 2, y: 2, width: 16, height: 16 });
  // White inside the drawing stays (only the edges are cut).
  const ring = picture(20, 20, (x, y) => (inside(x, y, 6, 6, 8, 8) ? (inside(x, y, 8, 8, 4, 4) ? WHITE : BLUE) : WHITE));
  assert.deepEqual(roundBounds(ring, 20, 20), { x: 6, y: 6, width: 8, height: 8 });
});

test('round icon: a white drawing on a transparent background keeps its shape', () => {
  // A white star-like drawing: its frame is mostly transparent, so the white is the picture.
  const star = picture(20, 20, (x, y) => (inside(x, y, 9, 3, 2, 14) || inside(x, y, 3, 9, 14, 2) ? WHITE : CLEAR));
  assert.deepEqual(roundBounds(star, 20, 20), { x: 3, y: 3, width: 14, height: 14 });
  // A picture that is all white is shown whole, not cut to nothing.
  const blank = picture(10, 6, () => WHITE);
  assert.deepEqual(roundBounds(blank, 10, 6), { x: 0, y: 0, width: 10, height: 6 });
});

test('round icon: a faint shadow is not part of the shape, so the icon is centred on what is drawn', () => {
  const shadow: Pixel = [0, 0, 0, FAINT_ALPHA];
  // A blue square with a soft shadow below and to the right of it.
  const shaded = picture(40, 40, (x, y) => (inside(x, y, 10, 10, 16, 16) ? BLUE : inside(x, y, 10, 10, 24, 24) ? shadow : CLEAR));
  assert.deepEqual(roundBounds(shaded, 40, 40), { x: 10, y: 10, width: 16, height: 16 });
  // The plain trim (legend, list, card) keeps counting every visible pixel.
  assert.deepEqual(opaqueBounds(shaded, 40, 40), { x: 10, y: 10, width: 24, height: 24 });
  // A pixel a little more opaque than FAINT_ALPHA counts.
  const firmer: Pixel = [0, 0, 0, FAINT_ALPHA + 1];
  const firm = picture(40, 40, (x, y) => (inside(x, y, 10, 10, 16, 16) ? BLUE : inside(x, y, 10, 10, 24, 24) ? firmer : CLEAR));
  assert.deepEqual(roundBounds(firm, 40, 40), { x: 10, y: 10, width: 24, height: 24 });
  // An icon made of faint pixels only is shown whole.
  const ghost = picture(10, 10, (x, y) => (inside(x, y, 2, 3, 5, 4) ? shadow : CLEAR));
  assert.deepEqual(roundBounds(ghost, 10, 10), { x: 2, y: 3, width: 5, height: 4 });
});

test('round icon: the size in the circle', () => {
  const near = (actual: { fw: number; fh: number }, fw: number, fh: number) => {
    assert.ok(Math.abs(actual.fw - fw) < 1e-9 && Math.abs(actual.fh - fh) < 1e-9, JSON.stringify(actual));
  };
  // A square: its diagonal is the circle's inner diameter, so the corners are not cut (side d/√2).
  near(fitInCircle(30, 30), Math.SQRT1_2, Math.SQRT1_2);
  // Nearly square (up to 1.25 either way): wholly inside too, shape kept.
  const almost = fitInCircle(50, 40);
  near(almost, 1.25 / Math.hypot(1.25, 1), 1 / Math.hypot(1.25, 1));
  assert.ok(Math.abs(Math.hypot(almost.fw, almost.fh) - 1) < 1e-9);
  near(fitInCircle(40, 50), 0.8 / Math.hypot(0.8, 1), 1 / Math.hypot(0.8, 1));
  // Wide: as wide as the circle, its height in proportion (the wings are not cut).
  near(fitInCircle(60, 20), 1, 1 / 3);
  // Tall: as tall as the circle.
  near(fitInCircle(10, 40), 0.25, 1);
  // Unknown size: wholly inside, as a square.
  near(fitInCircle(0, 0), Math.SQRT1_2, Math.SQRT1_2);
});

test('round icon: drawn by the month bars only, sized by --fw and --fh, not cut round', () => {
  const month = read('../client/src/MonthCalendar.tsx');
  assert.equal(month.match(/<RoundEventIcon\b/g)?.length, 1);
  const field = read('../client/src/IconField.tsx');
  const round = field.slice(field.indexOf('export function RoundEventIcon'));
  assert.match(round, /roundIcon\(src\)/);
  assert.match(round, /\['--fw' as string\]: fw\.toFixed\(3\), \['--fh' as string\]: fh\.toFixed\(3\)/);
  // The other icons (legend, list, card, holiday names) keep the plain trim.
  assert.match(field, /export function EventIcon[\s\S]*<IconImage className="event-icon" src=\{src\} \/>/);
  const circle = rule('.fc .bar-icon');
  assert.match(circle, /overflow:\s*hidden/);
  assert.match(circle, /border-radius:\s*50%/);
  assert.match(circle, /background:\s*#fff/);
});

test('the browser tab always says CalGraphSync, whatever the site is called', () => {
  assert.match(read('../client/index.html'), /<title>CalGraphSync<\/title>/);
  // No code sets the tab's title (the administrator's name is for the header and the print).
  for (const file of fs.readdirSync(new URL('../client/src/', import.meta.url), { recursive: true }) as string[]) {
    if (!/\.tsx?$/.test(file)) continue;
    assert.doesNotMatch(read(`../client/src/${file}`), /document\.title\s*=/, file);
  }
  const app = read('../client/src/App.tsx');
  assert.match(app, /<div className="print-site">\{siteName\}<\/div>/);
  assert.match(app, /siteName=\{siteName\}/);
  // The SharePoint build keeps the page's own title.
  assert.doesNotMatch(read('../scripts/buildSharePoint.js'), /<title/);
  const display = read('../client/src/DisplayTab.tsx').replace(/\s+/g, ' ');
  assert.doesNotMatch(display, /ובלשונית של הדפדפן\./);
});

test('the user guide window: 1100px wide, 85% of the window high, the same on every tab; only the text scrolls', () => {
  const window = rule('.modal:has(.help)');
  assert.match(window, /width:\s*min\(1100px, calc\(100vw - 32px\)\)/);
  assert.match(window, /height:\s*85vh/);
  assert.match(window, /max-height:\s*85vh/);
  const article = rule('.modal:has(.help) article');
  assert.match(article, /display:\s*flex/);
  assert.match(article, /flex-direction:\s*column/);
  assert.match(article, /height:\s*100%/);
  assert.match(article, /box-sizing:\s*border-box/);
  const help = rule('.help');
  assert.match(help, /flex:\s*1/);
  assert.match(help, /min-height:\s*0/);
  const body = rule('.help-body');
  assert.match(body, /flex:\s*1/);
  assert.match(body, /min-height:\s*0/);
  assert.match(body, /overflow-y:\s*auto/);
  assert.doesNotMatch(body, /max-height/);
  // The logo, the tabs and the version line stay outside the scrolling part.
  const dialog = read('../client/src/HelpDialog.tsx');
  assert.match(dialog, /<div className="help-logo">[\s\S]*<nav className="tabs"[\s\S]*<div className="help-body" role="tabpanel">\{current\.body\}<\/div>\s*<p className="help-version">/);
});
