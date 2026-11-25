// The icons of units and layers are drawn without their transparent edges, so the picture itself -
// not its empty margin - is what sits in the middle of its place (the legend, the list, the card).
// On a month bar the icon sits on a white circle (roundIcon): there its white margins and a faint
// shadow around it are cut away too, and the whole picture is fitted inside the circle (fitInCircle).
// Done only when the icon is shown, in the page's memory: the saved icon is unchanged.

/** A rectangle of an image, in its pixels. */
export interface Bounds {
  x: number;
  y: number;
  width: number;
  height: number;
}

/**
 * The smallest rectangle that holds every pixel that is not fully transparent, given the image's
 * RGBA bytes (as canvas getImageData returns them). Null when every pixel is transparent.
 */
export function opaqueBounds(rgba: ArrayLike<number>, width: number, height: number): Bounds | null {
  let top = height;
  let bottom = -1;
  let left = width;
  let right = -1;
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      if (rgba[(y * width + x) * 4 + 3] === 0) continue;
      if (y < top) top = y;
      if (y > bottom) bottom = y;
      if (x < left) left = x;
      if (x > right) right = x;
    }
  }
  if (bottom < 0) return null;
  return { x: left, y: top, width: right - left + 1, height: bottom - top + 1 };
}

/** Whether `bounds` leaves something to cut from an image of this size. */
export function needsTrim(bounds: Bounds | null, width: number, height: number): bounds is Bounds {
  return !!bounds && (bounds.width < width || bounds.height < height);
}

/**
 * A pixel at most this opaque (out of 255, about 31%) is not part of an icon's shape when it sits on
 * the white circle: the faint halo of a soft shadow, or an empty edge. So the icon is centred on its
 * real shape.
 */
export const FAINT_ALPHA = 80;

/** A pixel whose red, green and blue are all at least this (out of 255) counts as white background. */
export const NEAR_WHITE = 240;

/**
 * The share of an icon's outer frame that must be white for its white margins to be cut: only an
 * icon drawn on a white background loses them (a white drawing on a transparent one keeps its shape).
 */
export const WHITE_FRAME_SHARE = 0.5;

/**
 * The rectangle of an icon to show on a white circle, given its RGBA bytes: the icon's shape without
 * its transparent edges and faint shadow (pixels at most FAINT_ALPHA), and - when it was drawn on a
 * white background - without the near-white rows and columns at its edges. Null when nothing is
 * left at all.
 */
export function roundBounds(rgba: ArrayLike<number>, width: number, height: number): Bounds | null {
  const alpha = (x: number, y: number) => rgba[(y * width + x) * 4 + 3];
  const solid = (x: number, y: number) => alpha(x, y) > FAINT_ALPHA;
  const white = (x: number, y: number) => {
    const at = (y * width + x) * 4;
    return solid(x, y) && rgba[at] >= NEAR_WHITE && rgba[at + 1] >= NEAR_WHITE && rgba[at + 2] >= NEAR_WHITE;
  };
  // The shape: what is more than faint. An icon made only of faint pixels keeps all of them.
  const shape = boundsWhere(width, height, solid) ?? opaqueBounds(rgba, width, height);
  if (!shape) return null;
  // Its outer frame: is it mostly white (a picture on a white background)?
  const { x: left, y: top } = shape;
  const right = left + shape.width - 1;
  const bottom = top + shape.height - 1;
  let frame = 0;
  let whites = 0;
  for (let y = top; y <= bottom; y += 1) {
    for (let x = left; x <= right; x += 1) {
      if (y !== top && y !== bottom && x !== left && x !== right) continue;
      frame += 1;
      if (white(x, y)) whites += 1;
    }
  }
  if (whites / frame < WHITE_FRAME_SHARE) return shape;
  // Cut the white (or empty) rows and columns at the edges; should nothing be left, keep the shape.
  const inner = boundsWhere(width, height, (x, y) => x >= left && x <= right && y >= top && y <= bottom && solid(x, y) && !white(x, y));
  return inner ?? shape;
}

/** The smallest rectangle that holds every pixel for which `counts` is true; null when there is none. */
function boundsWhere(width: number, height: number, counts: (x: number, y: number) => boolean): Bounds | null {
  let top = height;
  let bottom = -1;
  let left = width;
  let right = -1;
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      if (!counts(x, y)) continue;
      if (y < top) top = y;
      if (y > bottom) bottom = y;
      if (x < left) left = x;
      if (x > right) right = x;
    }
  }
  if (bottom < 0) return null;
  return { x: left, y: top, width: right - left + 1, height: bottom - top + 1 };
}

/** Width / height between these two counts as square (or nearly) for fitInCircle. */
export const SQUARE_RATIO = { min: 0.8, max: 1.25 };

/**
 * The size of an icon of this width and height inside its circle, as shares of the circle's inner
 * diameter (CSS --fw and --fh, styles.css). A wide icon is as wide as the circle and a tall one as
 * tall, their shape kept, so a wide icon's wings are not cut. A square (or nearly square) icon is
 * fitted wholly inside the circle, corners too: its diagonal is the circle's inner diameter.
 */
export function fitInCircle(width: number, height: number): { fw: number; fh: number } {
  if (!(width > 0 && height > 0)) return { fw: Math.SQRT1_2, fh: Math.SQRT1_2 };
  const ratio = width / height;
  if (ratio >= SQUARE_RATIO.min && ratio <= SQUARE_RATIO.max) {
    const diagonal = Math.hypot(ratio, 1);
    return { fw: ratio / diagonal, fh: 1 / diagonal };
  }
  return ratio > 1 ? { fw: 1, fh: 1 / ratio } : { fw: ratio, fh: 1 };
}

/** An icon as shown on a white circle: the picture, and its size in the circle (fitInCircle). */
export interface RoundIcon {
  src: string;
  fw: number;
  fh: number;
}

/** Works each icon out once (by the icon as saved), and remembers it. */
function memo<T>(work: (src: string) => Promise<T>, fallback: (src: string) => T) {
  const done = new Map<string, T>();
  const working = new Map<string, Promise<T>>();
  return {
    now: (src: string): T | undefined => done.get(src),
    get(src: string): Promise<T> {
      const known = done.get(src);
      if (known !== undefined) return Promise.resolve(known);
      let pending = working.get(src);
      if (!pending) {
        pending = work(src)
          .catch(() => fallback(src))
          .then((result) => {
            done.set(src, result);
            working.delete(src);
            return result;
          });
        working.set(src, pending);
      }
      return pending;
    },
  };
}

const trimmed = memo(
  (src) => cutTo(src, (pixels, width, height) => {
    const bounds = opaqueBounds(pixels, width, height);
    return needsTrim(bounds, width, height) ? bounds : null;
  }).then((cut) => cut?.src ?? src),
  (src) => src,
);

const rounded = memo<RoundIcon>(
  (src) => cutTo(src, roundBounds).then((cut) => (cut ? { src: cut.src, ...fitInCircle(cut.width, cut.height) } : { src, fw: Math.SQRT1_2, fh: Math.SQRT1_2 })),
  (src) => ({ src, fw: Math.SQRT1_2, fh: Math.SQRT1_2 }),
);

/** The icon as shown, when it is already worked out; undefined until then. */
export function trimmedNow(src: string): string | undefined {
  return trimmed.now(src);
}

/**
 * The icon without its transparent edges. An icon without such edges, or any failure on the way
 * (a picture that cannot be read or drawn), gives back the icon unchanged.
 */
export function trimIcon(src: string): Promise<string> {
  return trimmed.get(src);
}

/** The icon as shown on a white circle, when it is already worked out; undefined until then. */
export function roundNow(src: string): RoundIcon | undefined {
  return rounded.now(src);
}

/**
 * The icon as shown on a white circle (roundBounds, fitInCircle). An icon that cannot be read or
 * drawn is shown as saved, wholly inside the circle.
 */
export function roundIcon(src: string): Promise<RoundIcon> {
  return rounded.get(src);
}

/**
 * Draws the icon and cuts it to the rectangle `choose` gives for its pixels. Null when there is
 * nothing to cut (the icon is shown as it is), with the picture's own size.
 */
async function cutTo(
  src: string,
  choose: (pixels: Uint8ClampedArray, width: number, height: number) => Bounds | null,
): Promise<{ src: string; width: number; height: number } | null> {
  const image = new Image();
  image.src = src;
  await image.decode();
  const width = image.naturalWidth;
  const height = image.naturalHeight;
  if (!width || !height) return null;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) return null;
  context.drawImage(image, 0, 0);
  const pixels = context.getImageData(0, 0, width, height).data;
  const bounds = choose(pixels, width, height);
  if (!bounds) return null;
  if (bounds.width === width && bounds.height === height) return { src, width, height };
  const cut = document.createElement('canvas');
  cut.width = bounds.width;
  cut.height = bounds.height;
  const cutContext = cut.getContext('2d');
  if (!cutContext) return null;
  cutContext.drawImage(canvas, bounds.x, bounds.y, bounds.width, bounds.height, 0, 0, bounds.width, bounds.height);
  return { src: cut.toDataURL('image/png'), width: bounds.width, height: bounds.height };
}
