// The icons of units and layers are drawn without their transparent edges, so the picture itself -
// not its empty margin - is what sits in the middle of its place (a bar's white circle, the legend,
// the list). Done only when the icon is shown, in the page's memory: the saved icon is unchanged.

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
 * How much of a white circle an icon may fill, as a share of the circle (0.5-1): the picture is drawn
 * so that its farthest visible pixel stays inside the circle. A round icon may fill it all (1); a
 * full square only about 0.71 of it, or its corners would stick out. `bounds` is the opaque part
 * (opaqueBounds); nearly invisible pixels (a soft edge) do not count.
 */
export function circleFit(rgba: ArrayLike<number>, width: number, bounds: Bounds): number {
  const cx = bounds.x + bounds.width / 2;
  const cy = bounds.y + bounds.height / 2;
  let far = 0;
  for (let y = bounds.y; y < bounds.y + bounds.height; y += 1) {
    for (let x = bounds.x; x < bounds.x + bounds.width; x += 1) {
      if (rgba[(y * width + x) * 4 + 3] < 32) continue;
      const dx = Math.max(Math.abs(x - cx), Math.abs(x + 1 - cx));
      const dy = Math.max(Math.abs(y - cy), Math.abs(y + 1 - cy));
      far = Math.max(far, dx * dx + dy * dy);
    }
  }
  if (!far) return 1;
  return Math.min(1, Math.max(0.5, Math.max(bounds.width, bounds.height) / 2 / Math.sqrt(far)));
}

/** An icon as shown: its picture without transparent edges, and how much of a circle it may fill. */
export interface Trimmed {
  src: string;
  fit: number;
}

/** Each icon as shown, once worked out (by the icon as saved). */
const done = new Map<string, Trimmed>();
const working = new Map<string, Promise<Trimmed>>();

/** The icon as shown, when it is already worked out; undefined until then. */
export function trimmedNow(src: string): Trimmed | undefined {
  return done.get(src);
}

/**
 * The icon without its transparent edges. An icon without such edges, or any failure on the way
 * (a picture that cannot be read or drawn), gives back the icon unchanged.
 */
export function trimIcon(src: string): Promise<Trimmed> {
  const known = done.get(src);
  if (known !== undefined) return Promise.resolve(known);
  let pending = working.get(src);
  if (!pending) {
    pending = trim(src)
      .catch((): Trimmed => ({ src, fit: SAFE_FIT }))
      .then((result) => {
        done.set(src, result);
        working.delete(src);
        return result;
      });
    working.set(src, pending);
  }
  return pending;
}

/** The share of a circle that any picture fits in (a full square's): used until it is worked out. */
export const SAFE_FIT = Math.SQRT1_2;

async function trim(src: string): Promise<Trimmed> {
  const image = new Image();
  image.src = src;
  await image.decode();
  const width = image.naturalWidth;
  const height = image.naturalHeight;
  const unchanged = { src, fit: SAFE_FIT };
  if (!width || !height) return unchanged;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) return unchanged;
  context.drawImage(image, 0, 0);
  const pixels = context.getImageData(0, 0, width, height).data;
  const bounds = opaqueBounds(pixels, width, height);
  if (!bounds) return unchanged;
  const fit = circleFit(pixels, width, bounds);
  if (!needsTrim(bounds, width, height)) return { src, fit };
  const cut = document.createElement('canvas');
  cut.width = bounds.width;
  cut.height = bounds.height;
  const cutContext = cut.getContext('2d');
  if (!cutContext) return { src, fit };
  cutContext.drawImage(canvas, bounds.x, bounds.y, bounds.width, bounds.height, 0, 0, bounds.width, bounds.height);
  return { src: cut.toDataURL('image/png'), fit };
}
