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

/** Each icon as shown, once worked out (by the icon as saved). */
const done = new Map<string, string>();
const working = new Map<string, Promise<string>>();

/** The icon as shown, when it is already worked out; undefined until then. */
export function trimmedNow(src: string): string | undefined {
  return done.get(src);
}

/**
 * The icon without its transparent edges. An icon without such edges, or any failure on the way
 * (a picture that cannot be read or drawn), gives back the icon unchanged.
 */
export function trimIcon(src: string): Promise<string> {
  const known = done.get(src);
  if (known !== undefined) return Promise.resolve(known);
  let pending = working.get(src);
  if (!pending) {
    pending = trim(src)
      .catch(() => src)
      .then((result) => {
        done.set(src, result);
        working.delete(src);
        return result;
      });
    working.set(src, pending);
  }
  return pending;
}

async function trim(src: string): Promise<string> {
  const image = new Image();
  image.src = src;
  await image.decode();
  const width = image.naturalWidth;
  const height = image.naturalHeight;
  if (!width || !height) return src;
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d');
  if (!context) return src;
  context.drawImage(image, 0, 0);
  const pixels = context.getImageData(0, 0, width, height).data;
  const bounds = opaqueBounds(pixels, width, height);
  if (!needsTrim(bounds, width, height)) return src;
  const cut = document.createElement('canvas');
  cut.width = bounds.width;
  cut.height = bounds.height;
  const cutContext = cut.getContext('2d');
  if (!cutContext) return src;
  cutContext.drawImage(canvas, bounds.x, bounds.y, bounds.width, bounds.height, 0, 0, bounds.width, bounds.height);
  return cut.toDataURL('image/png');
}
