import { useEffect, useState } from 'react';
import { SAFE_FIT, type Trimmed, trimIcon, trimmedNow } from './iconTrim';

// The small picture of a unit or a layer: chosen in its edit dialog (UnitsTab.tsx, LayersTab.tsx),
// and drawn on its events (EventIcon).

const ICON_SIZE = 64;

/** Shrinks a chosen picture to a small square icon, so that it fits inside the data file. */
async function toIcon(file: File): Promise<string> {
  const image = await createImageBitmap(file);
  const canvas = document.createElement('canvas');
  canvas.width = ICON_SIZE;
  canvas.height = ICON_SIZE;
  const scale = Math.min(ICON_SIZE / image.width, ICON_SIZE / image.height);
  const width = image.width * scale;
  const height = image.height * scale;
  canvas.getContext('2d')!.drawImage(image, (ICON_SIZE - width) / 2, (ICON_SIZE - height) / 2, width, height);
  return canvas.toDataURL('image/png');
}

export function IconField({ value, onChange }: { value: string; onChange: (icon: string) => void }) {
  const [error, setError] = useState<string | null>(null);

  async function choose(file: File | undefined) {
    setError(null);
    if (!file) return;
    try {
      onChange(await toIcon(file));
    } catch {
      setError('לא ניתן לקרוא את הקובץ כתמונה');
    }
  }

  return (
    <div className="icon-field">
      <label>
        סמל (תמונה קטנה שתופיע במקרא ועל המופעים)
        <input type="file" accept="image/*" aria-label="סמל" onChange={(e) => choose(e.target.files?.[0])} />
      </label>
      {value && (
        <span className="icon-preview">
          <IconImage className="unit-icon large" src={value} alt="הסמל הנוכחי" />
          <button type="button" onClick={() => onChange('')}>הסרת הסמל</button>
        </span>
      )}
      {error && <p className="error" role="alert">{error}</p>}
    </div>
  );
}

/**
 * The icon to show for `src`: without its transparent edges once that is worked out (iconTrim.ts),
 * the icon as saved until then and whenever it cannot be worked out.
 */
export function useTrimmedIcon(src: string): Trimmed {
  const [, setReady] = useState(0);
  const known = src ? trimmedNow(src) : undefined;
  useEffect(() => {
    if (!src || trimmedNow(src) !== undefined) return;
    let live = true;
    void trimIcon(src).then(() => {
      if (live) setReady((count) => count + 1);
    });
    return () => {
      live = false;
    };
  }, [src]);
  return known ?? { src, fit: SAFE_FIT };
}

/** A unit's or layer's icon, drawn without its transparent edges (the saved icon is unchanged). */
export function IconImage({ src, className, alt = '' }: { src: string; className: string; alt?: string }) {
  const shown = useTrimmedIcon(src);
  // --icon-fit: how much of a month bar's white circle the picture may fill (styles.css, .bar-icon).
  return <img className={className} src={shown.src} alt={alt} style={{ ['--icon-fit' as string]: shown.fit.toFixed(3) }} />;
}

/** The small picture of an event's unit or layer, when it has one. */
export function EventIcon({ src }: { src: string }) {
  return src ? <IconImage className="event-icon" src={src} /> : null;
}
