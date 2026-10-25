const FALLBACK = '#6e7781';

export function safeColor(color: string | undefined) {
  return color && /^#[0-9a-f]{6}$/i.test(color) ? color : FALLBACK;
}

/** Black or white, whichever is readable on the given background. */
export function textColorOn(background: string) {
  const [r, g, b] = [1, 3, 5].map((i) => parseInt(background.slice(i, i + 2), 16) / 255);
  const linear = (c: number) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
  const luminance = 0.2126 * linear(r) + 0.7152 * linear(g) + 0.0722 * linear(b);
  // 0.2 is about where dark and white text read equally well; above it dark text reads better
  // (with 0.4, the light shades of the fixed colours got white text that could hardly be read).
  return luminance > 0.2 ? '#1f2328' : '#ffffff';
}
