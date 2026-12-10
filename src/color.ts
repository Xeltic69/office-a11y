/** Colour helpers: WCAG 2.2 relative luminance and contrast ratio (SC 1.4.3 definitions). */

export type Rgb = readonly [number, number, number];

export function parseHex(value: string | undefined): Rgb | undefined {
  if (!value) return undefined;
  const m = /^#?([0-9a-fA-F]{6})$/.exec(value.trim());
  if (!m) return undefined;
  const h = m[1] as string;
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}

function channel(c8: number): number {
  const c = c8 / 255;
  return c <= 0.04045 ? c / 12.92 : Math.pow((c + 0.055) / 1.055, 2.4);
}

/** Relative luminance as defined by WCAG 2.2. */
export function relativeLuminance(rgb: Rgb): number {
  return 0.2126 * channel(rgb[0]) + 0.7152 * channel(rgb[1]) + 0.0722 * channel(rgb[2]);
}

export function contrastRatio(a: Rgb, b: Rgb): number {
  const la = relativeLuminance(a);
  const lb = relativeLuminance(b);
  const hi = Math.max(la, lb);
  const lo = Math.min(la, lb);
  return (hi + 0.05) / (lo + 0.05);
}

/**
 * Required ratio for SC 1.4.3: 3:1 for large text (at least 18 pt, or at least 14 pt bold),
 * otherwise 4.5:1. `sizePt` undefined means unknown, which is treated as normal-size text.
 */
export function requiredRatio(sizePt: number | undefined, bold: boolean): number {
  if (sizePt !== undefined && (sizePt >= 18 || (bold && sizePt >= 14))) return 3;
  return 4.5;
}

export function toHex(rgb: Rgb): string {
  return rgb
    .map((v) => v.toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
}

function rgbToHsl(rgb: Rgb): [number, number, number] {
  const r = rgb[0] / 255;
  const g = rgb[1] / 255;
  const b = rgb[2] / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
  else if (max === g) h = (b - r) / d + 2;
  else h = (r - g) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): Rgb {
  if (s === 0) {
    const v = Math.round(l * 255);
    return [v, v, v];
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const f = (t0: number): number => {
    let t = t0;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [Math.round(f(h + 1 / 3) * 255), Math.round(f(h) * 255), Math.round(f(h - 1 / 3) * 255)];
}

/** Apply the DrawingML luminance modifiers lumMod / lumOff (values in 1/1000 percent). */
export function applyLuminance(
  rgb: Rgb,
  lumMod: number | undefined,
  lumOff: number | undefined,
): Rgb {
  const [h, s, l0] = rgbToHsl(rgb);
  let l = l0;
  if (lumMod !== undefined) l *= lumMod / 100000;
  if (lumOff !== undefined) l += lumOff / 100000;
  l = Math.min(1, Math.max(0, l));
  return hslToRgb(h, s, l);
}

/** Word highlight colour names (ST_HighlightColor) with their RGB values. */
export const HIGHLIGHT_COLORS: Readonly<Record<string, Rgb>> = {
  black: [0, 0, 0],
  blue: [0, 0, 255],
  cyan: [0, 255, 255],
  green: [0, 255, 0],
  magenta: [255, 0, 255],
  red: [255, 0, 0],
  yellow: [255, 255, 0],
  white: [255, 255, 255],
  darkBlue: [0, 0, 128],
  darkCyan: [0, 128, 128],
  darkGreen: [0, 128, 0],
  darkMagenta: [128, 0, 128],
  darkRed: [128, 0, 0],
  darkYellow: [128, 128, 0],
  darkGray: [128, 128, 128],
  lightGray: [192, 192, 192],
};
