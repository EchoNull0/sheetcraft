// Turning theme and indexed colors into the RGB Excel shows.

import { kid, kids, type XmlElement } from "./xml.js";
import type { Color } from "./styles.js";

/**
 * Theme colors in the order cells refer to them (theme="0" … "11"): light 1, dark 1, light 2,
 * dark 2, accent 1-6, hyperlink, followed hyperlink. The file lists dark before light; Excel's
 * indexes swap each pair. This is the Office 2013-2022 theme, the one that goes with Calibri.
 */
export const OFFICE_THEME = [
  "FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47", "0563C1", "954F72",
];

/** The legacy 64-color palette (indexed="0" … "63"). 64 and 65 are the system text and background colors. */
export const INDEXED = [
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
  "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF",
  "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
  "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF",
  "000080", "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF",
  "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
  "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696",
  "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
];

/** Colors a file defines for itself; missing ones fall back to the defaults above. */
export const palettes = new WeakMap<object, Palette>();

export interface Palette {
  theme?: string[];
  indexed?: string[];
}

const SCHEME = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

/** The 12 theme colors of a theme part (<a:theme>), as RRGGBB, in cell index order. */
export function readThemeColors(theme: XmlElement): string[] | undefined {
  const scheme = kid(kid(theme, "themeElements") ?? theme, "clrScheme");
  if (!scheme) return undefined;
  const out: string[] = [];
  for (const name of SCHEME) {
    const el = kid(scheme, name);
    const c = el && kids(el)[0];
    // sysClr names a Windows color; lastClr is what it was when saved.
    const v = c?.name === "srgbClr" ? c.attrs.val : c?.name === "sysClr" ? c.attrs.lastClr : undefined;
    out.push(v && /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : OFFICE_THEME[out.length]);
  }
  return out;
}

/** <indexedColors> from styles.xml <colors>, as RRGGBB. */
export function readIndexedColors(styles: XmlElement): string[] | undefined {
  const ic = kid(kid(styles, "colors") ?? styles, "indexedColors");
  if (!ic) return undefined;
  return kids(ic, "rgbColor").map((c, i) => {
    const v = c.attrs.rgb ?? "";
    return /^[0-9A-Fa-f]{8}$/.test(v) ? v.slice(2).toUpperCase() : /^[0-9A-Fa-f]{6}$/.test(v) ? v.toUpperCase() : INDEXED[i] ?? "000000";
  });
}

/**
 * The color as ARGB ("FFD9E1F2"), with theme and indexed colors looked up and the tint applied.
 * Undefined for "automatic" and the system colors (indexed 64, 65), which depend on where they are used.
 */
export function resolveColor(c: Color | undefined, p: Palette = {}): string | undefined {
  if (!c) return undefined;
  let rgb: string | undefined;
  if (c.rgb !== undefined && /^[0-9A-Fa-f]{8}$/.test(c.rgb)) rgb = c.rgb.slice(2).toUpperCase();
  else if (c.theme !== undefined) rgb = (p.theme ?? OFFICE_THEME)[c.theme];
  else if (c.indexed !== undefined) rgb = c.indexed < 64 ? (p.indexed?.[c.indexed] ?? INDEXED[c.indexed]) : undefined;
  if (rgb === undefined) return undefined;
  return "FF" + (c.tint ? tint(rgb, c.tint) : rgb);
}

// Tints are applied in integer HLS with a scale of 240, as the Windows color dialog works
// (ColorRGBToHLS, Microsoft KB 29240), keeping the tinted luminance as a whole number. Excel does
// not document its rounding; this reproduces the 44 palette colors in test/color.test.ts exactly.
const HLSMAX = 240;
const RGBMAX = 255;
const div = (a: number, b: number) => Math.trunc(a / b);

function toHls(r: number, g: number, b: number): [number, number, number] {
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  const l = div((max + min) * HLSMAX + RGBMAX, 2 * RGBMAX);
  if (max === min) return [div(HLSMAX * 2, 3), l, 0];
  const s = l <= HLSMAX / 2
    ? div((max - min) * HLSMAX + div(max + min, 2), max + min)
    : div((max - min) * HLSMAX + div(2 * RGBMAX - max - min, 2), 2 * RGBMAX - max - min);
  const d = (c: number) => div((max - c) * div(HLSMAX, 6) + div(max - min, 2), max - min);
  let h = r === max ? d(b) - d(g) : g === max ? div(HLSMAX, 3) + d(r) - d(b) : div(2 * HLSMAX, 3) + d(g) - d(r);
  if (h < 0) h += HLSMAX;
  if (h > HLSMAX) h -= HLSMAX;
  return [h, l, s];
}

function hueToRgb(n1: number, n2: number, h: number): number {
  if (h < 0) h += HLSMAX;
  if (h > HLSMAX) h -= HLSMAX;
  if (h < HLSMAX / 6) return n1 + div((n2 - n1) * h + div(HLSMAX, 12), div(HLSMAX, 6));
  if (h < HLSMAX / 2) return n2;
  if (h < (HLSMAX * 2) / 3) return n1 + div((n2 - n1) * ((HLSMAX * 2) / 3 - h) + div(HLSMAX, 12), div(HLSMAX, 6));
  return n1;
}

function fromHls(h: number, l: number, s: number): [number, number, number] {
  if (s === 0) {
    const v = div(l * RGBMAX + div(HLSMAX, 2), HLSMAX);
    return [v, v, v];
  }
  const m2 = l <= HLSMAX / 2 ? div(l * (HLSMAX + s) + div(HLSMAX, 2), HLSMAX) : l + s - div(l * s + div(HLSMAX, 2), HLSMAX);
  const m1 = 2 * l - m2;
  const ch = (x: number) => Math.min(RGBMAX, Math.max(0, div(hueToRgb(m1, m2, x) * RGBMAX + div(HLSMAX, 2), HLSMAX)));
  return [ch(h + div(HLSMAX, 3)), ch(h), ch(h - div(HLSMAX, 3))];
}

/** Lighten (tint > 0) or darken (tint < 0) an RRGGBB color as Excel does. */
export function tint(rgb: string, t: number): string {
  const n = parseInt(rgb, 16);
  const [h, l, s] = toHls((n >> 16) & 255, (n >> 8) & 255, n & 255);
  // Stored tints approximate round percentages (0.4999847 for 50%); the small allowance keeps the
  // luminance from falling a step short of what the exact percentage gives.
  const lt = Math.trunc((t < 0 ? l * (1 + t) : l * (1 - t) + (HLSMAX - HLSMAX * (1 - t))) + 0.01);
  return fromHls(h, Math.min(HLSMAX, Math.max(0, lt)), s)
    .map((v) => v.toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();
}
