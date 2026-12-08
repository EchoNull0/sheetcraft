// Cell styles: fonts, fills, borders, alignment, protection.
// Style objects read from a file are frozen and may be shared between cells;
// to change one, assign a new object: cell.style = { ...cell.style, font: { ...cell.style?.font, bold: true } }.

import { escapeAttr, kid, kids, type XmlElement } from "./xml.js";

/** A color: rgb is ARGB hex ("FFFF0000"), or a theme color with optional tint, or a legacy indexed color. */
export interface Color {
  rgb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
  auto?: boolean;
}

export type UnderlineStyle = "single" | "double" | "singleAccounting" | "doubleAccounting";

export interface Font {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: UnderlineStyle;
  strike?: boolean;
  color?: Color;
  vertAlign?: "superscript" | "subscript" | "baseline";
  family?: number;
  scheme?: "major" | "minor" | "none";
  charset?: number;
}

export type PatternType =
  | "none" | "solid" | "mediumGray" | "darkGray" | "lightGray" | "darkHorizontal" | "darkVertical"
  | "darkDown" | "darkUp" | "darkGrid" | "darkTrellis" | "lightHorizontal" | "lightVertical"
  | "lightDown" | "lightUp" | "lightGrid" | "lightTrellis" | "gray125" | "gray0625";

export interface PatternFill {
  type: "pattern";
  pattern: PatternType;
  fgColor?: Color;
  bgColor?: Color;
}

export interface GradientStop {
  position: number;
  color: Color;
}

export interface GradientFill {
  type: "gradient";
  gradient: "linear" | "path";
  degree?: number;
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  stops: GradientStop[];
}

export type Fill = PatternFill | GradientFill;

export type BorderLineStyle =
  | "thin" | "medium" | "thick" | "dashed" | "dotted" | "double" | "hair" | "mediumDashed"
  | "dashDot" | "mediumDashDot" | "dashDotDot" | "mediumDashDotDot" | "slantDashDot";

export interface BorderSide {
  style: BorderLineStyle;
  color?: Color;
}

export interface Border {
  left?: BorderSide;
  right?: BorderSide;
  top?: BorderSide;
  bottom?: BorderSide;
  diagonal?: BorderSide;
  diagonalUp?: boolean;
  diagonalDown?: boolean;
}

export interface Alignment {
  horizontal?: "general" | "left" | "center" | "right" | "fill" | "justify" | "centerContinuous" | "distributed";
  vertical?: "top" | "center" | "bottom" | "justify" | "distributed";
  wrapText?: boolean;
  shrinkToFit?: boolean;
  indent?: number;
  /** 0-90 counter-clockwise, 91-180 clockwise (as 90 + degrees), 255 for vertical text. */
  textRotation?: number;
  readingOrder?: number;
}

export interface Protection {
  locked?: boolean;
  hidden?: boolean;
}

export interface Style {
  font?: Font;
  fill?: Fill;
  border?: Border;
  alignment?: Alignment;
  protection?: Protection;
}

/**
 * A named cell style ("Good", "Heading 1", "Currency", or one the user made), as listed in
 * Excel's Cell Styles gallery. Normal is not listed here: it is the workbook's default.
 */
export interface NamedStyle {
  name: string;
  style?: Style;
  /** Number format code; undefined means General. */
  numFmt?: string;
  /** Set for Excel's built-in styles (Good = 26, Heading 1 = 16, …); undefined for custom ones. */
  builtinId?: number;
  /** For the built-in RowLevel_n / ColLevel_n styles (builtinId 1 and 2): n - 1. */
  level?: number;
  /** A built-in style the user changed. */
  customBuiltin?: boolean;
  /** Not shown in the gallery. */
  hidden?: boolean;
}

// ---------- reading ----------

const bool = (v: string | undefined) => (v === undefined ? undefined : v === "1" || v === "true");
const num = (v: string | undefined) => (v === undefined ? undefined : Number(v));

export function readColor(el: XmlElement | undefined): Color | undefined {
  if (!el) return undefined;
  const c: Color = {};
  if (el.attrs.rgb !== undefined) c.rgb = el.attrs.rgb.toUpperCase();
  if (el.attrs.theme !== undefined) c.theme = Number(el.attrs.theme);
  if (el.attrs.tint !== undefined && Number(el.attrs.tint) !== 0) c.tint = Number(el.attrs.tint);
  if (el.attrs.indexed !== undefined) c.indexed = Number(el.attrs.indexed);
  if (bool(el.attrs.auto)) c.auto = true;
  return Object.keys(c).length ? c : undefined;
}

/** Boolean font properties: <b/> means true, <b val="0"/> means false. */
const flag = (el: XmlElement | undefined) => (el ? el.attrs.val === undefined || bool(el.attrs.val) : undefined);

export function readFont(el: XmlElement): Font {
  const f: Font = {};
  const v = (name: string) => kid(el, name)?.attrs.val;
  // <rFont> in rich-text run properties, <name> in styles.xml
  const name = v("name") ?? v("rFont");
  if (name !== undefined) f.name = name;
  if (v("sz") !== undefined) f.size = Number(v("sz"));
  if (flag(kid(el, "b"))) f.bold = true;
  if (flag(kid(el, "i"))) f.italic = true;
  if (flag(kid(el, "strike"))) f.strike = true;
  const u = kid(el, "u");
  if (u && u.attrs.val !== "none") f.underline = (u.attrs.val ?? "single") as UnderlineStyle;
  const color = readColor(kid(el, "color"));
  if (color) f.color = color;
  if (v("vertAlign") !== undefined) f.vertAlign = v("vertAlign") as Font["vertAlign"];
  if (v("family") !== undefined) f.family = Number(v("family"));
  if (v("scheme") !== undefined) f.scheme = v("scheme") as Font["scheme"];
  if (v("charset") !== undefined) f.charset = Number(v("charset"));
  return f;
}

export function readFill(el: XmlElement): Fill | undefined {
  const p = kid(el, "patternFill");
  if (p) {
    const f: PatternFill = { type: "pattern", pattern: (p.attrs.patternType ?? "none") as PatternType };
    const fg = readColor(kid(p, "fgColor"));
    const bg = readColor(kid(p, "bgColor"));
    if (fg) f.fgColor = fg;
    if (bg) f.bgColor = bg;
    return f;
  }
  const g = kid(el, "gradientFill");
  if (g) {
    const f: GradientFill = {
      type: "gradient",
      gradient: g.attrs.type === "path" ? "path" : "linear",
      stops: kids(g, "stop").map((s) => ({ position: Number(s.attrs.position), color: readColor(kid(s, "color")) ?? {} })),
    };
    for (const k of ["degree", "left", "right", "top", "bottom"] as const) if (g.attrs[k] !== undefined) f[k] = Number(g.attrs[k]);
    return f;
  }
  return undefined;
}

export function readBorder(el: XmlElement): Border {
  const b: Border = {};
  for (const side of ["left", "right", "top", "bottom", "diagonal"] as const) {
    // "start"/"end" are the bidi-aware names some writers use for left/right
    const s = kid(el, side) ?? (side === "left" ? kid(el, "start") : side === "right" ? kid(el, "end") : undefined);
    if (s?.attrs.style && s.attrs.style !== "none") {
      const bs: BorderSide = { style: s.attrs.style as BorderLineStyle };
      const c = readColor(kid(s, "color"));
      if (c) bs.color = c;
      b[side] = bs;
    }
  }
  if (bool(el.attrs.diagonalUp)) b.diagonalUp = true;
  if (bool(el.attrs.diagonalDown)) b.diagonalDown = true;
  return b;
}

export function readAlignment(el: XmlElement | undefined): Alignment | undefined {
  if (!el) return undefined;
  const a: Alignment = {};
  if (el.attrs.horizontal) a.horizontal = el.attrs.horizontal as Alignment["horizontal"];
  if (el.attrs.vertical) a.vertical = el.attrs.vertical as Alignment["vertical"];
  if (bool(el.attrs.wrapText)) a.wrapText = true;
  if (bool(el.attrs.shrinkToFit)) a.shrinkToFit = true;
  if (num(el.attrs.indent)) a.indent = num(el.attrs.indent);
  if (num(el.attrs.textRotation)) a.textRotation = num(el.attrs.textRotation);
  if (num(el.attrs.readingOrder)) a.readingOrder = num(el.attrs.readingOrder);
  return Object.keys(a).length ? a : undefined;
}

export function readProtection(el: XmlElement | undefined): Protection | undefined {
  if (!el) return undefined;
  const p: Protection = {};
  if (el.attrs.locked !== undefined) p.locked = bool(el.attrs.locked);
  if (el.attrs.hidden !== undefined) p.hidden = bool(el.attrs.hidden);
  return Object.keys(p).length ? p : undefined;
}

export function deepFreeze<T>(o: T): T {
  if (o && typeof o === "object" && !Object.isFrozen(o)) {
    Object.freeze(o);
    for (const v of Object.values(o)) deepFreeze(v);
  }
  return o;
}

/** Parsed styles.xml: per cellXfs index, the style and number format code. */
export interface StyleSheet {
  xfStyle: (Style | undefined)[];
  xfFmt: (string | undefined)[];
  xfFmtId: number[];
  /** Per cellXfs index, the name of the cell style it is based on; undefined for Normal. */
  xfStyleName: (string | undefined)[];
  /** Font 0, the workbook's default font. */
  defaultFont?: Font;
  namedStyles: NamedStyle[];
}

export function readStyleSheet(st: XmlElement, builtin: Record<number, string>): StyleSheet {
  const custom = new Map<number, string>();
  const nf = kid(st, "numFmts");
  if (nf) for (const f of kids(nf, "numFmt")) custom.set(Number(f.attrs.numFmtId), f.attrs.formatCode);
  const fonts = kids(kid(st, "fonts") ?? st, "font").map(readFont);
  const fills = kids(kid(st, "fills") ?? st, "fill").map(readFill);
  const borders = kids(kid(st, "borders") ?? st, "border").map(readBorder);
  const out: StyleSheet = { xfStyle: [], xfFmt: [], xfFmtId: [], xfStyleName: [], namedStyles: [] };
  if (fonts[0]?.name !== undefined && fonts[0].size !== undefined) out.defaultFont = deepFreeze(fonts[0]);
  const defaultFont = JSON.stringify(fonts[0] ?? {});

  const readXf = (xf: XmlElement) => {
    const id = Number(xf.attrs.numFmtId ?? 0);
    const code = custom.get(id) ?? builtin[id];
    const s: Style = {};
    const fontId = Number(xf.attrs.fontId ?? 0);
    // Font 0 is the workbook default; report it only when the xf points elsewhere and differs.
    if (fontId > 0 && fonts[fontId] && JSON.stringify(fonts[fontId]) !== defaultFont) s.font = fonts[fontId];
    const fill = fills[Number(xf.attrs.fillId ?? 0)];
    // Fill 1 is the reserved "gray125" slot, but Excel draws it when an xf points there, so it is reported.
    if (fill && !(fill.type === "pattern" && fill.pattern === "none")) s.fill = fill;
    const border = borders[Number(xf.attrs.borderId ?? 0)];
    if (border && Object.keys(border).length) s.border = border;
    const al = readAlignment(kid(xf, "alignment"));
    if (al) s.alignment = al;
    const pr = readProtection(kid(xf, "protection"));
    if (pr) s.protection = pr;
    return { id, code: code === "General" ? undefined : code, style: Object.keys(s).length ? deepFreeze(s) : undefined };
  };

  // Named styles: <cellStyles> names entries of <cellStyleXfs>. Normal (builtinId 0) is the default, not listed.
  const styleXfs = kids(kid(st, "cellStyleXfs") ?? st, "xf");
  const nameOf = new Map<number, string>();
  const seen = new Set<string>();
  for (const cs of kids(kid(st, "cellStyles") ?? st, "cellStyle")) {
    const name = cs.attrs.name;
    const xfId = Number(cs.attrs.xfId ?? -1);
    const xf = styleXfs[xfId];
    if (name === undefined || !xf || seen.has(name.toLowerCase())) continue;
    seen.add(name.toLowerCase());
    if (cs.attrs.builtinId === "0" || name.toLowerCase() === "normal") continue;
    if (!nameOf.has(xfId)) nameOf.set(xfId, name);
    const { code, style } = readXf(xf);
    const ns: NamedStyle = { name };
    if (style) ns.style = style;
    if (code !== undefined) ns.numFmt = code;
    if (cs.attrs.builtinId !== undefined) ns.builtinId = Number(cs.attrs.builtinId);
    if (cs.attrs.iLevel !== undefined) ns.level = Number(cs.attrs.iLevel);
    if (bool(cs.attrs.customBuiltin)) ns.customBuiltin = true;
    if (bool(cs.attrs.hidden)) ns.hidden = true;
    out.namedStyles.push(ns);
  }

  const cellXfs = kid(st, "cellXfs");
  for (const xf of cellXfs ? kids(cellXfs, "xf") : []) {
    const { id, code, style } = readXf(xf);
    out.xfFmtId.push(id);
    out.xfFmt.push(code);
    out.xfStyle.push(style);
    out.xfStyleName.push(nameOf.get(Number(xf.attrs.xfId ?? 0)));
  }
  return out;
}

// ---------- writing ----------

export function colorXml(tag: string, c: Color | undefined): string {
  if (!c) return "";
  let a = "";
  if (c.auto) a += ` auto="1"`;
  if (c.rgb !== undefined) a += ` rgb="${escapeAttr(normRgb(c.rgb))}"`;
  if (c.theme !== undefined) a += ` theme="${c.theme}"`;
  if (c.indexed !== undefined) a += ` indexed="${c.indexed}"`;
  if (c.tint !== undefined) a += ` tint="${c.tint}"`;
  return `<${tag}${a}/>`;
}

/** Accept "F00", "#FF0000", "FF0000" or "FFFF0000"; write ARGB. */
export function normRgb(s: string): string {
  let h = s.replace(/^#/, "").toUpperCase();
  if (/^[0-9A-F]{3}$/.test(h)) h = h.split("").map((c) => c + c).join("");
  if (/^[0-9A-F]{6}$/.test(h)) h = "FF" + h;
  if (!/^[0-9A-F]{8}$/.test(h)) throw new Error(`bad color: ${s}`);
  return h;
}

export const DEFAULT_FONT: Font = { name: "Calibri", size: 11, family: 2, scheme: "minor" };

export function fontXml(f: Font): string {
  return `<font>${fontProps(f, "name")}</font>`;
}

/** Run properties of a rich-text run: the same as a font, but the name is <rFont>. */
export function runPropsXml(f: Font): string {
  return `<rPr>${fontProps(f, "rFont")}</rPr>`;
}

function fontProps(f: Font, nameTag: string): string {
  let s = "";
  if (f.bold) s += "<b/>";
  if (f.italic) s += "<i/>";
  if (f.strike) s += "<strike/>";
  if (f.underline) s += f.underline === "single" ? "<u/>" : `<u val="${f.underline}"/>`;
  if (f.vertAlign) s += `<vertAlign val="${f.vertAlign}"/>`;
  if (f.size !== undefined) s += `<sz val="${f.size}"/>`;
  s += colorXml("color", f.color);
  if (f.name !== undefined) s += `<${nameTag} val="${escapeAttr(f.name)}"/>`;
  if (f.family !== undefined) s += `<family val="${f.family}"/>`;
  if (f.charset !== undefined) s += `<charset val="${f.charset}"/>`;
  if (f.scheme !== undefined) s += `<scheme val="${f.scheme}"/>`;
  return s;
}

export function fillXml(f: Fill): string {
  if (f.type === "pattern") {
    const inner = colorXml("fgColor", f.fgColor) + colorXml("bgColor", f.bgColor);
    return `<fill><patternFill patternType="${f.pattern}"${inner ? `>${inner}</patternFill>` : "/>"}</fill>`;
  }
  let a = f.gradient === "path" ? ` type="path"` : "";
  for (const k of ["degree", "left", "right", "top", "bottom"] as const) if (f[k] !== undefined) a += ` ${k}="${f[k]}"`;
  const stops = f.stops.map((s) => `<stop position="${s.position}">${colorXml("color", s.color)}</stop>`).join("");
  return `<fill><gradientFill${a}>${stops}</gradientFill></fill>`;
}

export function borderXml(b: Border): string {
  let a = "";
  if (b.diagonalUp) a += ` diagonalUp="1"`;
  if (b.diagonalDown) a += ` diagonalDown="1"`;
  let s = `<border${a}>`;
  for (const side of ["left", "right", "top", "bottom", "diagonal"] as const) {
    const v = b[side];
    s += v ? `<${side} style="${v.style}">${colorXml("color", v.color)}</${side}>` : `<${side}/>`;
  }
  return s + "</border>";
}

export function alignmentXml(a: Alignment | undefined): string {
  if (!a) return "";
  let s = "";
  if (a.horizontal) s += ` horizontal="${a.horizontal}"`;
  if (a.vertical) s += ` vertical="${a.vertical}"`;
  if (a.textRotation) s += ` textRotation="${a.textRotation}"`;
  if (a.wrapText) s += ` wrapText="1"`;
  if (a.indent) s += ` indent="${a.indent}"`;
  if (a.shrinkToFit) s += ` shrinkToFit="1"`;
  if (a.readingOrder) s += ` readingOrder="${a.readingOrder}"`;
  return s ? `<alignment${s}/>` : "";
}

export function protectionXml(p: Protection | undefined): string {
  if (!p) return "";
  let s = "";
  if (p.locked !== undefined) s += ` locked="${p.locked ? 1 : 0}"`;
  if (p.hidden !== undefined) s += ` hidden="${p.hidden ? 1 : 0}"`;
  return s ? `<protection${s}/>` : "";
}

/** Stable JSON for dedup keys (object key order independent). */
export function stableKey(v: unknown): string {
  if (v === undefined) return "";
  return JSON.stringify(v, (_, x) =>
    x && typeof x === "object" && !Array.isArray(x) ? Object.fromEntries(Object.entries(x).sort(([a], [b]) => (a < b ? -1 : 1))) : x,
  );
}
