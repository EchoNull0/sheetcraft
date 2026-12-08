// Conditional formatting (Home ▸ Conditional Formatting in Excel): rules over ranges that change how
// cells look depending on their values. Highlighting rules carry a differential style (a "dxf"):
// only the parts it sets override the cell's own formatting.
import { decodeRange, encodeAddress, encodeRange } from "./address.js";
import { escapeAttr, escapeText, kid, kids, text, type XmlElement } from "./xml.js";
import {
  alignmentXml, colorXml, normRgb, protectionXml, readAlignment, readBorder, readColor, readFill, readFont, readProtection,
  type Alignment, type Border, type Color, type Font, type GradientFill, type PatternType, type Protection,
} from "./styles.js";

export type CfRuleType =
  | "cellIs" | "expression" | "colorScale" | "dataBar" | "iconSet" | "top10" | "aboveAverage" | "duplicateValues"
  | "uniqueValues" | "containsText" | "notContainsText" | "beginsWith" | "endsWith" | "containsBlanks"
  | "notContainsBlanks" | "containsErrors" | "notContainsErrors" | "timePeriod";

export type CfOperator =
  | "lessThan" | "lessThanOrEqual" | "equal" | "notEqual" | "greaterThanOrEqual" | "greaterThan" | "between"
  | "notBetween" | "containsText" | "notContains" | "beginsWith" | "endsWith";

export type TimePeriod =
  | "today" | "yesterday" | "tomorrow" | "last7Days" | "thisMonth" | "lastMonth" | "nextMonth" | "thisWeek"
  | "lastWeek" | "nextWeek";

/** A pattern fill in a conditional style. Leaving out `pattern` means solid; Excel then paints `bgColor`. */
export interface CfPatternFill {
  type: "pattern";
  pattern?: PatternType;
  fgColor?: Color;
  bgColor?: Color;
}

/**
 * How a highlighting rule changes a cell: only what is set here overrides the cell's own formatting.
 * In a font, `bold: false` turns bold off; leaving it out keeps the cell's.
 */
export interface CfStyle {
  font?: Font;
  /** Excel fills matching cells with `{ type: "pattern", bgColor: … }` (see cfFill()). */
  fill?: CfPatternFill | GradientFill;
  border?: Border;
  numFmt?: string;
  alignment?: Alignment;
  protection?: Protection;
}

/** The usual conditional fill: a solid color, `cfFill("FFC7CE")` (RGB or ARGB). */
export const cfFill = (rgb: string): CfPatternFill => ({ type: "pattern", bgColor: { rgb: normRgb(rgb) } });

/** A threshold of a color scale, data bar or icon set. */
export interface CfValue {
  type: "min" | "max" | "num" | "percent" | "percentile" | "formula";
  /** A number or formula, for every type but min and max. */
  value?: string;
  /** Icon sets: false means "greater than" rather than "greater than or equal". */
  gte?: boolean;
}

export interface ColorScale {
  /** Two or three thresholds, lowest first. */
  values: CfValue[];
  /** One color per threshold. */
  colors: Color[];
}

export interface DataBar {
  /** The values at the bar's shortest and longest length. */
  values: [CfValue, CfValue];
  color: Color;
  /** Shortest and longest bar as a percentage of the cell width; Excel's defaults are 10 and 90. */
  minLength?: number;
  maxLength?: number;
  /** false shows only the bar. */
  showValue?: boolean;
}

export interface IconSet {
  /** "3Arrows", "3TrafficLights1" (the default), "4Rating", "5Quarters", … */
  iconSet?: string;
  /** One threshold per icon, lowest first; the first is where the lowest icon starts. */
  values: CfValue[];
  showValue?: boolean;
  /** The file's percent flag; Excel always leaves it on. Kept as read. */
  percent?: boolean;
  /** Reverse the icon order. */
  reverse?: boolean;
}

/**
 * One rule. Which fields matter depends on `type`:
 * - cellIs: `operator` and one or two `formulas` ("between" takes two): `{ type: "cellIs", operator: "greaterThan", formulas: ["100"], style }`.
 * - expression: `formulas[0]`, relative to the top-left cell of the range: `"$B2>$C2"`.
 * - containsText, notContainsText, beginsWith, endsWith: `text`; the formula Excel needs is filled in when left out.
 *   With a formula given, `text` may be left out (it is what Excel shows when editing the rule).
 * - containsBlanks, notContainsBlanks, containsErrors, notContainsErrors: nothing more; the formula is filled in.
 * - timePeriod: `timePeriod` and the formula Excel wrote for it (copy it from a file Excel made).
 * - top10: `rank`, and `percent` / `bottom`. aboveAverage: `aboveAverage: false` for below, `equalAverage`, `stdDev`.
 * - duplicateValues, uniqueValues: nothing more.
 * - colorScale, dataBar, iconSet: their own settings, no style.
 * Formulas are written without "=".
 */
export interface CfRule {
  type: CfRuleType;
  style?: CfStyle;
  /** Lower numbers are checked first, across the whole sheet. Left out, rules are numbered in the order they are listed. */
  priority?: number;
  /** Do not apply lower-priority rules to cells this rule matches. */
  stopIfTrue?: boolean;
  operator?: CfOperator;
  formulas?: string[];
  text?: string;
  timePeriod?: TimePeriod;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  /** For aboveAverage rules: false means below average. Undefined means above. */
  aboveAverage?: boolean;
  equalAverage?: boolean;
  /** Standard deviations above or below the average. */
  stdDev?: number;
  colorScale?: ColorScale;
  dataBar?: DataBar;
  iconSet?: IconSet;
}

export interface ConditionalFormat {
  /** Cells it applies to: one or more ranges separated by spaces, "A2:A100 C2:C100". */
  ref: string;
  rules: CfRule[];
  /** Set on formatting that belongs to a pivot table. */
  pivot?: boolean;
}

/**
 * Parts of a rule we read but do not model: its <extLst>, which links an Excel 2010 data bar to its
 * extra settings in the sheet's own <extLst>. Kept while the rule object is the one read.
 */
export const ruleExtras = new WeakMap<CfRule, XmlElement>();

// ---------- reading ----------

const bool = (v: string | undefined) => v === "1" || v === "true";
const flagFalse = (el: XmlElement | undefined) => !!el && (el.attrs.val === "0" || el.attrs.val === "false");

/** A <dxf> from styles.xml. */
export function readDxf(el: XmlElement): CfStyle {
  const s: CfStyle = {};
  const f = kid(el, "font");
  if (f) {
    const font = readFont(f);
    for (const k of ["b", "i", "strike"] as const) if (flagFalse(kid(f, k))) font[k === "b" ? "bold" : k === "i" ? "italic" : "strike"] = false;
    s.font = font;
  }
  const nf = kid(el, "numFmt");
  if (nf?.attrs.formatCode !== undefined) s.numFmt = nf.attrs.formatCode;
  const fill = kid(el, "fill");
  if (fill) {
    const p = kid(fill, "patternFill");
    if (p) {
      const pf: CfPatternFill = { type: "pattern" };
      if (p.attrs.patternType !== undefined) pf.pattern = p.attrs.patternType as PatternType;
      const fg = readColor(kid(p, "fgColor"));
      const bg = readColor(kid(p, "bgColor"));
      if (fg) pf.fgColor = fg;
      if (bg) pf.bgColor = bg;
      s.fill = pf;
    } else {
      const g = readFill(fill);
      if (g?.type === "gradient") s.fill = g;
    }
  }
  const al = readAlignment(kid(el, "alignment"));
  if (al) s.alignment = al;
  const pr = readProtection(kid(el, "protection"));
  if (pr) s.protection = pr;
  const b = kid(el, "border");
  if (b) s.border = readBorder(b);
  return s;
}

function readCfValue(el: XmlElement): CfValue {
  const v: CfValue = { type: el.attrs.type as CfValue["type"] };
  if (el.attrs.val !== undefined) v.value = el.attrs.val;
  if (el.attrs.gte !== undefined && !bool(el.attrs.gte)) v.gte = false;
  return v;
}

/** <conditionalFormatting> elements of a sheet. `dxfs` are the workbook's differential styles. */
export function readConditionalFormats(doc: XmlElement, dxfs: CfStyle[]): ConditionalFormat[] {
  const out: ConditionalFormat[] = [];
  for (const cf of kids(doc, "conditionalFormatting")) {
    const ref = (cf.attrs.sqref ?? "").trim();
    if (!ref) continue;
    const fmt: ConditionalFormat = { ref: ref.split(/\s+/).map(tryRange).join(" "), rules: [] };
    if (bool(cf.attrs.pivot)) fmt.pivot = true;
    for (const r of kids(cf, "cfRule")) {
      const a = r.attrs;
      if (!a.type) continue;
      const rule: CfRule = { type: a.type as CfRuleType };
      if (a.dxfId !== undefined && dxfs[Number(a.dxfId)]) rule.style = dxfs[Number(a.dxfId)];
      if (a.priority !== undefined) rule.priority = Number(a.priority);
      if (bool(a.stopIfTrue)) rule.stopIfTrue = true;
      if (a.operator !== undefined) rule.operator = a.operator as CfOperator;
      const formulas = kids(r, "formula").map(text);
      if (formulas.length) rule.formulas = formulas;
      if (a.text !== undefined) rule.text = a.text;
      if (a.timePeriod !== undefined) rule.timePeriod = a.timePeriod as TimePeriod;
      if (a.rank !== undefined) rule.rank = Number(a.rank);
      if (bool(a.percent)) rule.percent = true;
      if (bool(a.bottom)) rule.bottom = true;
      if (a.aboveAverage !== undefined && !bool(a.aboveAverage)) rule.aboveAverage = false;
      if (bool(a.equalAverage)) rule.equalAverage = true;
      if (a.stdDev !== undefined) rule.stdDev = Number(a.stdDev);
      const cs = kid(r, "colorScale");
      if (cs) rule.colorScale = { values: kids(cs, "cfvo").map(readCfValue), colors: kids(cs, "color").map((c) => readColor(c) ?? {}) };
      const db = kid(r, "dataBar");
      if (db) {
        const v = kids(db, "cfvo").map(readCfValue);
        const bar: DataBar = { values: [v[0] ?? { type: "min" }, v[1] ?? { type: "max" }], color: readColor(kid(db, "color")) ?? {} };
        if (db.attrs.minLength !== undefined) bar.minLength = Number(db.attrs.minLength);
        if (db.attrs.maxLength !== undefined) bar.maxLength = Number(db.attrs.maxLength);
        if (db.attrs.showValue !== undefined && !bool(db.attrs.showValue)) bar.showValue = false;
        rule.dataBar = bar;
      }
      const is = kid(r, "iconSet");
      if (is) {
        const set: IconSet = { values: kids(is, "cfvo").map(readCfValue) };
        if (is.attrs.iconSet !== undefined) set.iconSet = is.attrs.iconSet;
        if (is.attrs.showValue !== undefined && !bool(is.attrs.showValue)) set.showValue = false;
        if (is.attrs.percent !== undefined && !bool(is.attrs.percent)) set.percent = false;
        if (bool(is.attrs.reverse)) set.reverse = true;
        rule.iconSet = set;
      }
      const ext = kid(r, "extLst");
      if (ext) ruleExtras.set(rule, ext);
      fmt.rules.push(rule);
    }
    out.push(fmt);
  }
  return out;
}

function tryRange(p: string): string {
  try {
    return encodeRange(decodeRange(p));
  } catch {
    return p;
  }
}

// ---------- writing ----------

/** A <dxf>. numFmtId gives the id for a number format code. */
export function dxfXml(s: CfStyle, numFmtId: (code: string) => number): string {
  let x = "";
  if (s.font) x += `<font>${dxfFontProps(s.font)}</font>`;
  if (s.numFmt !== undefined) x += `<numFmt numFmtId="${numFmtId(s.numFmt)}" formatCode="${escapeAttr(s.numFmt)}"/>`;
  if (s.fill) {
    const f = s.fill;
    if (f.type === "pattern") {
      const inner = colorXml("fgColor", f.fgColor) + colorXml("bgColor", f.bgColor);
      const a = f.pattern !== undefined ? ` patternType="${f.pattern}"` : "";
      x += `<fill><patternFill${a}${inner ? `>${inner}</patternFill>` : "/>"}</fill>`;
    } else if (f.type === "gradient") {
      let a = f.gradient === "path" ? ` type="path"` : "";
      for (const k of ["degree", "left", "right", "top", "bottom"] as const) if (f[k] !== undefined) a += ` ${k}="${f[k]}"`;
      x += `<fill><gradientFill${a}>${f.stops.map((st) => `<stop position="${st.position}">${colorXml("color", st.color)}</stop>`).join("")}</gradientFill></fill>`;
    } else throw new Error(`bad conditional fill type: ${(f as { type: string }).type}`);
  }
  x += alignmentXml(s.alignment) + protectionXml(s.protection);
  if (s.border) {
    const b = s.border;
    let a = "";
    if (b.diagonalUp) a += ` diagonalUp="1"`;
    if (b.diagonalDown) a += ` diagonalDown="1"`;
    // Only the sides it sets: an empty side would clear the cell's own border.
    let inner = "";
    for (const side of ["left", "right", "top", "bottom", "diagonal"] as const) {
      const v = b[side];
      if (v) inner += `<${side} style="${v.style}">${colorXml("color", v.color)}</${side}>`;
    }
    x += inner ? `<border${a}>${inner}</border>` : `<border${a}/>`;
  }
  return x ? `<dxf>${x}</dxf>` : "<dxf/>";
}

function dxfFontProps(f: Font): string {
  const on = (tag: string, v: boolean | undefined) => (v === undefined ? "" : v ? `<${tag}/>` : `<${tag} val="0"/>`);
  let s = on("b", f.bold) + on("i", f.italic) + on("strike", f.strike);
  if (f.underline) s += f.underline === "single" ? "<u/>" : `<u val="${f.underline}"/>`;
  if (f.vertAlign) s += `<vertAlign val="${f.vertAlign}"/>`;
  if (f.size !== undefined) s += `<sz val="${f.size}"/>`;
  s += colorXml("color", f.color);
  if (f.name !== undefined) s += `<name val="${escapeAttr(f.name)}"/>`;
  if (f.family !== undefined) s += `<family val="${f.family}"/>`;
  if (f.charset !== undefined) s += `<charset val="${f.charset}"/>`;
  if (f.scheme !== undefined) s += `<scheme val="${f.scheme}"/>`;
  return s;
}

const RULE_TYPES = new Set<string>([
  "cellIs", "expression", "colorScale", "dataBar", "iconSet", "top10", "aboveAverage", "duplicateValues", "uniqueValues",
  "containsText", "notContainsText", "beginsWith", "endsWith", "containsBlanks", "notContainsBlanks", "containsErrors",
  "notContainsErrors", "timePeriod",
]);
const CELL_OPS = new Set(["lessThan", "lessThanOrEqual", "equal", "notEqual", "greaterThanOrEqual", "greaterThan", "between", "notBetween"]);
const TEXT_OPS: Record<string, CfOperator> = { containsText: "containsText", notContainsText: "notContains", beginsWith: "beginsWith", endsWith: "endsWith" };
const TIME_PERIODS = new Set(["today", "yesterday", "tomorrow", "last7Days", "thisMonth", "lastMonth", "nextMonth", "thisWeek", "lastWeek", "nextWeek"]);
const VALUE_TYPES = new Set(["min", "max", "num", "percent", "percentile", "formula"]);
const STYLED = new Set(["colorScale", "dataBar", "iconSet"]);

/** The formula Excel writes for text, blank and error rules; `at` is the top-left cell of the range. */
function impliedFormula(rule: CfRule, at: string): string | undefined {
  const q = `"${(rule.text ?? "").replace(/"/g, '""')}"`;
  switch (rule.type) {
    case "containsText": return `NOT(ISERROR(SEARCH(${q},${at})))`;
    case "notContainsText": return `ISERROR(SEARCH(${q},${at}))`;
    case "beginsWith": return `LEFT(${at},LEN(${q}))=${q}`;
    case "endsWith": return `RIGHT(${at},LEN(${q}))=${q}`;
    case "containsBlanks": return `LEN(TRIM(${at}))=0`;
    case "notContainsBlanks": return `LEN(TRIM(${at}))>0`;
    case "containsErrors": return `ISERROR(${at})`;
    case "notContainsErrors": return `NOT(ISERROR(${at}))`;
  }
  return undefined;
}

function cfvoXml(v: CfValue, where: string): string {
  if (!VALUE_TYPES.has(v?.type)) throw new Error(`${where}: unknown threshold type "${v?.type}"`);
  let a = ` type="${v.type}"`;
  if (v.value !== undefined) a += ` val="${escapeAttr(String(v.value).replace(/^=/, ""))}"`;
  else if (v.type !== "min" && v.type !== "max") throw new Error(`${where}: a "${v.type}" threshold needs a value`);
  if (v.gte === false) a += ` gte="0"`;
  return `<cfvo${a}/>`;
}

const posInt = (n: number, what: string) => {
  if (!Number.isInteger(n) || n < 1) throw new Error(`${what}: ${n}`);
  return n;
};

/**
 * <conditionalFormatting> elements for a sheet. dxfFor gives a style's index in the workbook's
 * dxfs; serialize writes back the kept extLst of a rule read from a file.
 */
export function conditionalFormatsXml(
  sheet: string,
  formats: readonly ConditionalFormat[],
  dxfFor: (s: CfStyle) => number,
  serialize: (el: XmlElement) => string,
): string {
  // Rules without a priority come after the highest given one, in order.
  let next = 1;
  for (const f of formats) for (const r of f.rules ?? []) if (r?.priority !== undefined) next = Math.max(next, r.priority + 1);
  let out = "";
  for (const f of formats) {
    let sqref: string;
    try {
      const parts = String(f.ref ?? "").trim().split(/\s+/).filter(Boolean);
      if (!parts.length) throw new Error("empty range");
      sqref = parts.map((p) => encodeRange(decodeRange(p))).join(" ");
    } catch (e) {
      throw new Error(`${sheet}: bad conditional format range "${f.ref}": ${(e as Error).message}`);
    }
    if (!f.rules?.length) throw new Error(`${sheet}!${sqref}: a conditional format needs at least one rule`);
    const first = decodeRange(sqref.split(" ")[0]);
    const at = encodeAddress(first.top, first.left);
    let rules = "";
    for (const r of f.rules) {
      const where = `${sheet}!${sqref} conditional format`;
      if (!RULE_TYPES.has(r?.type)) throw new Error(`${where}: unknown rule type "${r?.type}"`);
      const priority = r.priority !== undefined ? posInt(r.priority, `${where}: bad priority`) : next++;
      let a = ` type="${r.type}"`;
      const styled = !STYLED.has(r.type);
      if (r.style && styled) a += ` dxfId="${dxfFor(r.style)}"`;
      a += ` priority="${priority}"`;
      if (r.stopIfTrue) a += ` stopIfTrue="1"`;
      if (r.type === "aboveAverage") {
        if (r.aboveAverage === false) a += ` aboveAverage="0"`;
        if (r.equalAverage) a += ` equalAverage="1"`;
        if (r.stdDev !== undefined) a += ` stdDev="${posInt(r.stdDev, `${where}: bad stdDev`)}"`;
      }
      if (r.type === "top10") {
        if (r.percent) a += ` percent="1"`;
        if (r.bottom) a += ` bottom="1"`;
        a += ` rank="${posInt(r.rank ?? 10, `${where}: bad rank`)}"`;
      }
      let operator = r.operator;
      if (r.type === "cellIs") {
        if (!operator || !CELL_OPS.has(operator)) throw new Error(`${where}: cellIs needs an operator such as "greaterThan", not "${operator}"`);
      } else if (TEXT_OPS[r.type]) {
        if (typeof r.text !== "string" && !r.formulas?.length) throw new Error(`${where}: ${r.type} needs text or a formula`);
        operator ??= TEXT_OPS[r.type];
      } else operator = undefined;
      if (operator) a += ` operator="${operator}"`;
      if (TEXT_OPS[r.type] && typeof r.text === "string") a += ` text="${escapeAttr(r.text)}"`;
      if (r.type === "timePeriod") {
        if (!r.timePeriod || !TIME_PERIODS.has(r.timePeriod)) throw new Error(`${where}: unknown timePeriod "${r.timePeriod}"`);
        a += ` timePeriod="${r.timePeriod}"`;
      }
      let formulas = (r.formulas ?? []).map((x) => String(x).replace(/^=/, ""));
      if (!formulas.length) {
        const implied = impliedFormula(r, at);
        if (implied) formulas = [implied];
      }
      const need = r.type === "cellIs" ? (operator === "between" || operator === "notBetween" ? 2 : 1) : r.type === "expression" || r.type === "timePeriod" ? 1 : 0;
      if (formulas.length < need) throw new Error(`${where}: ${r.type}${r.type === "cellIs" ? ` ${operator}` : ""} needs ${need} formula${need > 1 ? "s" : ""}`);
      if (formulas.length > 3) throw new Error(`${where}: at most 3 formulas`);
      let inner = formulas.map((x) => `<formula>${escapeText(x)}</formula>`).join("");
      if (r.type === "colorScale") {
        const cs = r.colorScale;
        if (!cs || cs.values?.length < 2 || cs.values.length > 3 || cs.colors?.length !== cs.values.length)
          throw new Error(`${where}: a color scale needs 2 or 3 values and as many colors`);
        inner += `<colorScale>${cs.values.map((v) => cfvoXml(v, where)).join("")}${cs.colors.map((c) => colorXml("color", c) || "<color/>").join("")}</colorScale>`;
      } else if (r.type === "dataBar") {
        const d = r.dataBar;
        if (!d || d.values?.length !== 2 || !d.color) throw new Error(`${where}: a data bar needs 2 values and a color`);
        let da = "";
        if (d.minLength !== undefined) da += ` minLength="${pct(d.minLength, where)}"`;
        if (d.maxLength !== undefined) da += ` maxLength="${pct(d.maxLength, where)}"`;
        if (d.showValue === false) da += ` showValue="0"`;
        inner += `<dataBar${da}>${d.values.map((v) => cfvoXml(v, where)).join("")}${colorXml("color", d.color) || "<color/>"}</dataBar>`;
      } else if (r.type === "iconSet") {
        const s = r.iconSet;
        if (!s || !(s.values?.length >= 2)) throw new Error(`${where}: an icon set needs at least 2 values`);
        let ia = "";
        if (s.iconSet !== undefined) ia += ` iconSet="${escapeAttr(s.iconSet)}"`;
        if (s.showValue === false) ia += ` showValue="0"`;
        if (s.percent === false) ia += ` percent="0"`;
        if (s.reverse) ia += ` reverse="1"`;
        inner += `<iconSet${ia}>${s.values.map((v) => cfvoXml(v, where)).join("")}</iconSet>`;
      }
      const ext = ruleExtras.get(r);
      if (ext) inner += serialize(ext);
      rules += inner ? `<cfRule${a}>${inner}</cfRule>` : `<cfRule${a}/>`;
    }
    out += `<conditionalFormatting${f.pivot ? ` pivot="1"` : ""} sqref="${sqref}">${rules}</conditionalFormatting>`;
  }
  return out;
}

function pct(n: number, where: string): number {
  if (!Number.isInteger(n) || n < 0 || n > 100) throw new Error(`${where}: bar length must be 0-100, not ${n}`);
  return n;
}
