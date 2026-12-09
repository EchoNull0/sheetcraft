import { appXml, checkProperties, coreXml } from "./props.js";
import { CellError, type Cell, type CellValue, type TextRun, type ColumnInfo, type DataValidation, type DefinedName, type RowInfo, type Workbook, type Worksheet } from "./workbook.js";
import { decodeRange, encodeAddress, encodeRange, type Range } from "./address.js";
import { settingsXml, viewAttrs } from "./page.js";
import { escapeAttr, escapeText, kid, kids, type XmlElement } from "./xml.js";
import { conditionalFormatsXml, dxfXml, readDxf, type CfStyle } from "./cf.js";
import { builtinId, dateToSerial } from "./numfmt.js";
import { writeZip, type ZipEntry } from "./zip.js";
import { MediaPool, drawingXml, type DrawingOut } from "./picture.js";
import { FILTER_DATABASE, autoFilterXml, checkAutoFilter, filterDatabaseRef } from "./filter.js";
import { checkTables, columnNames, tableXml, type TableSource } from "./table.js";
import { DEFAULT_FONT, alignmentXml, borderXml, fillXml, fontXml, protectionXml, runPropsXml, stableKey, type Font, type NamedStyle, type Style } from "./styles.js";
import {
  BOOK_ORDER, PartCopier, RelMap, SHEET_ORDER, STYLE_ORDER, bookSources, carriedXml, escA, nsOf, relType, relative, relsPath, rootAttrs, serialize, sheetSources,
  type BookSource, type Carried, type SheetSource,
} from "./carry.js";

/** Our elements and kept ones, in schema order. Kept elements follow the slot they were read after. */
function inOrder(order: string[], gen: Record<string, string>, kept: Map<number, string>): string {
  let s = "";
  order.forEach((name, i) => (s += (gen[name] ?? "") + (kept.get(i) ?? "")));
  return s;
}

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const DATE_FMT = "yyyy-mm-dd";
const DATETIME_FMT = "yyyy-mm-dd hh:mm:ss";

/** Deduplicating list of XML fragments; index = id. */
class Pool {
  readonly index = new Map<string, number>();
  readonly list: string[] = [];
  constructor(initial: string[]) {
    for (const x of initial) this.id(x);
  }
  id(xml: string): number {
    let i = this.index.get(xml);
    if (i === undefined) {
      i = this.list.length;
      this.list.push(xml);
      this.index.set(xml, i);
    }
    return i;
  }
}

export class StyleTable {
  /** custom numFmt code → id (≥164) */
  readonly custom = new Map<string, number>();
  readonly fonts: Pool;
  /** Named style name (lower case) → its index in cellStyleXfs; Normal is 0. */
  private readonly named = new Map<string, number>();
  private readonly styleXfs: string[] = [`<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>`];
  private readonly styleEntries: string[] = [`<cellStyle name="Normal" xfId="0" builtinId="0"/>`];
  constructor(
    readonly defaultFont: Font,
    /** styles.xml of the file this workbook was read from: its conditional formats, table styles, … are kept. */
    private readonly source?: { root: XmlElement; parts: Carried[] },
    namedStyles: readonly NamedStyle[] = [],
  ) {
    this.fonts = new Pool([fontXml(defaultFont)]);
    // The source's differential styles keep their places: tables and table styles point at them by index.
    const dxfs = source && kid(source.root, "dxfs");
    if (dxfs) {
      const ns = nsOf(source!.root);
      for (const el of kids(dxfs, "dxf")) {
        // Number format ids are ours now; the code is what counts.
        const fixed = { ...el, children: el.children.map((c) => (typeof c !== "string" && c.name === "numFmt" && c.attrs.formatCode !== undefined ? { ...c, attrs: { ...c.attrs, numFmtId: String(this.numFmtId(c.attrs.formatCode)) } } : c)) };
        const key = dxfXml(readDxf(el), (code) => this.numFmtId(code));
        if (!this.dxfIndex.has(key)) this.dxfIndex.set(key, this.dxfs.length);
        this.dxfs.push(serialize(fixed, ns));
      }
    }
    for (const ns of namedStyles) {
      const lower = typeof ns.name === "string" ? ns.name.toLowerCase() : "";
      if (!lower || ns.name.length > 255) throw new Error(`bad cell style name: "${ns.name}"`);
      if (lower === "normal" || this.named.has(lower)) throw new Error(`duplicate cell style name: "${ns.name}"`);
      const i = this.styleXfs.length;
      this.named.set(lower, i);
      this.styleXfs.push(this.xfXml(ns.numFmt, ns.style, undefined));
      let a = ` name="${escapeAttr(ns.name)}" xfId="${i}"`;
      if (ns.builtinId !== undefined) a += ` builtinId="${intAttr(ns.builtinId, "cell style builtinId")}"`;
      if (ns.level !== undefined) a += ` iLevel="${intAttr(ns.level, "cell style level")}"`;
      if (ns.hidden) a += ` hidden="1"`;
      if (ns.customBuiltin) a += ` customBuiltin="1"`;
      this.styleEntries.push(`<cellStyle${a}/>`);
    }
  }
  readonly fills = new Pool([fillXml({ type: "pattern", pattern: "none" }), fillXml({ type: "pattern", pattern: "gray125" })]);
  readonly borders = new Pool([borderXml({})]);
  /** Differential styles of conditional formats (and of the source's tables). */
  private readonly dxfs: string[] = [];
  private readonly dxfIndex = new Map<string, number>();
  /** cellXfs; xf 0 is the default (General, no style). */
  readonly xfs = new Pool([`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`]);

  /** Index of a conditional format's style in dxfs; an equal one from the source is reused. */
  dxfFor(style: CfStyle): number {
    const xml = dxfXml(style, (code) => this.numFmtId(code));
    let i = this.dxfIndex.get(xml);
    if (i === undefined) {
      i = this.dxfs.length;
      this.dxfs.push(xml);
      this.dxfIndex.set(xml, i);
    }
    return i;
  }

  private numFmtId(code: string | undefined): number {
    if (code === undefined || code === "General") return 0;
    let id = builtinId(code);
    if (id === undefined) {
      id = this.custom.get(code);
      if (id === undefined) {
        id = 164 + this.custom.size;
        this.custom.set(code, id);
      }
    }
    return id;
  }

  xfFor(code: string | undefined, style: Style | undefined, styleName?: string): number {
    let xfId = 0;
    if (styleName !== undefined && styleName.toLowerCase() !== "normal") {
      const i = this.named.get(styleName.toLowerCase());
      if (i === undefined) throw new Error(`no cell style named "${styleName}" in wb.cellStyles`);
      xfId = i;
    }
    return this.xfs.id(this.xfXml(code, style, xfId));
  }

  /** An <xf>: in cellXfs with the named style it is based on, in cellStyleXfs without. */
  private xfXml(code: string | undefined, style: Style | undefined, xfId: number | undefined): string {
    const nf = this.numFmtId(code);
    const font = style?.font ? this.fonts.id(fontXml({ ...this.defaultFont, ...style.font })) : 0;
    const fill = style?.fill ? this.fills.id(fillXml(style.fill)) : 0;
    const border = style?.border ? this.borders.id(borderXml(style.border)) : 0;
    const inner = alignmentXml(style?.alignment) + protectionXml(style?.protection);
    let a = ` numFmtId="${nf}" fontId="${font}" fillId="${fill}" borderId="${border}"`;
    if (xfId !== undefined) {
      // cellXfs: apply* says the cell's own formatting overrides the named style's.
      a += ` xfId="${xfId}"`;
      if (nf || xfId) a += ` applyNumberFormat="1"`;
      if (font || xfId) a += ` applyFont="1"`;
      if (fill || xfId) a += ` applyFill="1"`;
      if (border || xfId) a += ` applyBorder="1"`;
      if (inner.includes("<alignment")) a += ` applyAlignment="1"`;
      if (inner.includes("<protection")) a += ` applyProtection="1"`;
    }
    return inner ? `<xf${a}>${inner}</xf>` : `<xf${a}/>`;
  }

  toXml(): string {
    const numFmts = [...this.custom]
      .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`)
      .join("");
    const list = (tag: string, p: Pool) => `<${tag} count="${p.list.length}">${p.list.join("")}</${tag}>`;
    const gen: Record<string, string> = {
      numFmts: this.custom.size ? `<numFmts count="${this.custom.size}">${numFmts}</numFmts>` : "",
      fonts: list("fonts", this.fonts),
      fills: list("fills", this.fills),
      borders: list("borders", this.borders),
      cellStyleXfs: `<cellStyleXfs count="${this.styleXfs.length}">${this.styleXfs.join("")}</cellStyleXfs>`,
      cellXfs: list("cellXfs", this.xfs),
      cellStyles: `<cellStyles count="${this.styleEntries.length}">${this.styleEntries.join("")}</cellStyles>`,
      dxfs: this.dxfs.length ? `<dxfs count="${this.dxfs.length}">${this.dxfs.join("")}</dxfs>` : "",
    };
    const src = this.source;
    const kept = src ? carriedXml(src.parts, nsOf(src.root)) : new Map<number, string>();
    return HEAD + `<styleSheet xmlns="${NS_MAIN}"${src ? rootAttrs(src.root, []) : ""}>` + inOrder(STYLE_ORDER, gen, kept) + `</styleSheet>`;
  }
}

export class SharedStrings {
  readonly index = new Map<string, number>();
  /** Item bodies (the inside of <si>). */
  readonly list: string[] = [];
  count = 0;
  /** Index of a plain string, or of rich text given as runs whose fonts are already complete. */
  id(s: string, runs?: readonly TextRun[]): number {
    this.count++;
    const k = runs ? "r" + stableKey(runs) : "p" + s;
    let i = this.index.get(k);
    if (i === undefined) {
      i = this.list.length;
      this.list.push(stringItem(s, runs));
      this.index.set(k, i);
    }
    return i;
  }
  toXml(): string {
    const items = this.list.map((s) => `<si>${s}</si>`).join("");
    return HEAD + `<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.list.length}">${items}</sst>`;
  }
}

/** The inside of <si> or <is>: plain text, or rich text as runs. */
const stringItem = (s: string, runs?: readonly TextRun[]) =>
  runs ? runs.map((r) => `<r>${r.font ? runPropsXml(r.font) : ""}${tXml(r.text)}</r>`).join("") : tXml(s);

const tXml = (s: string) => `<t${/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : ""}>${escapeText(s)}</t>`;

interface SheetOut {
  xml: string;
  /** Kept relationships of the source sheet, numbered after ours. */
  kept?: RelMap;
  /** External hyperlink targets, written to the sheet's .rels as rId1, rId2, … */
  links: string[];
  /** Cells with notes; their comments part and VML drawing follow the links in the .rels. */
  notes: Cell[];
}

const intAttr = (n: number, what: string) => {
  if (!Number.isInteger(n) || n < 0) throw new Error(`bad ${what}: ${n}`);
  return String(n);
};

const fmtNum = (n: number, what: string) => {
  if (!Number.isFinite(n) || n < 0) throw new Error(`bad ${what}: ${n}`);
  return numStr(n);
};

/** The cellXfs index of a row's or column's own format; 0 when it has none. */
function lineXf(info: RowInfo | ColumnInfo, styles: StyleTable): number {
  if (info.numFmt === undefined && info.style === undefined && info.styleName === undefined) return 0;
  return styles.xfFor(info.numFmt, info.style, info.styleName);
}

export function rowAttrs(info: RowInfo | undefined, styles: StyleTable): string {
  if (!info) return "";
  let a = "";
  const s = lineXf(info, styles);
  if (s) a += ` s="${s}" customFormat="1"`;
  if (info.height !== undefined) a += ` ht="${fmtNum(info.height, "row height")}" customHeight="1"`;
  if (info.hidden) a += ` hidden="1"`;
  a += outlineAttrs(info, "row");
  return a;
}

export function outlineAttrs(info: RowInfo | ColumnInfo, what: string): string {
  let a = "";
  const l = info.outlineLevel;
  if (l !== undefined && l !== 0) {
    if (!Number.isInteger(l) || l < 0 || l > 7) throw new Error(`bad ${what} outline level: ${l} (0-7)`);
    a += ` outlineLevel="${l}"`;
  }
  if (info.collapsed) a += ` collapsed="1"`;
  return a;
}

/** Deepest row and column group levels; Excel draws the outline bar only as wide as these say. */
function outlineDepth(ws: Worksheet): { row: number; col: number } {
  let row = 0, col = 0;
  for (const r of ws.rows.values()) row = Math.max(row, r.outlineLevel ?? 0);
  for (const c of ws.columns.values()) col = Math.max(col, c.outlineLevel ?? 0);
  return { row, col };
}

/** <sheetFormatPr>: the source's, if any, with outline depths set from ours. */
function sheetFormatPr(ws: Worksheet, src: XmlElement | undefined, rowDepth?: number): XmlElement | undefined {
  const depth = outlineDepth(ws);
  const row = rowDepth ?? depth.row;
  const col = depth.col;
  if (!src && !row && !col) return undefined;
  const attrs: Record<string, string> = { ...(src?.attrs ?? { defaultRowHeight: "15" }) };
  delete attrs.outlineLevelRow;
  delete attrs.outlineLevelCol;
  if (row) attrs.outlineLevelRow = String(row);
  if (col) attrs.outlineLevelCol = String(col);
  return { name: "sheetFormatPr", qname: src?.qname ?? "sheetFormatPr", attrs, children: src?.children ?? [] };
}

function colsXml(ws: Worksheet, styles: StyleTable): string {
  const cols = [...ws.columns]
    .map(([n, c]) => ({ n, c, s: lineXf(c, styles) }))
    .filter(({ c, s }) => c.width !== undefined || c.hidden || s || outlineAttrs(c, "column"))
    .sort((a, b) => a.n - b.n);
  if (!cols.length) return "";
  // Neighbouring columns with the same settings share one <col min max>.
  const groups: { min: number; max: number; c: ColumnInfo; s: number }[] = [];
  for (const { n, c, s } of cols) {
    const g = groups[groups.length - 1];
    if (g && g.max === n - 1 && g.c.width === c.width && !!g.c.hidden === !!c.hidden && g.s === s && outlineAttrs(g.c, "column") === outlineAttrs(c, "column")) g.max = n;
    else groups.push({ min: n, max: n, c, s });
  }
  const items = groups.map(({ min, max, c, s }) => {
    let a = ` min="${min}" max="${max}"`;
    // Excel needs a width on every <col>; 8.43 is its default column width.
    a += ` width="${c.width !== undefined ? fmtNum(c.width, "column width") : "8.43"}"`;
    if (s) a += ` style="${s}"`;
    if (c.width !== undefined) a += ` customWidth="1"`;
    if (c.hidden) a += ` hidden="1"`;
    a += outlineAttrs(c, "column");
    return `<col${a}/>`;
  });
  return `<cols>${items.join("")}</cols>`;
}

function sheetViewsXml(ws: Worksheet, src?: SheetSource): string {
  const f = ws.freeze;
  const frozen = !!f && !!(f.rows || f.cols);
  const v = src?.view;
  if (!v && !frozen && !ws.view) return "";
  let inner = "";
  if (frozen) {
    for (const [k, n] of Object.entries(f!)) if (!Number.isInteger(n) || n < 0) throw new Error(`${ws.name}: bad freeze ${k}: ${n}`);
    const pane = f!.rows && f!.cols ? "bottomRight" : f!.rows ? "bottomLeft" : "topRight";
    let a = "";
    if (f!.cols) a += ` xSplit="${f!.cols}"`;
    if (f!.rows) a += ` ySplit="${f!.rows}"`;
    const tl = encodeAddress(f!.rows + 1, f!.cols + 1);
    inner = `<pane${a} topLeftCell="${tl}" activePane="${pane}" state="frozen"/><selection pane="${pane}" activeCell="${tl}" sqref="${tl}"/>`;
  }
  if (!v) return `<sheetViews><sheetView${viewAttrs(ws, undefined)}${inner ? `>${inner}</sheetView>` : "/>"}</sheetViews>`;
  // Keep the source view's settings (zoom, gridlines, …). Its pane survives only if it was a split
  // rather than a freeze and we are not freezing; otherwise only selections of the plain view stay.
  const ns = src!.ns;
  const srcPane = kids(v, "pane")[0];
  const keepPane = !frozen && srcPane && !["frozen", "frozenSplit"].includes(srcPane.attrs.state ?? "split");
  for (const c of kids(v)) {
    if (c.name === "pane") {
      if (keepPane) inner += serialize(c, ns);
    } else if (c.name === "selection") {
      if (!frozen && (keepPane || (c.attrs.pane ?? "topLeft") === "topLeft")) inner += serialize(c, ns);
    } else inner += serialize(c, ns);
  }
  const a = viewAttrs(ws, v);
  const views = kids(src!.root, "sheetViews")[0];
  const others = views ? kids(views, "sheetView").slice(1).map((o) => serialize(o, ns)).join("") : "";
  return `<sheetViews>${inner ? `<sheetView${a}>${inner}</sheetView>` : `<sheetView${a}/>`}${others}</sheetViews>`;
}

const VALIDATION_TYPES = new Set(["any", "list", "whole", "decimal", "date", "time", "textLength", "custom"]);
const OPERATORS = new Set(["between", "notBetween", "equal", "notEqual", "lessThan", "lessThanOrEqual", "greaterThan", "greaterThanOrEqual"]);
const ERROR_STYLES = new Set(["stop", "warning", "information"]);

/** "A1:A5  c2" → "A1:A5 C2"; throws on a bad range. */
function normaliseSqref(ref: string): string {
  const parts = ref.trim().split(/\s+/).filter(Boolean);
  if (!parts.length) throw new Error("empty range");
  return parts.map((p) => encodeRange(decodeRange(p))).join(" ");
}

function validationXml(ws: Worksheet, v: DataValidation): string {
  let sqref: string;
  try {
    sqref = normaliseSqref(v.ref);
  } catch (e) {
    throw new Error(`${ws.name}: bad data validation range "${v.ref}": ${(e as Error).message}`);
  }
  const where = `${ws.name}!${sqref} data validation`;
  if (!VALIDATION_TYPES.has(v.type)) throw new Error(`${where}: unknown type "${v.type}"`);
  if (v.operator !== undefined && !OPERATORS.has(v.operator)) throw new Error(`${where}: unknown operator "${v.operator}"`);
  if (v.errorStyle !== undefined && !ERROR_STYLES.has(v.errorStyle)) throw new Error(`${where}: unknown errorStyle "${v.errorStyle}"`);
  const f1 = v.formula1?.replace(/^=/, "");
  const f2 = v.formula2?.replace(/^=/, "");
  if (v.type !== "any" && !f1) throw new Error(`${where}: formula1 is required for type ${v.type}`);
  const compares = !["any", "list", "custom"].includes(v.type);
  if (compares && (v.operator ?? "between").endsWith("etween") && !f2) throw new Error(`${where}: formula2 is required for ${v.operator ?? "between"}`);
  for (const [k, max] of [["promptTitle", 32], ["errorTitle", 32], ["prompt", 255], ["error", 255]] as const) {
    const s = v[k];
    if (s !== undefined && s.length > max) throw new Error(`${where}: ${k} longer than ${max} characters`);
  }
  if (f1 !== undefined && f1.length > 255) throw new Error(`${where}: formula1 longer than 255 characters`);
  let a = "";
  if (v.type !== "any") a += ` type="${v.type}"`;
  if (v.errorStyle !== undefined && v.errorStyle !== "stop") a += ` errorStyle="${v.errorStyle}"`;
  if (v.operator !== undefined && v.operator !== "between" && compares) a += ` operator="${v.operator}"`;
  if (v.allowBlank) a += ` allowBlank="1"`;
  if (v.hideDropDown) a += ` showDropDown="1"`;
  if (v.showInputMessage) a += ` showInputMessage="1"`;
  if (v.showErrorMessage) a += ` showErrorMessage="1"`;
  for (const k of ["errorTitle", "error", "promptTitle", "prompt"] as const) if (v[k] !== undefined) a += ` ${k}="${escapeAttr(v[k]!)}"`;
  a += ` sqref="${sqref}"`;
  let inner = "";
  if (f1 !== undefined && v.type !== "any") inner += `<formula1>${escapeText(f1)}</formula1>`;
  if (f2 !== undefined && compares) inner += `<formula2>${escapeText(f2)}</formula2>`;
  return inner ? `<dataValidation${a}>${inner}</dataValidation>` : `<dataValidation${a}/>`;
}

/** <row> elements for the given cells (row-major) and for rows that have settings but no cells. */
export function rowsXml(ws: Worksheet, cells: Cell[], rows: Iterable<[number, RowInfo]>, sst: SharedStrings | null, styles: StyleTable, date1904: boolean): string {
  const parts: string[] = [];
  cells = cells.filter((c) => !(c.value === null && c.formula === undefined && c.arrayRange === undefined && c.numFmt === undefined && c.style === undefined && c.styleName === undefined));
  const rowInfo = new Map(rows);
  const rowNums = [...new Set([...cells.map((c) => c.row), ...[...rowInfo].filter(([, r]) => rowAttrs(r, styles)).map(([n]) => n)])].sort((a, b) => a - b);
  let ci = 0;
  for (const rn of rowNums) {
    parts.push(`<row r="${rn}"${rowAttrs(rowInfo.get(rn), styles)}>`);
    for (; ci < cells.length && cells[ci].row === rn; ci++) parts.push(cellXml(ws, cells[ci], sst, styles, date1904));
    parts.push("</row>");
  }
  return parts.join("");
}

/** A cell's <hyperlink>, or "" if it has none. External targets are added to links (rId = position + 1). */
export function hyperlinkXml(ws: Worksheet, c: Cell, links: string[]): string {
  if (c.hyperlink === undefined) return "";
  let ref = c.address;
  if (c.hyperlinkRange !== undefined) {
    const r = decodeRange(c.hyperlinkRange);
    if (r.top !== c.row || r.left !== c.col) throw new Error(`${ws.name}!${c.address}: hyperlinkRange ${c.hyperlinkRange} must start at this cell`);
    ref = encodeRange(r);
  }
  let a = ` ref="${ref}"`;
  if (c.hyperlink.startsWith("#")) a += ` location="${escapeAttr(c.hyperlink.slice(1))}"`;
  else {
    links.push(c.hyperlink);
    a += ` r:id="rId${links.length}"`;
  }
  if (c.hyperlinkTooltip !== undefined) a += ` tooltip="${escapeAttr(c.hyperlinkTooltip)}"`;
  return `<hyperlink${a}/>`;
}

/** Marks where <sheetData> goes in a sheet split around it. */
export const SHEET_DATA = "\u0000";

/**
 * Everything in a worksheet part except its rows: the whole <worksheet> with SHEET_DATA where
 * the <row> elements go. dimension is left out when undefined (a streamed sheet does not know it).
 */
export function sheetFrame(
  ws: Worksheet,
  o: { src?: SheetSource; styles: StyleTable; dimension?: string; hyperlinks: string; links: number; notes: boolean; rowDepth?: number; tables?: number; drawing?: boolean },
): { xml: string; kept?: RelMap } {
  const { src } = o;
  // Relationship ids: links, then the notes' two, then tables, then the drawing, then kept parts.
  const tableBase = o.links + (o.notes ? 2 : 0);
  const tables = o.tables ?? 0;
  const keptBase = tableBase + tables + (o.drawing ? 1 : 0);
  const gen: Record<string, string> = {
    ...settingsXml({ ws, root: src?.root }, (e) => serialize(e, src?.ns ?? new Map())),
    dimension: o.dimension ? `<dimension ref="${o.dimension}"/>` : "",
    sheetViews: sheetViewsXml(ws, src),
    sheetFormatPr: ((el) => (el ? serialize(el, src?.ns ?? new Map()) : ""))(
      sheetFormatPr(ws, src?.carried.find((c) => c.el.name === "sheetFormatPr")?.el, o.rowDepth),
    ),
    cols: colsXml(ws, o.styles),
    sheetData: `<sheetData>${SHEET_DATA}</sheetData>`,
    autoFilter: ws.autoFilter ? (checkAutoFilter(ws.name, ws.autoFilter, ws.tables), autoFilterXml(ws.autoFilter, src?.ns ?? new Map())) : "",
    mergeCells: ws.merges.length ? `<mergeCells count="${ws.merges.length}">${ws.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : "",
    conditionalFormatting: conditionalFormatsXml(ws.name, ws.conditionalFormats, (s) => o.styles.dxfFor(s), (el) => serialize(el, src?.ns ?? new Map())),
    dataValidations: ws.validations.length
      ? `<dataValidations count="${ws.validations.length}">${ws.validations.map((v) => validationXml(ws, v)).join("")}</dataValidations>`
      : "",
    hyperlinks: o.hyperlinks ? `<hyperlinks>${o.hyperlinks}</hyperlinks>` : "",
    drawing: o.drawing ? `<drawing r:id="rId${tableBase + tables + 1}"/>` : "",
    legacyDrawing: o.notes ? `<legacyDrawing r:id="rId${o.links + 2}"/>` : "",
    tableParts: tables
      ? `<tableParts count="${tables}">${Array.from({ length: tables }, (_, j) => `<tablePart r:id="rId${tableBase + j + 1}"/>`).join("")}</tableParts>`
      : "",
  };
  let kept: RelMap | undefined;
  let keptXml = new Map<number, string>();
  if (src) {
    kept = new RelMap(src.pkg, src.rels, keptBase + 1);
    // The source's VML drawing holds its note boxes; we draw ours. Without notes it may hold form controls: keep it.
    const carried = src.carried.filter(
      (c) => c.el.name !== "sheetFormatPr" && !(c.el.name === "legacyDrawing" && (o.notes || src.hadNotes)),
    );
    keptXml = carriedXml(carried, src.ns, kept.map);
  }
  const xml =
    HEAD +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"${src ? rootAttrs(src.root) : ""}>` +
    inOrder(SHEET_ORDER, gen, keptXml) +
    `</worksheet>`;
  return { xml, kept };
}

function sheetXml(ws: Worksheet, sst: SharedStrings, styles: StyleTable, date1904: boolean, drawing: boolean): SheetOut {
  const all = ws.cells();
  const links: string[] = [];
  const hyperlinks = all.map((c) => hyperlinkXml(ws, c, links)).join("");
  const notes = all.filter((c) => c.note !== undefined);
  const { xml, kept } = sheetFrame(ws, {
    src: sheetSources.get(ws), styles, dimension: ws.dimension ?? "A1", hyperlinks, links: links.length, notes: notes.length > 0, tables: ws.tables.length, drawing,
  });
  // A function replacement, so "$" in the rows is not read as a pattern.
  return { xml: xml.replace(SHEET_DATA, () => rowsXml(ws, all, ws.rows, sst, styles, date1904)), links, notes, kept };
}

export function commentsXml(ws: Worksheet, notes: Cell[]): string {
  const authors: string[] = [];
  const items = notes.map((c) => {
    const n = c.note!;
    if (typeof n.text !== "string") throw new Error(`${ws.name}!${c.address}: note text must be a string`);
    if (n.text.length > 32767) throw new Error(`${ws.name}!${c.address}: note longer than 32767 characters`);
    const author = n.author ?? "";
    let id = authors.indexOf(author);
    if (id < 0) id = authors.push(author) - 1;
    const space = /^\s|\s$|\n/.test(n.text) ? ' xml:space="preserve"' : "";
    // one run rather than bare <t>: both are valid, but some readers (exceljs) only see runs
    return `<comment ref="${c.address}" authorId="${id}"><text><r><t${space}>${escapeText(n.text)}</t></r></text></comment>`;
  });
  return (
    HEAD +
    `<comments xmlns="${NS_MAIN}"><authors>${authors.map((a) => `<author>${escapeText(a)}</author>`).join("")}</authors>` +
    `<commentList>${items.join("")}</commentList></comments>`
  );
}

/**
 * The VML drawing Excel needs to show note boxes. Each sheet gets its own block of shape ids
 * (1024 per block, block n+1 for sheet n) so ids never clash across sheets.
 */
export function notesVml(sheetIndex: number, notes: Cell[]): string {
  const block = sheetIndex + 1;
  const shapes = notes.map((c, j) => {
    const r0 = c.row - 1, c0 = c.col - 1;
    // Anchor: left col, offset, top row, offset, right col, offset, bottom row, offset — a box to the right of the cell.
    const top = Math.max(r0 - 1, 0);
    const anchor = `${c0 + 1}, 15, ${top}, 10, ${c0 + 3}, 15, ${top + 4}, 4`;
    return (
      `<v:shape id="_x0000_s${block * 1024 + j + 1}" type="#_x0000_t202" ` +
      `style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:${j + 1};visibility:hidden" ` +
      `fillcolor="#ffffe1" o:insetmode="auto">` +
      `<v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/>` +
      `<v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>` +
      `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${anchor}</x:Anchor>` +
      `<x:AutoFill>False</x:AutoFill><x:Row>${r0}</x:Row><x:Column>${c0}</x:Column></x:ClientData></v:shape>`
    );
  });
  return (
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel">` +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>` +
    `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">` +
    `<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>` +
    shapes.join("") +
    `</xml>`
  );
}

/**
 * The runs to write for a cell's rich text, or undefined to write it plain. Empty runs are dropped,
 * and run fonts are completed from the cell's font, as Excel writes them, so the result does not
 * depend on how a reader fills in missing properties.
 */
function richRuns(c: Cell, defaultFont: Font): TextRun[] | undefined {
  const runs = c.richText?.filter((r) => r.text !== "");
  if (!runs?.length) return undefined;
  const cellFont = { ...defaultFont, ...c.style?.font };
  return runs.map((r) => (r.font ? { text: r.text, font: { ...cellFont, ...r.font } } : { text: r.text }));
}

/** t="array" and its range for an array formula, checked; "" for an ordinary one. */
function arrayAttrs(ws: Worksheet, c: Cell): string {
  if (c.arrayRange === undefined) return "";
  let range: Range;
  try {
    range = decodeRange(c.arrayRange);
  } catch {
    throw new Error(`${ws.name}!${c.address}: bad arrayRange "${c.arrayRange}"`);
  }
  if (range.top !== c.row || range.left !== c.col) throw new Error(`${ws.name}!${c.address}: arrayRange ${c.arrayRange} must start at the formula's cell`);
  return ` t="array" ref="${encodeRange(range)}"`;
}

/** A <c>; strings go to sst, or inline (t="inlineStr") when sst is null. */
function cellXml(ws: Worksheet, c: Cell, sst: SharedStrings | null, styles: StyleTable, date1904: boolean): string {
  let fmt = c.numFmt;
  const v = c.value;
  if (v instanceof Date && fmt === undefined) {
    fmt = v.getTime() % 86400000 === 0 ? DATE_FMT : DATETIME_FMT;
  }
  const s = styles.xfFor(fmt, c.style, c.styleName);
  const sAttr = s ? ` s="${s}"` : "";
  const r = c.address;
  const f = c.formula !== undefined ? `<f${arrayAttrs(ws, c)}>${escapeText(c.formula)}</f>` : "";
  if (c.arrayRange !== undefined && c.formula === undefined) throw new Error(`${ws.name}!${r}: arrayRange needs a formula`);
  if (v === null) return f ? `<c r="${r}"${sAttr}>${f}</c>` : `<c r="${r}"${sAttr}/>`;
  if (typeof v === "number") {
    if (!Number.isFinite(v)) throw new Error(`${ws.name}!${r}: cannot store ${v} in a cell`);
    return `<c r="${r}"${sAttr}>${f}<v>${numStr(v)}</v></c>`;
  }
  if (typeof v === "string") {
    if (v.length > 32767) throw new Error(`${ws.name}!${r}: text longer than 32767 characters`);
    if (f) return `<c r="${r}"${sAttr} t="str">${f}<v>${escapeText(v)}</v></c>`;
    const runs = richRuns(c, styles.defaultFont);
    if (!sst) return `<c r="${r}"${sAttr} t="inlineStr"><is>${stringItem(v, runs)}</is></c>`;
    return `<c r="${r}"${sAttr} t="s"><v>${sst.id(v, runs)}</v></c>`;
  }
  if (typeof v === "boolean") return `<c r="${r}"${sAttr} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
  if (v instanceof Date) {
    if (dateToSerial(v, date1904) < 0) throw new Error(`${ws.name}!${r}: date before ${date1904 ? 1904 : 1900} cannot be stored`);
    return `<c r="${r}"${sAttr}>${f}<v>${numStr(dateToSerial(v, date1904))}</v></c>`;
  }
  if (v instanceof CellError) return `<c r="${r}"${sAttr} t="e">${f}<v>${escapeText(v.code)}</v></c>`;
  throw new Error(`${ws.name}!${r}: unsupported value ${String(v)}`);
}

/**
 * The names to write: wb.names, with each sheet's hidden _xlnm._FilterDatabase following its
 * autoFilter (updated in place, added when missing, dropped when the sheet has no filter).
 */
function namesToWrite(wb: Workbook): DefinedName[] {
  const filtered = new Map(wb.sheets.filter((s) => s.autoFilter).map((s) => [s.name.toLowerCase(), s]));
  const done = new Set<string>();
  const out: DefinedName[] = [];
  for (const n of wb.names) {
    if (n.name.toLowerCase() !== FILTER_DATABASE.toLowerCase() || n.sheet === undefined) {
      out.push(n);
      continue;
    }
    const k = n.sheet.toLowerCase();
    const ws = filtered.get(k);
    if (!ws || done.has(k)) continue;
    done.add(k);
    // The text read stays when it names the same range (openpyxl quotes every sheet name).
    const ref = filterDatabaseRef(ws.name, ws.autoFilter!);
    out.push(sameRef(n.ref, ref) ? n : { ...n, ref });
  }
  for (const [k, ws] of filtered) if (!done.has(k)) out.push({ name: FILTER_DATABASE, sheet: ws.name, hidden: true, ref: filterDatabaseRef(ws.name, ws.autoFilter!) });
  return out;
}

/** Two "Sheet!$A$1:$B$2" references to the same cells, however the sheet name is quoted. */
function sameRef(a: string, b: string): boolean {
  const norm = (s: string) => {
    const i = s.lastIndexOf("!");
    if (i < 0) return s;
    let sheet = s.slice(0, i).replace(/^=/, "");
    if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    try {
      return `${sheet.toLowerCase()}!${encodeRange(decodeRange(s.slice(i + 1).replace(/\$/g, "")))}`;
    } catch {
      return s;
    }
  };
  return norm(a) === norm(b);
}

function definedNamesXml(wb: Workbook): string {
  const names = namesToWrite(wb);
  if (!names.length) return "";
  const seen = new Set<string>();
  const items = names.map((n) => {
    if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(n.name) || /^[A-Za-z]{1,3}\d+$/.test(n.name) || /^[rRcC]$/.test(n.name))
      throw new Error(`bad defined name: "${n.name}"`);
    let a = ` name="${escapeAttr(n.name)}"`;
    if (n.sheet !== undefined) {
      const i = wb.sheets.findIndex((s) => s.name.toLowerCase() === n.sheet!.toLowerCase());
      if (i < 0) throw new Error(`defined name ${n.name}: no sheet "${n.sheet}"`);
      a += ` localSheetId="${i}"`;
    }
    const k = `${n.name.toLowerCase()}|${a.includes("localSheetId") ? n.sheet!.toLowerCase() : ""}`;
    if (seen.has(k)) throw new Error(`duplicate defined name: "${n.name}"`);
    seen.add(k);
    if (n.hidden) a += ` hidden="1"`;
    if (n.comment !== undefined) a += ` comment="${escapeAttr(n.comment)}"`;
    return `<definedName${a}>${escapeText(n.ref.replace(/^=/, ""))}</definedName>`;
  });
  return `<definedNames>${items.join("")}</definedNames>`;
}

/** Shortest decimal text that round-trips, which is what JS gives us. */
function numStr(n: number): string {
  return Object.is(n, -0) ? "0" : String(n);
}

const CT = "application/vnd.openxmlformats-officedocument";
/** Workbook relationships nothing in workbook.xml points at but that still belong to the file. */
const KEEP_BOOK_RELS = new Set(["theme", "connections", "customXml"]);

export function checkSheets(wb: Workbook) {
  if (wb.sheets.length === 0) throw new Error("a workbook needs at least one sheet");
  if (wb.sheets.every((ws) => ws.state)) throw new Error("a workbook needs at least one visible sheet");
  for (const ws of wb.sheets)
    if (ws.state !== undefined && ws.state !== "hidden" && ws.state !== "veryHidden") throw new Error(`${ws.name}: bad state "${ws.state}"`);
}

/** A sheet's tables as parts: their .rels entries in the sheet's relationships, and the parts. */
export function tableParts(
  wb: Workbook, ws: Worksheet, firstId: number, counter: { n: number }, headerCell: (row: number, col: number) => CellValue | undefined,
): { rels: string[]; files: [string, string][]; linked: { path: string; src: TableSource }[] } {
  const rels: string[] = [];
  const files: [string, string][] = [];
  const linked: { path: string; src: TableSource }[] = [];
  ws.tables.forEach((t, j) => {
    const k = ++counter.n;
    const path = `xl/tables/table${k}.xml`;
    const { xml, src } = tableXml(ws, t, k, columnNames(ws, t, headerCell), wb);
    rels.push(`<Relationship Id="rId${firstId + j}" Type="${REL}/table" Target="../tables/table${k}.xml"/>`);
    files.push([path, xml]);
    if (src) linked.push({ path, src });
  });
  return { rels, files, linked };
}

/** A sheet's drawing as a part, linked from the sheet as relationship `id`. */
export function drawingPart(ws: Worksheet, media: MediaPool, counter: { n: number }): { out: DrawingOut; path: string; rel: (id: number) => string } | undefined {
  const out = drawingXml(ws, ws.pictures, media);
  if (!out) return undefined;
  const k = ++counter.n;
  return { out, path: `xl/drawings/drawing${k}.xml`, rel: (id) => `<Relationship Id="rId${id}" Type="${REL}/drawing" Target="../drawings/drawing${k}.xml"/>` };
}

export async function writeWorkbook(wb: Workbook): Promise<Uint8Array> {
  checkSheets(wb);
  checkTables(wb);
  const tableCount = { n: 0 };
  const tablePaths: string[] = [];
  const media = new MediaPool();
  const drawingCount = { n: 0 };
  const drawings: { path: string; out: DrawingOut }[] = [];
  const linkedTables: { path: string; src: TableSource }[] = [];
  const book = bookSources.get(wb);
  const sst = new SharedStrings();
  const styles = new StyleTable(wb.defaultFont ?? DEFAULT_FONT, book?.styles, wb.cellStyles);
  const enc = new TextEncoder();
  const files: [string, string][] = [];
  const sheetFiles: [string, string][] = [];
  const noteSheets: number[] = [];
  const sheetKept: { path: string; kept: RelMap; rels: string[] }[] = [];
  /** Chartsheets are copied as they were read. */
  const chartsheets = new Map<number, SheetSource>();
  wb.sheets.forEach((ws, i) => {
    const src = sheetSources.get(ws);
    if (src?.chartsheet) {
      chartsheets.set(i, src);
      return;
    }
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    const dp = drawingPart(ws, media, drawingCount);
    const { xml, links, notes, kept } = sheetXml(ws, sst, styles, wb.date1904, !!dp);
    sheetFiles.push([path, xml]);
    const rels = links.map((t, j) => `<Relationship Id="rId${j + 1}" Type="${REL}/hyperlink" Target="${escapeAttr(t)}" TargetMode="External"/>`);
    if (notes.length) {
      noteSheets.push(i + 1);
      rels.push(
        `<Relationship Id="rId${links.length + 1}" Type="${REL}/comments" Target="../comments${i + 1}.xml"/>`,
        `<Relationship Id="rId${links.length + 2}" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing${i + 1}.vml"/>`,
      );
      sheetFiles.push([`xl/comments${i + 1}.xml`, commentsXml(ws, notes)], [`xl/drawings/vmlDrawing${i + 1}.vml`, notesVml(i, notes)]);
    }
    const tp = tableParts(wb, ws, rels.length + 1, tableCount, (r, c) => ws.getCell(r, c)?.value);
    rels.push(...tp.rels);
    sheetFiles.push(...tp.files);
    tablePaths.push(...tp.files.map(([p]) => p));
    linkedTables.push(...tp.linked);
    if (dp) {
      rels.push(dp.rel(rels.length + 1));
      drawings.push({ path: dp.path, out: dp.out });
    }
    // Kept relationships are added once the parts they point at have been copied (below).
    if (kept?.used.length) sheetKept.push({ path, kept, rels });
    else if (rels.length) sheetFiles.push([`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, relsXml(rels)]);
  });

  const n = wb.sheets.length;
  const wbKept = book ? new RelMap(book.pkg, book.wbRels, n + 3) : undefined;
  const keptBook = book ? carriedXml(book.carried.map((c) => (c.el.name === "bookViews" ? { ...c, el: fixBookViews(c.el, n) } : c)), book.ns, wbKept!.map) : new Map<number, string>();
  if (book) for (const [id, r] of book.wbRels) if (!r.external && KEEP_BOOK_RELS.has(relType(r.type))) wbKept!.keep(id);
  const rootKept = book ? new RelMap(book.pkg, book.rootRels, 3) : undefined;
  // The workbook and both property parts are ours; other package-level parts (custom properties, thumbnails) are copied.
  if (book)
    for (const [id, r] of book.rootRels) {
      const t = relType(r.type);
      if (t === "officeDocument" || t === "extended-properties" || t === "core-properties") continue;
      rootKept!.keep(id);
    }

  // Everything we generate; copied parts must not land on these names.
  const reserved = new Set(
    ["[Content_Types].xml", "_rels/.rels", "docProps/app.xml", "docProps/core.xml", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/sharedStrings.xml"]
      .concat(sheetFiles.map(([p]) => p), sheetKept.map(({ path }) => path.replace("worksheets/", "worksheets/_rels/") + ".rels"))
      .concat(linkedTables.map(({ path }) => relsPath(path)))
      .concat(drawings.flatMap(({ path }) => [path, relsPath(path)]), [...media.parts.keys()])
      .map((p) => p.toLowerCase()),
  );
  const copier = new PartCopier(reserved);
  // Parts a table links to (a query table) are copied; the table's own .rels is ours.
  for (const { path, src } of linkedTables) {
    const map = new RelMap(src.pkg, src.rels, 1);
    for (const id of src.rels.keys()) map.keep(id);
    sheetFiles.push([relsPath(path), relsXml(copier.relsXml(path, map))]);
  }
  for (const { path, out } of drawings) {
    const items = out.rels.concat(out.kept ? copier.relsXml(path, out.kept) : []);
    sheetFiles.push([path, out.xml]);
    if (items.length) sheetFiles.push([relsPath(path), relsXml(items)]);
  }
  for (const { path, kept, rels } of sheetKept) sheetFiles.push([path.replace("worksheets/", "worksheets/_rels/") + ".rels", relsXml(rels.concat(copier.relsXml(path, kept)))]);
  const chartPaths = new Map<number, string>();
  for (const [i, src] of chartsheets) {
    const out = copier.copy(src.pkg, src.chartsheet!);
    if (out) chartPaths.set(i, out);
  }
  const wbRelsKept = wbKept ? copier.relsXml("xl/workbook.xml", wbKept) : [];
  const rootRelsKept = rootKept ? copier.relsXml("", rootKept) : [];

  files.push(
    ...bookFiles(wb, {
      book,
      sst: sst.list.length > 0,
      noteSheets,
      tables: tablePaths,
      drawings: drawings.map(({ path }) => path),
      mediaTypes: media.types,
      chartsheets: (i) => chartsheets.has(i),
      chartPath: (i) => chartPaths.get(i),
      contentTypes: (defaults) => copier.contentTypes(defaults),
      keptBook,
      wbRelsKept,
      rootRelsKept,
      rootKept: rootKept?.used.length ?? 0,
    }),
  );
  // Styles and shared text before the sheets: a reader going through the ZIP in order (exceljs's
  // streaming reader) then has them when it reaches the rows.
  files.push(["xl/styles.xml", styles.toXml()]);
  if (sst.list.length) files.push(["xl/sharedStrings.xml", sst.toXml()]);
  files.push(...sheetFiles);
  const entries: ZipEntry[] = files.map(([name, xml]) => ({ name, data: enc.encode(xml) }));
  for (const [name, data] of media.parts) entries.push({ name, data });
  for (const [name, p] of copier.parts) entries.push({ name, data: p.data });
  return writeZip(entries);
}

export interface BookParts {
  book?: BookSource;
  sst: boolean;
  /** 1-based numbers of the sheets that have notes. */
  noteSheets: number[];
  /** Paths of the table parts. */
  tables?: string[];
  /** Paths of the drawing parts, and the content types of the images they show (by extension). */
  drawings?: string[];
  mediaTypes?: Map<string, string>;
  chartsheets?: (i: number) => boolean;
  chartPath?: (i: number) => string | undefined;
  /** Content types of copied parts; may add Default entries. */
  contentTypes?: (defaults: Map<string, string>) => string;
  keptBook?: Map<number, string>;
  wbRelsKept?: string[];
  rootRelsKept?: string[];
  rootKept?: number;
}

/** The package and workbook parts around the sheets: content types, relationships, workbook.xml, doc properties. */
export function bookFiles(wb: Workbook, o: BookParts): [string, string][] {
  const { book, sst, noteSheets } = o;
  const isChart = o.chartsheets ?? (() => false);
  const keptBook = o.keptBook ?? new Map<number, string>();
  const wbRelsKept = o.wbRelsKept ?? [];
  const rootRelsKept = o.rootRelsKept ?? [];
  checkProperties(wb.properties);
  const n = wb.sheets.length;
  const files: [string, string][] = [];
  const defaults = new Map([
    ["rels", "application/vnd.openxmlformats-package.relationships+xml"],
    ["xml", "application/xml"],
  ]);
  if (noteSheets.length) defaults.set("vml", `${CT}.vmlDrawing`);
  for (const [e, t] of o.mediaTypes ?? []) defaults.set(e, t);
  const sheetOverrides = wb.sheets
    .map((_, i) => (isChart(i) ? "" : `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/>`))
    .join("");
  const copiedTypes = o.contentTypes?.(defaults) ?? "";
  const ct =
    HEAD +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    [...defaults].map(([e, t]) => `<Default Extension="${escapeAttr(e)}" ContentType="${escapeAttr(t)}"/>`).join("") +
    `<Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/>` +
    sheetOverrides +
    noteSheets.map((k) => `<Override PartName="/xl/comments${k}.xml" ContentType="${CT}.spreadsheetml.comments+xml"/>`).join("") +
    (o.tables ?? []).map((p) => `<Override PartName="/${p}" ContentType="${CT}.spreadsheetml.table+xml"/>`).join("") +
    (o.drawings ?? []).map((p) => `<Override PartName="/${p}" ContentType="${CT}.drawing+xml"/>`).join("") +
    `<Override PartName="/xl/styles.xml" ContentType="${CT}.spreadsheetml.styles+xml"/>` +
    (sst ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.spreadsheetml.sharedStrings+xml"/>` : "") +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
    `<Override PartName="/docProps/app.xml" ContentType="${CT}.extended-properties+xml"/>` +
    copiedTypes.replace(/<Default [^>]*>/g, "") +
    `</Types>`;
  files.push(["[Content_Types].xml", ct]);
  files.push([
    "_rels/.rels",
    relsXml([
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`,
      `<Relationship Id="rId2" Type="${REL}/extended-properties" Target="docProps/app.xml"/>`,
      `<Relationship Id="rId${3 + (o.rootKept ?? 0)}" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>`,
      ...rootRelsKept,
    ]),
  ]);
  files.push(["docProps/core.xml", HEAD + coreXml(wb.properties)]);
  // app.xml lists sheet names; a copy from the source could disagree with the sheets we write, so it is always ours.
  files.push([
    "docProps/app.xml",
    HEAD +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">${appXml(wb.properties)}<Application>Microsoft Excel</Application></Properties>`,
  ]);
  const sheetsXml =
    `<sheets>` +
    wb.sheets
      .map((ws, i) => `<sheet name="${escapeAttr(ws.name)}" sheetId="${i + 1}"${ws.state ? ` state="${ws.state}"` : ""} r:id="rId${i + 1}"/>`)
      .join("") +
    `</sheets>`;
  let pr = wb.date1904 ? ` date1904="1"` : "";
  if (book?.workbookPr) for (const k in book.workbookPr.attrs) if (k !== "date1904") pr += ` ${k}="${escA(book.workbookPr.attrs[k])}"`;
  files.push([
    "xl/workbook.xml",
    HEAD +
      `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}"${book ? rootAttrs(book.root) : ""}>` +
      inOrder(BOOK_ORDER, { workbookPr: pr ? `<workbookPr${pr}/>` : "", sheets: sheetsXml, definedNames: definedNamesXml(wb) }, keptBook) +
      `</workbook>`,
  ]);
  files.push([
    "xl/_rels/workbook.xml.rels",
    relsXml([
      ...wb.sheets.map((_, i) =>
        isChart(i)
          ? `<Relationship Id="rId${i + 1}" Type="${REL}/chartsheet" Target="${escapeAttr(relative("xl/workbook.xml", o.chartPath?.(i) ?? "chartsheets/missing.xml"))}"/>`
          : `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
      ),
      `<Relationship Id="rId${n + 1}" Type="${REL}/styles" Target="styles.xml"/>`,
      ...(sst ? [`<Relationship Id="rId${n + 2}" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`] : []),
      ...wbRelsKept,
    ]),
  ]);
  return files;
}

export const relsXml = (items: string[]) => HEAD + `<Relationships xmlns="${NS_PKG_REL}">${items.join("")}</Relationships>`;

/** Sheet indexes in the source's workbook view must still point at a sheet. */
function fixBookViews(el: XmlElement, n: number): XmlElement {
  const children = el.children.map((c) => {
    if (typeof c === "string" || c.name !== "workbookView") return c;
    const attrs = { ...c.attrs };
    for (const k of ["activeTab", "firstSheet"]) if (attrs[k] !== undefined && Number(attrs[k]) >= n) delete attrs[k];
    return { ...c, attrs };
  });
  return { ...el, children };
}
