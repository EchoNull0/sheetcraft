import { CellError, type Cell, type TextRun, type ColumnInfo, type DataValidation, type RowInfo, type Workbook, type Worksheet } from "./workbook.js";
import { decodeRange, encodeAddress, encodeRange } from "./address.js";
import { escapeAttr, escapeText, kids, type XmlElement } from "./xml.js";
import { builtinId, dateToSerial } from "./numfmt.js";
import { writeZip, type ZipEntry } from "./zip.js";
import { DEFAULT_FONT, alignmentXml, borderXml, fillXml, fontXml, protectionXml, runPropsXml, stableKey, type Font, type NamedStyle, type Style } from "./styles.js";
import {
  BOOK_ORDER, PartCopier, RelMap, SHEET_ORDER, STYLE_ORDER, bookSources, carriedXml, escA, nsOf, relType, relative, rootAttrs, serialize, sheetSources,
  type Carried, type SheetSource,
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
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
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

class StyleTable {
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
  /** cellXfs; xf 0 is the default (General, no style). */
  readonly xfs = new Pool([`<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`]);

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
    };
    const src = this.source;
    const kept = src ? carriedXml(src.parts, nsOf(src.root)) : new Map<number, string>();
    return HEAD + `<styleSheet xmlns="${NS_MAIN}"${src ? rootAttrs(src.root, []) : ""}>` + inOrder(STYLE_ORDER, gen, kept) + `</styleSheet>`;
  }
}

class SharedStrings {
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
      this.list.push(runs ? runs.map((r) => `<r>${r.font ? runPropsXml(r.font) : ""}${tXml(r.text)}</r>`).join("") : tXml(s));
      this.index.set(k, i);
    }
    return i;
  }
  toXml(): string {
    const items = this.list.map((s) => `<si>${s}</si>`).join("");
    return HEAD + `<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.list.length}">${items}</sst>`;
  }
}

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

function rowAttrs(info: RowInfo | undefined): string {
  if (!info) return "";
  let a = "";
  if (info.height !== undefined) a += ` ht="${fmtNum(info.height, "row height")}" customHeight="1"`;
  if (info.hidden) a += ` hidden="1"`;
  a += outlineAttrs(info, "row");
  return a;
}

function outlineAttrs(info: RowInfo | ColumnInfo, what: string): string {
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
function sheetFormatPr(ws: Worksheet, src: XmlElement | undefined): XmlElement | undefined {
  const { row, col } = outlineDepth(ws);
  if (!src && !row && !col) return undefined;
  const attrs: Record<string, string> = { ...(src?.attrs ?? { defaultRowHeight: "15" }) };
  delete attrs.outlineLevelRow;
  delete attrs.outlineLevelCol;
  if (row) attrs.outlineLevelRow = String(row);
  if (col) attrs.outlineLevelCol = String(col);
  return { name: "sheetFormatPr", qname: src?.qname ?? "sheetFormatPr", attrs, children: src?.children ?? [] };
}

function colsXml(ws: Worksheet): string {
  const cols = [...ws.columns].filter(([, c]) => c.width !== undefined || c.hidden || outlineAttrs(c, "column")).sort(([a], [b]) => a - b);
  if (!cols.length) return "";
  // Neighbouring columns with the same settings share one <col min max>.
  const groups: { min: number; max: number; c: (typeof cols)[number][1] }[] = [];
  for (const [n, c] of cols) {
    const g = groups[groups.length - 1];
    if (g && g.max === n - 1 && g.c.width === c.width && !!g.c.hidden === !!c.hidden && outlineAttrs(g.c, "column") === outlineAttrs(c, "column")) g.max = n;
    else groups.push({ min: n, max: n, c });
  }
  const items = groups.map(({ min, max, c }) => {
    let a = ` min="${min}" max="${max}"`;
    // Excel needs a width on every <col>; 8.43 is its default column width.
    a += ` width="${c.width !== undefined ? fmtNum(c.width, "column width") : "8.43"}"`;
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
  if (!v && !frozen) return "";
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
  if (!v) return `<sheetViews><sheetView workbookViewId="0">${inner}</sheetView></sheetViews>`;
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
  let a = "";
  for (const k in v.attrs) a += ` ${k}="${escA(v.attrs[k])}"`;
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

function sheetXml(ws: Worksheet, sst: SharedStrings, styles: StyleTable, date1904: boolean): SheetOut {
  const parts: string[] = [];
  const links: string[] = [];
  const hyperlinks: string[] = [];
  const cells = ws.cells().filter((c) => !(c.value === null && c.formula === undefined && c.numFmt === undefined && c.style === undefined && c.styleName === undefined));
  // Rows with settings but no cells still need a <row>.
  const rowNums = [...new Set([...cells.map((c) => c.row), ...[...ws.rows].filter(([, r]) => rowAttrs(r)).map(([n]) => n)])].sort((a, b) => a - b);
  let ci = 0;
  for (const rn of rowNums) {
    parts.push(`<row r="${rn}"${rowAttrs(ws.rows.get(rn))}>`);
    for (; ci < cells.length && cells[ci].row === rn; ci++) parts.push(cellXml(ws, cells[ci], sst, styles, date1904));
    parts.push("</row>");
  }
  for (const c of ws.cells()) {
    if (c.hyperlink === undefined) continue;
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
    hyperlinks.push(`<hyperlink${a}/>`);
  }
  const notes = ws.cells().filter((c) => c.note !== undefined);
  const src = sheetSources.get(ws);
  const gen: Record<string, string> = {
    dimension: `<dimension ref="${ws.dimension ?? "A1"}"/>`,
    sheetViews: sheetViewsXml(ws, src),
    sheetFormatPr: ((el) => (el ? serialize(el, src?.ns ?? new Map()) : ""))(
      sheetFormatPr(ws, src?.carried.find((c) => c.el.name === "sheetFormatPr")?.el),
    ),
    cols: colsXml(ws),
    sheetData: `<sheetData>${parts.join("")}</sheetData>`,
    mergeCells: ws.merges.length ? `<mergeCells count="${ws.merges.length}">${ws.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : "",
    dataValidations: ws.validations.length
      ? `<dataValidations count="${ws.validations.length}">${ws.validations.map((v) => validationXml(ws, v)).join("")}</dataValidations>`
      : "",
    hyperlinks: hyperlinks.length ? `<hyperlinks>${hyperlinks.join("")}</hyperlinks>` : "",
    legacyDrawing: notes.length ? `<legacyDrawing r:id="rId${links.length + 2}"/>` : "",
  };
  let kept: RelMap | undefined;
  let keptXml = new Map<number, string>();
  if (src) {
    kept = new RelMap(src.pkg, src.rels, links.length + (notes.length ? 2 : 0) + 1);
    // The source's VML drawing holds its note boxes; we draw ours. Without notes it may hold form controls: keep it.
    const carried = src.carried.filter(
      (c) => c.el.name !== "sheetFormatPr" && !(c.el.name === "legacyDrawing" && (notes.length || src.hadNotes)),
    );
    keptXml = carriedXml(carried, src.ns, kept.map);
  }
  const xml =
    HEAD +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"${src ? rootAttrs(src.root) : ""}>` +
    inOrder(SHEET_ORDER, gen, keptXml) +
    `</worksheet>`;
  return { xml, links, notes, kept };
}

function commentsXml(ws: Worksheet, notes: Cell[]): string {
  const authors: string[] = [];
  const items = notes.map((c) => {
    const n = c.note!;
    if (typeof n.text !== "string") throw new Error(`${ws.name}!${c.address}: note text must be a string`);
    if (n.text.length > 32767) throw new Error(`${ws.name}!${c.address}: note longer than 32767 characters`);
    const author = n.author ?? "";
    let id = authors.indexOf(author);
    if (id < 0) id = authors.push(author) - 1;
    const space = /^\s|\s$|\n/.test(n.text) ? ' xml:space="preserve"' : "";
    return `<comment ref="${c.address}" authorId="${id}"><text><t${space}>${escapeText(n.text)}</t></text></comment>`;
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
function notesVml(sheetIndex: number, notes: Cell[]): string {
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

function cellXml(ws: Worksheet, c: Cell, sst: SharedStrings, styles: StyleTable, date1904: boolean): string {
  let fmt = c.numFmt;
  const v = c.value;
  if (v instanceof Date && fmt === undefined) {
    fmt = v.getTime() % 86400000 === 0 ? DATE_FMT : DATETIME_FMT;
  }
  const s = styles.xfFor(fmt, c.style, c.styleName);
  const sAttr = s ? ` s="${s}"` : "";
  const f = c.formula !== undefined ? `<f>${escapeText(c.formula)}</f>` : "";
  const r = c.address;
  if (v === null) return f ? `<c r="${r}"${sAttr}>${f}</c>` : `<c r="${r}"${sAttr}/>`;
  if (typeof v === "number") {
    if (!Number.isFinite(v)) throw new Error(`${ws.name}!${r}: cannot store ${v} in a cell`);
    return `<c r="${r}"${sAttr}>${f}<v>${numStr(v)}</v></c>`;
  }
  if (typeof v === "string") {
    if (v.length > 32767) throw new Error(`${ws.name}!${r}: text longer than 32767 characters`);
    if (f) return `<c r="${r}"${sAttr} t="str">${f}<v>${escapeText(v)}</v></c>`;
    return `<c r="${r}"${sAttr} t="s"><v>${sst.id(v, richRuns(c, styles.defaultFont))}</v></c>`;
  }
  if (typeof v === "boolean") return `<c r="${r}"${sAttr} t="b">${f}<v>${v ? 1 : 0}</v></c>`;
  if (v instanceof Date) {
    if (dateToSerial(v, date1904) < 0) throw new Error(`${ws.name}!${r}: date before ${date1904 ? 1904 : 1900} cannot be stored`);
    return `<c r="${r}"${sAttr}>${f}<v>${numStr(dateToSerial(v, date1904))}</v></c>`;
  }
  if (v instanceof CellError) return `<c r="${r}"${sAttr} t="e">${f}<v>${escapeText(v.code)}</v></c>`;
  throw new Error(`${ws.name}!${r}: unsupported value ${String(v)}`);
}

function definedNamesXml(wb: Workbook): string {
  if (!wb.names.length) return "";
  const seen = new Set<string>();
  const items = wb.names.map((n) => {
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

export async function writeWorkbook(wb: Workbook): Promise<Uint8Array> {
  if (wb.sheets.length === 0) throw new Error("a workbook needs at least one sheet");
  if (wb.sheets.every((ws) => ws.state)) throw new Error("a workbook needs at least one visible sheet");
  for (const ws of wb.sheets)
    if (ws.state !== undefined && ws.state !== "hidden" && ws.state !== "veryHidden") throw new Error(`${ws.name}: bad state "${ws.state}"`);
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
    const { xml, links, notes, kept } = sheetXml(ws, sst, styles, wb.date1904);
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
    // Kept relationships are added once the parts they point at have been copied (below).
    if (kept?.used.length) sheetKept.push({ path, kept, rels });
    else if (rels.length) sheetFiles.push([`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, relsXml(rels)]);
  });

  const n = wb.sheets.length;
  const wbKept = book ? new RelMap(book.pkg, book.wbRels, n + 3) : undefined;
  const keptBook = book ? carriedXml(book.carried.map((c) => (c.el.name === "bookViews" ? { ...c, el: fixBookViews(c.el, n) } : c)), book.ns, wbKept!.map) : new Map<number, string>();
  if (book) for (const [id, r] of book.wbRels) if (!r.external && KEEP_BOOK_RELS.has(relType(r.type))) wbKept!.keep(id);
  const rootKept = book ? new RelMap(book.pkg, book.rootRels, 3) : undefined;
  let hasCore = false;
  if (book)
    for (const [id, r] of book.rootRels) {
      const t = relType(r.type);
      if (t === "officeDocument" || t === "extended-properties") continue;
      if (t === "core-properties") hasCore = true;
      rootKept!.keep(id);
    }

  // Everything we generate; copied parts must not land on these names.
  const reserved = new Set(
    ["[Content_Types].xml", "_rels/.rels", "docProps/app.xml", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/sharedStrings.xml"]
      .concat(hasCore ? [] : ["docProps/core.xml"])
      .concat(sheetFiles.map(([p]) => p), sheetKept.map(({ path }) => path.replace("worksheets/", "worksheets/_rels/") + ".rels"))
      .map((p) => p.toLowerCase()),
  );
  const copier = new PartCopier(reserved);
  for (const { path, kept, rels } of sheetKept) sheetFiles.push([path.replace("worksheets/", "worksheets/_rels/") + ".rels", relsXml(rels.concat(copier.relsXml(path, kept)))]);
  const chartPaths = new Map<number, string>();
  for (const [i, src] of chartsheets) {
    const out = copier.copy(src.pkg, src.chartsheet!);
    if (out) chartPaths.set(i, out);
  }
  const wbRelsKept = wbKept ? copier.relsXml("xl/workbook.xml", wbKept) : [];
  const rootRelsKept = rootKept ? copier.relsXml("", rootKept) : [];

  const defaults = new Map([
    ["rels", "application/vnd.openxmlformats-package.relationships+xml"],
    ["xml", "application/xml"],
  ]);
  if (noteSheets.length) defaults.set("vml", `${CT}.vmlDrawing`);
  const sheetOverrides = wb.sheets
    .map((_, i) => (chartPaths.has(i) || chartsheets.has(i) ? "" : `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}.spreadsheetml.worksheet+xml"/>`))
    .join("");
  const copiedTypes = copier.contentTypes(defaults);
  const ct =
    HEAD +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    [...defaults].map(([e, t]) => `<Default Extension="${escapeAttr(e)}" ContentType="${escapeAttr(t)}"/>`).join("") +
    `<Override PartName="/xl/workbook.xml" ContentType="${CT}.spreadsheetml.sheet.main+xml"/>` +
    sheetOverrides +
    noteSheets.map((k) => `<Override PartName="/xl/comments${k}.xml" ContentType="${CT}.spreadsheetml.comments+xml"/>`).join("") +
    `<Override PartName="/xl/styles.xml" ContentType="${CT}.spreadsheetml.styles+xml"/>` +
    (sst.list.length ? `<Override PartName="/xl/sharedStrings.xml" ContentType="${CT}.spreadsheetml.sharedStrings+xml"/>` : "") +
    (hasCore ? "" : `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`) +
    `<Override PartName="/docProps/app.xml" ContentType="${CT}.extended-properties+xml"/>` +
    copiedTypes.replace(/<Default [^>]*>/g, "") +
    `</Types>`;
  files.push(["[Content_Types].xml", ct]);
  files.push([
    "_rels/.rels",
    relsXml([
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`,
      `<Relationship Id="rId2" Type="${REL}/extended-properties" Target="docProps/app.xml"/>`,
      ...(hasCore ? [] : [`<Relationship Id="rId${3 + (rootKept?.used.length ?? 0)}" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>`]),
      ...rootRelsKept,
    ]),
  ]);
  if (!hasCore)
    files.push([
      "docProps/core.xml",
      HEAD +
        `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>`,
    ]);
  // app.xml lists sheet names; a copy from the source could disagree with the sheets we write, so it is always ours.
  files.push([
    "docProps/app.xml",
    HEAD +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>`,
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
        chartsheets.has(i)
          ? `<Relationship Id="rId${i + 1}" Type="${REL}/chartsheet" Target="${escapeAttr(relative("xl/workbook.xml", chartPaths.get(i) ?? "chartsheets/missing.xml"))}"/>`
          : `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
      ),
      `<Relationship Id="rId${n + 1}" Type="${REL}/styles" Target="styles.xml"/>`,
      ...(sst.list.length ? [`<Relationship Id="rId${n + 2}" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`] : []),
      ...wbRelsKept,
    ]),
  ]);
  files.push(...sheetFiles);
  files.push(["xl/styles.xml", styles.toXml()]);
  if (sst.list.length) files.push(["xl/sharedStrings.xml", sst.toXml()]);
  const entries: ZipEntry[] = files.map(([name, xml]) => ({ name, data: enc.encode(xml) }));
  for (const [name, p] of copier.parts) entries.push({ name, data: p.data });
  return writeZip(entries);
}

const relsXml = (items: string[]) => HEAD + `<Relationships xmlns="${NS_PKG_REL}">${items.join("")}</Relationships>`;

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
