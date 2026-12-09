import { readApp, readCore } from "./props.js";
import { CellError, Workbook, type Cell, type CellValue, type RowInfo, type DataValidation, type DefinedName, type Note, type TextRun, type ValidationOperator, type ValidationType, type Worksheet } from "./workbook.js";
import { XmlParser, attr, kid, kids, parseXml, text, unescapeOoxml, type XmlElement } from "./xml.js";
import { BUILTIN_NUMFMTS, isDateFormat, serialToDate } from "./numfmt.js";
import { deepFreeze, readFont, readStyleSheet, type Style } from "./styles.js";
import { decodeAddress, decodeRange, encodeAddress, encodeRange } from "./address.js";
import { translateFormula } from "./formula.js";
import { readZip } from "./zip.js";
import { palettes, readIndexedColors, readThemeColors, type Palette } from "./color.js";
import { readConditionalFormats, readDxf, type CfStyle } from "./cf.js";
import { captureBook, captureChartsheet, captureSheet, readPkg, relType, relsFor, type Pkg, type Rel } from "./carry.js";
import { readTables } from "./table.js";
import { readAutoFilter } from "./filter.js";
import { readPictures } from "./picture.js";
import { readSettings } from "./page.js";

const dec = new TextDecoder();
/** Characters of sheet XML parsed per step. */
const XML_PIECE = 1 << 20;

const bool = (v: string | undefined) => v === "1" || v === "true";

/** A shared or inline string: its text, and runs when it has rich-text runs. */
export interface StringItem {
  text: string;
  runs?: TextRun[];
}

/** Text of a shared/inline string item: plain <t>, or rich-text runs <r><t>. Phonetic runs are skipped. */
function stringItem(si: XmlElement): StringItem {
  const runs: TextRun[] = [];
  let rich = false;
  for (const c of kids(si)) {
    if (c.name === "t") runs.push({ text: unescapeOoxml(text(c)) });
    else if (c.name === "r") {
      rich = true;
      const t = kids(c, "t").map((e) => unescapeOoxml(text(e))).join("");
      const rPr = kid(c, "rPr");
      const font = rPr ? readFont(rPr) : undefined;
      runs.push(font && Object.keys(font).length ? { text: t, font } : { text: t });
    }
  }
  const out: StringItem = { text: runs.map((r) => r.text).join("") };
  if (rich) out.runs = runs;
  return out;
}

/** What decoding cells needs from the workbook: shared strings and what each style index means. */
export interface CellContext {
  sst: StringItem[];
  xfFmt: (string | undefined)[];
  xfStyle: (Style | undefined)[];
  xfStyleName: (string | undefined)[];
  xfDate: boolean[];
  date1904: boolean;
  /** Differential styles of conditional formats, by dxfId. */
  dxfs: CfStyle[];
}

/** A sheet listed in the workbook, with where its part is (if it has one we can read). */
export interface SheetPart {
  ws: Worksheet;
  rel?: Rel;
}

export interface BookInfo {
  wb: Workbook;
  ctx: CellContext;
  wbPath: string;
  wbXml: XmlElement;
  wbRels: Map<string, Rel>;
  rootRels: Map<string, Rel>;
  stylesPath?: string;
  sheets: SheetPart[];
}

/** The workbook part's target, from the package relationships. */
export function workbookPath(files: Map<string, Uint8Array>): string | undefined {
  return [...relsFor(files, "").values()].find((r) => relType(r.type) === "officeDocument")?.target;
}

/** Parts readBookInfo looks at besides .rels files: the workbook and what it links to by type. */
export function bookPartPaths(wbPath: string, wbRels: Map<string, Rel>, rootRels?: Map<string, Rel>): string[] {
  const out = [wbPath];
  for (const r of wbRels.values()) if (!r.external && ["sharedStrings", "styles", "theme"].includes(relType(r.type))) out.push(r.target);
  for (const r of rootRels?.values() ?? []) if (!r.external && PROPS_RELS.includes(relType(r.type))) out.push(r.target);
  return out;
}
const PROPS_RELS = ["core-properties", "extended-properties"];

/**
 * Everything but the cells: workbook settings, shared strings, styles, sheet list and defined names.
 * `files` needs the .rels parts and those named by bookPartPaths.
 */
export function readBookInfo(files: Map<string, Uint8Array>): BookInfo {
  const rootRels = relsFor(files, "");
  const wbPath = workbookPath(files);
  if (!wbPath || !files.has(wbPath)) throw new Error("not an xlsx file: no workbook part");
  const wbXml = parseXml(dec.decode(files.get(wbPath)!));
  const wbRels = relsFor(files, wbPath);

  const wb = new Workbook();
  const pr = kid(wbXml, "workbookPr");
  wb.date1904 = pr ? ["1", "true"].includes(pr.attrs.date1904) : false;
  const ctx: CellContext = { sst: [], xfFmt: [], xfStyle: [], xfStyleName: [], xfDate: [], date1904: wb.date1904, dxfs: [] };

  // shared strings
  const sstPath = [...wbRels.values()].find((r) => !r.external && relType(r.type) === "sharedStrings")?.target;
  if (sstPath && files.has(sstPath)) {
    for (const si of kids(parseXml(dec.decode(files.get(sstPath)!)), "si")) ctx.sst.push(stringItem(si));
  }

  // styles: xf index → number format code and style
  const stylesPath = [...wbRels.values()].find((r) => !r.external && relType(r.type) === "styles")?.target;
  const palette: Palette = {};
  if (stylesPath && files.has(stylesPath)) {
    const stylesXml = parseXml(dec.decode(files.get(stylesPath)!));
    palette.indexed = readIndexedColors(stylesXml);
    const sheet = readStyleSheet(stylesXml, BUILTIN_NUMFMTS);
    ctx.xfFmt = sheet.xfFmt;
    ctx.xfStyle = sheet.xfStyle;
    ctx.xfStyleName = sheet.xfStyleName;
    wb.cellStyles.push(...sheet.namedStyles);
    sheet.xfFmt.forEach((code, i) => ctx.xfDate.push(code !== undefined ? isDateFormat(code, sheet.xfFmtId[i]) : false));
    if (sheet.defaultFont) wb.defaultFont = sheet.defaultFont;
    const dxfs = kid(stylesXml, "dxfs");
    if (dxfs) ctx.dxfs = kids(dxfs, "dxf").map((d) => deepFreeze(readDxf(d)));
  }
  const themePath = [...wbRels.values()].find((r) => !r.external && relType(r.type) === "theme")?.target;
  if (themePath && files.has(themePath)) palette.theme = readThemeColors(parseXml(dec.decode(files.get(themePath)!)));
  palettes.set(wb, palette);

  // document properties; a broken properties part is not worth refusing the file over
  for (const r of rootRels.values()) {
    if (r.external || !files.has(r.target)) continue;
    const t = relType(r.type);
    try {
      if (t === "core-properties") readCore(dec.decode(files.get(r.target)!), wb.properties);
      else if (t === "extended-properties") readApp(dec.decode(files.get(r.target)!), wb.properties);
    } catch {
      // ignore
    }
  }

  const sheets: SheetPart[] = [];
  const sheetsEl = kid(wbXml, "sheets");
  for (const sh of sheetsEl ? kids(sheetsEl, "sheet") : []) {
    const ws = wb.addSheet(sh.attrs.name);
    if (sh.attrs.state === "hidden" || sh.attrs.state === "veryHidden") ws.state = sh.attrs.state;
    sheets.push({ ws, rel: wbRels.get(attr(sh, "id") ?? "") });
  }

  const dn = kid(wbXml, "definedNames");
  for (const d of dn ? kids(dn, "definedName") : []) {
    const n: DefinedName = { name: d.attrs.name, ref: text(d) };
    if (d.attrs.localSheetId !== undefined) {
      const s = wb.sheets[Number(d.attrs.localSheetId)];
      if (!s) continue;
      n.sheet = s.name;
    }
    if (bool(d.attrs.hidden)) n.hidden = true;
    if (d.attrs.comment !== undefined) n.comment = d.attrs.comment;
    wb.names.push(n);
  }
  return { wb, ctx, wbPath, wbXml, wbRels, rootRels, stylesPath, sheets };
}

/** The worksheet part of a listed sheet, or undefined for a chartsheet or a missing part. */
export const worksheetPath = (s: SheetPart, has: (p: string) => boolean) =>
  s.rel && !s.rel.external && relType(s.rel.type) === "worksheet" && has(s.rel.target) ? s.rel.target : undefined;

/** Shared formulas met so far in a sheet, by si: the formula and the cell it was written for. */
export type SharedFormulas = Map<string, { formula: string; row: number; col: number }>;

/**
 * Decode one <row>: its settings go to `info(n)` when it has any, its cells to `cell(r, c)`.
 * `prev` is the previous row's number (rows without r follow it); returns this row's number.
 * `shared` carries shared formulas from row to row; give each sheet a new one.
 */
export function readRow(
  rowEl: XmlElement, prev: number, ctx: CellContext, info: (n: number) => RowInfo, cellAt: (r: number, c: number) => Cell,
  shared: SharedFormulas = new Map(),
): number {
  let rowNum = rowEl.attrs.r ? Number(rowEl.attrs.r) : prev + 1;
  const ht = rowEl.attrs.ht;
  const custom = ht !== undefined && bool(rowEl.attrs.customHeight);
  const level = outlineLevel(rowEl.attrs.outlineLevel);
  const collapsed = bool(rowEl.attrs.collapsed);
  const rs = bool(rowEl.attrs.customFormat) ? Number(rowEl.attrs.s ?? 0) : 0;
  const rowFmt = lineFormat(ctx, rs);
  if (custom || bool(rowEl.attrs.hidden) || level || collapsed || rowFmt) {
    const ri = info(rowNum);
    if (rowFmt) Object.assign(ri, rowFmt);
    if (custom) ri.height = Number(ht);
    if (bool(rowEl.attrs.hidden)) ri.hidden = true;
    if (level) ri.outlineLevel = level;
    if (collapsed) ri.collapsed = true;
  }
  let colNum = 0;
  for (const c of kids(rowEl, "c")) {
    if (c.attrs.r) {
      const a = decodeAddress(c.attrs.r);
      colNum = a.col;
      rowNum = a.row;
    } else colNum++;
    const s = Number(c.attrs.s ?? 0);
    const t = c.attrs.t ?? "n";
    const vEl = kid(c, "v");
    const fEl = kid(c, "f");
    const raw = vEl ? text(vEl) : undefined;
    let value: CellValue = null;
    let runs: TextRun[] | undefined;
    if (t === "s" || t === "inlineStr") {
      const is = kid(c, "is");
      const item = t === "s" ? (raw !== undefined ? (ctx.sst[Number(raw)] ?? { text: "" }) : undefined) : is ? stringItem(is) : { text: "" };
      value = item ? item.text : null;
      runs = item?.runs;
    } else if (t === "str") value = raw !== undefined ? unescapeOoxml(raw) : null;
    else if (t === "b") value = raw !== undefined ? raw === "1" || raw === "true" : null;
    else if (t === "e") value = raw !== undefined ? new CellError(raw) : null;
    else if (t === "d") value = raw !== undefined ? new Date(raw.endsWith("Z") || /[+-]\d\d:?\d\d$/.test(raw) ? raw : raw + "Z") : null;
    else if (raw !== undefined && raw !== "") {
      const n = Number(raw);
      value = ctx.xfDate[s] ? serialToDate(n, ctx.date1904) : n;
    }
    const fmt = ctx.xfFmt[s];
    const style = ctx.xfStyle[s];
    const styleName = ctx.xfStyleName[s];
    let formula = fEl && text(fEl) !== "" ? text(fEl) : undefined;
    let arrayRange: string | undefined;
    if (fEl?.attrs.t === "shared" && fEl.attrs.si !== undefined) {
      // The first cell holds the formula; the others in the block only point to it by si.
      const si = fEl.attrs.si;
      if (formula !== undefined) shared.set(si, { formula, row: rowNum, col: colNum });
      else {
        const m = shared.get(si);
        if (m) formula = translateFormula(m.formula, rowNum - m.row, colNum - m.col);
      }
    } else if (fEl?.attrs.t === "array" && formula !== undefined) arrayRange = fEl.attrs.ref ?? encodeAddress(rowNum, colNum);
    if (value === null && formula === undefined && fmt === undefined && style === undefined && styleName === undefined) continue;
    const cell = cellAt(rowNum, colNum);
    cell.value = value;
    if (runs) cell.richText = runs;
    if (formula !== undefined) cell.formula = formula;
    if (arrayRange !== undefined) cell.arrayRange = arrayRange;
    if (fmt !== undefined) cell.numFmt = fmt;
    if (style !== undefined) cell.style = style;
    if (styleName !== undefined) cell.styleName = styleName;
  }
  return rowNum;
}

/** Comments parts the sheet links to; the full reader and the streaming one load these. */
export function commentPaths(rels: Map<string, Rel>, has: (p: string) => boolean): string[] {
  return [...rels.values()].filter((r) => !r.external && relType(r.type) === "comments" && has(r.target)).map((r) => r.target);
}

export async function readWorkbook(buf: Uint8Array): Promise<Workbook> {
  const files = await readZip(buf);
  const pkg = readPkg(files);
  const { wb, ctx, wbPath, wbXml, wbRels, rootRels, stylesPath, sheets } = readBookInfo(files);
  captureBook(wb, pkg, wbPath, wbXml, wbRels, rootRels, stylesPath);
  const has = (p: string) => files.has(p);

  for (const sp of sheets) {
    const { ws, rel } = sp;
    if (rel && !rel.external && relType(rel.type) === "chartsheet" && files.has(rel.target)) captureChartsheet(ws, pkg, rel.target);
    const path = worksheetPath(sp, has);
    if (!path) continue;
    // Rows are decoded as they are parsed and then dropped, so the sheet's XML tree stays small.
    let rowNum = 0;
    const shared: SharedFormulas = new Map();
    const parser = new XmlParser((el, parent) => {
      if (el.name !== "row" || parent.name !== "sheetData") return false;
      rowNum = readRow(el, rowNum, ctx, (n) => ws.row(n), (r, c) => ws.cell(r, c), shared);
      parent.children.length = 0; // whitespace between rows
      return true;
    });
    const bytes = files.get(path)!;
    const td = new TextDecoder();
    for (let at = 0; at < bytes.length; at += XML_PIECE) parser.feed(td.decode(bytes.subarray(at, at + XML_PIECE), { stream: true }));
    parser.feed(td.decode());
    const doc = parser.end();
    const rels = relsFor(files, path);
    captureSheet(ws, pkg, doc, rels);
    readLayout(doc, ws, ctx);
    for (const n of readNotes(files, commentPaths(rels, has))) ws.cell(n.row, n.col).note = n.note;
    readHyperlinks(doc, rels, ws);
    sheetTables(wb, ws, doc, rels, pkg, files, true);
    ws.pictures.push(...readPictures(ws, doc, rels, pkg, (p) => files.get(p), true));
  }
  return wb;
}

/**
 * The sheet's tables, from parts in `files`. `whole`: the package is all there, so parts a table
 * links to can be copied when it is written.
 */
export function sheetTables(wb: Workbook, ws: Worksheet, doc: XmlElement, rels: Map<string, Rel>, pkg: Pkg, files: Map<string, Uint8Array>, whole: boolean) {
  ws.tables.length = 0;
  const file = (p: string) => (files.has(p) ? dec.decode(files.get(p)!) : undefined);
  ws.tables.push(...readTables(doc, rels, wb, pkg, file, (p) => (whole ? relsFor(files, p) : new Map())));
}

/** Hyperlinks come after sheetData; they go on the top-left cell of their range, made if needed. */
export function readHyperlinks(doc: XmlElement, rels: Map<string, Rel>, ws: Worksheet) {
  const hl = kid(doc, "hyperlinks");
  if (!hl) return;
  for (const h of kids(hl, "hyperlink")) {
    if (!h.attrs.ref) continue;
    const id = attr(h, "id");
    const target = id !== undefined ? rels.get(id) : undefined;
    let link: string | undefined;
    if (target?.external) link = target.target + (h.attrs.location ? `#${h.attrs.location}` : "");
    else if (h.attrs.location !== undefined) link = `#${h.attrs.location}`;
    if (link === undefined) continue;
    // A hyperlink may cover a range; Excel stores it once, we put it on the top-left cell.
    const r = decodeRange(h.attrs.ref);
    const cell = ws.cell(r.top, r.left);
    cell.hyperlink = link;
    if (r.bottom > r.top || r.right > r.left) cell.hyperlinkRange = encodeRange(r);
    if (h.attrs.tooltip !== undefined) cell.hyperlinkTooltip = h.attrs.tooltip;
  }
}

/** Notes live in a comments part linked from the sheet; the VML drawing only says where the box sits. */
export function readNotes(files: Map<string, Uint8Array>, paths: string[]): { row: number; col: number; note: Note }[] {
  const out: { row: number; col: number; note: Note }[] = [];
  for (const path of paths) {
    const doc = parseXml(dec.decode(files.get(path)!));
    const authorsEl = kid(doc, "authors");
    const authors = authorsEl ? kids(authorsEl, "author").map((a) => unescapeOoxml(text(a))) : [];
    const list = kid(doc, "commentList");
    for (const c of list ? kids(list, "comment") : []) {
      if (!c.attrs.ref) continue;
      const t = kid(c, "text");
      const note: Note = { text: t ? stringItem(t).text : "" };
      const author = authors[Number(c.attrs.authorId)];
      if (author) note.author = author;
      const { top: row, left: col } = decodeRange(c.attrs.ref);
      out.push({ row, col, note });
    }
  }
  return out;
}

/** A row's or column's format from its cellXfs index; undefined when it is the default. */
function lineFormat(ctx: CellContext, s: number): Pick<RowInfo, "numFmt" | "style" | "styleName"> | undefined {
  if (!Number.isInteger(s) || s <= 0) return undefined;
  const out: Pick<RowInfo, "numFmt" | "style" | "styleName"> = {};
  if (ctx.xfFmt[s] !== undefined) out.numFmt = ctx.xfFmt[s];
  if (ctx.xfStyle[s] !== undefined) out.style = ctx.xfStyle[s];
  if (ctx.xfStyleName[s] !== undefined) out.styleName = ctx.xfStyleName[s];
  return Object.keys(out).length ? out : undefined;
}

/** An outline level attribute: 1-7, anything else (absent, 0, junk) as undefined. */
function outlineLevel(v: string | undefined): number | undefined {
  const n = Number(v);
  return Number.isInteger(n) && n >= 1 && n <= 7 ? n : undefined;
}

/** Column widths, frozen panes, merged cells, conditional formats and data validations. */
export function readLayout(doc: XmlElement, ws: Worksheet, ctx: CellContext) {
  const cols = kid(doc, "cols");
  for (const c of cols ? kids(cols, "col") : []) {
    const custom = bool(c.attrs.customWidth) && c.attrs.width !== undefined;
    const hidden = bool(c.attrs.hidden);
    const level = outlineLevel(c.attrs.outlineLevel);
    const collapsed = bool(c.attrs.collapsed);
    const fmt = lineFormat(ctx, Number(c.attrs.style ?? 0));
    if (!custom && !hidden && !level && !collapsed && !fmt) continue;
    const min = Number(c.attrs.min), max = Math.min(Number(c.attrs.max), 16384);
    for (let n = min; n <= max; n++) {
      const info = ws.column(n);
      if (custom) info.width = Number(c.attrs.width);
      if (hidden) info.hidden = true;
      if (level) info.outlineLevel = level;
      if (collapsed) info.collapsed = true;
      if (fmt) Object.assign(info, fmt);
    }
  }
  const view = kid(kid(doc, "sheetViews") ?? doc, "sheetView");
  const pane = view && kid(view, "pane");
  if (pane && (pane.attrs.state === "frozen" || pane.attrs.state === "frozenSplit")) {
    const rows = Number(pane.attrs.ySplit ?? 0), cols = Number(pane.attrs.xSplit ?? 0);
    if (rows || cols) ws.freeze = { rows, cols };
  }
  Object.assign(ws, { tabColor: undefined, outlineSummary: undefined, view: undefined, margins: undefined, printOptions: undefined, pageSetup: undefined, headerFooter: undefined, protection: undefined }, readSettings(doc));
  const mc = kid(doc, "mergeCells");
  for (const m of mc ? kids(mc, "mergeCell") : []) if (m.attrs.ref) ws.merges.push(encodeRange(decodeRange(m.attrs.ref)));
  ws.conditionalFormats.push(...readConditionalFormats(doc, ctx.dxfs));
  ws.autoFilter = readAutoFilter(doc);
  readValidations(doc, ws);
}

/**
 * <dataValidations>, plus the Excel 2010 copy in <extLst> (<x14:dataValidation>) that Excel uses
 * for lists that point at another sheet. There formulas sit in <xm:f> and the range in <xm:sqref>.
 */
function readValidations(doc: XmlElement, ws: Worksheet) {
  const els: XmlElement[] = [];
  const main = kid(doc, "dataValidations");
  if (main) els.push(...kids(main, "dataValidation"));
  const ext = kid(doc, "extLst");
  for (const e of ext ? kids(ext, "ext") : []) {
    const dvs = kid(e, "dataValidations");
    if (dvs) els.push(...kids(dvs, "dataValidation"));
  }
  for (const d of els) {
    const sqEl = kid(d, "sqref");
    const ref = d.attrs.sqref ?? (sqEl ? text(sqEl) : "");
    if (!ref.trim()) continue;
    // text() also covers the extLst form, where the formula sits one level down in <xm:f>.
    const formula = (name: string) => {
      const f = kid(d, name);
      return f ? text(f) : undefined;
    };
    const type = (d.attrs.type ?? "none") as ValidationType | "none";
    const v: DataValidation = { ref: ref.trim().split(/\s+/).map((p) => tryRange(p)).join(" "), type: type === "none" ? "any" : type };
    if (d.attrs.operator !== undefined && d.attrs.operator !== "between") v.operator = d.attrs.operator as ValidationOperator;
    const f1 = formula("formula1"), f2 = formula("formula2");
    if (f1 !== undefined) v.formula1 = f1;
    if (f2 !== undefined) v.formula2 = f2;
    if (bool(d.attrs.allowBlank)) v.allowBlank = true;
    if (bool(d.attrs.showDropDown)) v.hideDropDown = true;
    if (bool(d.attrs.showInputMessage)) v.showInputMessage = true;
    if (d.attrs.promptTitle !== undefined) v.promptTitle = d.attrs.promptTitle;
    if (d.attrs.prompt !== undefined) v.prompt = d.attrs.prompt;
    if (bool(d.attrs.showErrorMessage)) v.showErrorMessage = true;
    if (d.attrs.errorStyle === "warning" || d.attrs.errorStyle === "information") v.errorStyle = d.attrs.errorStyle;
    if (d.attrs.errorTitle !== undefined) v.errorTitle = d.attrs.errorTitle;
    if (d.attrs.error !== undefined) v.error = d.attrs.error;
    ws.validations.push(v);
  }
}

/** Normalise a range if we understand it; otherwise keep it as written. */
function tryRange(p: string): string {
  try {
    return encodeRange(decodeRange(p));
  } catch {
    return p;
  }
}
