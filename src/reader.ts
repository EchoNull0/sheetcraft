import { CellError, Workbook, type CellValue, type DataValidation, type DefinedName, type Note, type TextRun, type ValidationOperator, type ValidationType, type Worksheet } from "./workbook.js";
import { attr, kid, kids, parseXml, text, unescapeOoxml, type XmlElement } from "./xml.js";
import { BUILTIN_NUMFMTS, isDateFormat, serialToDate } from "./numfmt.js";
import { readFont, readStyleSheet, type Style } from "./styles.js";
import { decodeAddress, decodeRange, encodeRange } from "./address.js";
import { readZip } from "./zip.js";
import { palettes, readIndexedColors, readThemeColors, type Palette } from "./color.js";
import { captureBook, captureChartsheet, captureSheet, readPkg, relType, relsFor, type Rel } from "./carry.js";

const dec = new TextDecoder();

const bool = (v: string | undefined) => v === "1" || v === "true";

/** A shared or inline string: its text, and runs when it has rich-text runs. */
interface StringItem {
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

export async function readWorkbook(buf: Uint8Array): Promise<Workbook> {
  const files = await readZip(buf);
  const pkg = readPkg(files);
  const rootRels = relsFor(files, "");
  const wbPath = [...rootRels.values()].find((r) => relType(r.type) === "officeDocument")?.target;
  if (!wbPath || !files.has(wbPath)) throw new Error("not an xlsx file: no workbook part");
  const wbXml = parseXml(dec.decode(files.get(wbPath)!));
  const wbRels = relsFor(files, wbPath);

  const wb = new Workbook();
  const pr = kid(wbXml, "workbookPr");
  wb.date1904 = pr ? ["1", "true"].includes(pr.attrs.date1904) : false;

  // shared strings
  const sstPath = [...wbRels.values()].find((r) => !r.external && relType(r.type) === "sharedStrings")?.target;
  const sst: StringItem[] = [];
  if (sstPath && files.has(sstPath)) {
    for (const si of kids(parseXml(dec.decode(files.get(sstPath)!)), "si")) sst.push(stringItem(si));
  }

  // styles: xf index → number format code and style
  let xfFmt: (string | undefined)[] = [];
  let xfStyle: (Style | undefined)[] = [];
  let xfStyleName: (string | undefined)[] = [];
  const xfDate: boolean[] = [];
  const stylesPath = [...wbRels.values()].find((r) => !r.external && relType(r.type) === "styles")?.target;
  const palette: Palette = {};
  if (stylesPath && files.has(stylesPath)) {
    const stylesXml = parseXml(dec.decode(files.get(stylesPath)!));
    palette.indexed = readIndexedColors(stylesXml);
    const sheet = readStyleSheet(stylesXml, BUILTIN_NUMFMTS);
    xfFmt = sheet.xfFmt;
    xfStyle = sheet.xfStyle;
    xfStyleName = sheet.xfStyleName;
    wb.cellStyles.push(...sheet.namedStyles);
    sheet.xfFmt.forEach((code, i) => xfDate.push(code !== undefined ? isDateFormat(code, sheet.xfFmtId[i]) : false));
    if (sheet.defaultFont) wb.defaultFont = sheet.defaultFont;
  }
  const themePath = [...wbRels.values()].find((r) => !r.external && relType(r.type) === "theme")?.target;
  if (themePath && files.has(themePath)) palette.theme = readThemeColors(parseXml(dec.decode(files.get(themePath)!)));
  palettes.set(wb, palette);
  captureBook(wb, pkg, wbPath, wbXml, wbRels, rootRels, stylesPath);

  const sheetsEl = kid(wbXml, "sheets");
  for (const sh of sheetsEl ? kids(sheetsEl, "sheet") : []) {
    const rel = wbRels.get(attr(sh, "id") ?? "");
    const ws = wb.addSheet(sh.attrs.name);
    if (sh.attrs.state === "hidden" || sh.attrs.state === "veryHidden") ws.state = sh.attrs.state;
    if (rel && !rel.external && relType(rel.type) === "chartsheet" && files.has(rel.target)) captureChartsheet(ws, pkg, rel.target);
    if (!rel || rel.external || relType(rel.type) !== "worksheet" || !files.has(rel.target)) continue;
    const doc = parseXml(dec.decode(files.get(rel.target)!));
    const rels = relsFor(files, rel.target);
    captureSheet(ws, pkg, doc, rels);
    readLayout(doc, ws);
    const data = kid(doc, "sheetData");
    if (!data) continue;
    let rowNum = 0;
    for (const rowEl of kids(data, "row")) {
      rowNum = rowEl.attrs.r ? Number(rowEl.attrs.r) : rowNum + 1;
      const ht = rowEl.attrs.ht;
      const custom = ht !== undefined && bool(rowEl.attrs.customHeight);
      const level = outlineLevel(rowEl.attrs.outlineLevel);
      const collapsed = bool(rowEl.attrs.collapsed);
      if (custom || bool(rowEl.attrs.hidden) || level || collapsed) {
        const info = ws.row(rowNum);
        if (custom) info.height = Number(ht);
        if (bool(rowEl.attrs.hidden)) info.hidden = true;
        if (level) info.outlineLevel = level;
        if (collapsed) info.collapsed = true;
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
          const item = t === "s" ? (raw !== undefined ? (sst[Number(raw)] ?? { text: "" }) : undefined) : is ? stringItem(is) : { text: "" };
          value = item ? item.text : null;
          runs = item?.runs;
        } else if (t === "str") value = raw !== undefined ? unescapeOoxml(raw) : null;
        else if (t === "b") value = raw !== undefined ? raw === "1" || raw === "true" : null;
        else if (t === "e") value = raw !== undefined ? new CellError(raw) : null;
        else if (t === "d") value = raw !== undefined ? new Date(raw.endsWith("Z") || /[+-]\d\d:?\d\d$/.test(raw) ? raw : raw + "Z") : null;
        else if (raw !== undefined && raw !== "") {
          const n = Number(raw);
          value = xfDate[s] ? serialToDate(n, wb.date1904) : n;
        }
        const fmt = xfFmt[s];
        const style = xfStyle[s];
        const styleName = xfStyleName[s];
        const formula = fEl && text(fEl) !== "" ? text(fEl) : undefined;
        if (value === null && formula === undefined && fmt === undefined && style === undefined && styleName === undefined) continue;
        const cell = ws.cell(rowNum, colNum);
        cell.value = value;
        if (runs) cell.richText = runs;
        if (formula !== undefined) cell.formula = formula;
        if (fmt !== undefined) cell.numFmt = fmt;
        if (style !== undefined) cell.style = style;
        if (styleName !== undefined) cell.styleName = styleName;
      }
    }
    readNotes(files, rels, ws);
    // hyperlinks come after sheetData; attach once cells exist
    const hl = kid(doc, "hyperlinks");
    if (hl) {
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
  return wb;
}

/** Notes live in a comments part linked from the sheet; the VML drawing only says where the box sits. */
function readNotes(files: Map<string, Uint8Array>, rels: Map<string, Rel>, ws: Worksheet) {
  for (const r of rels.values()) {
    if (r.external || relType(r.type) !== "comments" || !files.has(r.target)) continue;
    const doc = parseXml(dec.decode(files.get(r.target)!));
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
      ws.cell(row, col).note = note;
    }
  }
}

/** An outline level attribute: 1-7, anything else (absent, 0, junk) as undefined. */
function outlineLevel(v: string | undefined): number | undefined {
  const n = Number(v);
  return Number.isInteger(n) && n >= 1 && n <= 7 ? n : undefined;
}

/** Column widths, frozen panes and merged cells. */
function readLayout(doc: XmlElement, ws: Worksheet) {
  const cols = kid(doc, "cols");
  for (const c of cols ? kids(cols, "col") : []) {
    const custom = bool(c.attrs.customWidth) && c.attrs.width !== undefined;
    const hidden = bool(c.attrs.hidden);
    const level = outlineLevel(c.attrs.outlineLevel);
    const collapsed = bool(c.attrs.collapsed);
    if (!custom && !hidden && !level && !collapsed) continue;
    const min = Number(c.attrs.min), max = Math.min(Number(c.attrs.max), 16384);
    for (let n = min; n <= max; n++) {
      const info = ws.column(n);
      if (custom) info.width = Number(c.attrs.width);
      if (hidden) info.hidden = true;
      if (level) info.outlineLevel = level;
      if (collapsed) info.collapsed = true;
    }
  }
  const view = kid(kid(doc, "sheetViews") ?? doc, "sheetView");
  const pane = view && kid(view, "pane");
  if (pane && (pane.attrs.state === "frozen" || pane.attrs.state === "frozenSplit")) {
    const rows = Number(pane.attrs.ySplit ?? 0), cols = Number(pane.attrs.xSplit ?? 0);
    if (rows || cols) ws.freeze = { rows, cols };
  }
  const mc = kid(doc, "mergeCells");
  for (const m of mc ? kids(mc, "mergeCell") : []) if (m.attrs.ref) ws.merges.push(encodeRange(decodeRange(m.attrs.ref)));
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
