import { CellError, type Cell, type DataValidation, type RowInfo, type Workbook, type Worksheet } from "./workbook.js";
import { decodeRange, encodeAddress, encodeRange } from "./address.js";
import { escapeAttr, escapeText } from "./xml.js";
import { builtinId, dateToSerial } from "./numfmt.js";
import { writeZip, type ZipEntry } from "./zip.js";
import { DEFAULT_FONT, alignmentXml, borderXml, fillXml, fontXml, protectionXml, type Style } from "./styles.js";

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
  readonly fonts = new Pool([fontXml(DEFAULT_FONT)]);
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

  xfFor(code: string | undefined, style: Style | undefined): number {
    const nf = this.numFmtId(code);
    const font = style?.font ? this.fonts.id(fontXml({ ...DEFAULT_FONT, ...style.font })) : 0;
    const fill = style?.fill ? this.fills.id(fillXml(style.fill)) : 0;
    const border = style?.border ? this.borders.id(borderXml(style.border)) : 0;
    const inner = alignmentXml(style?.alignment) + protectionXml(style?.protection);
    let a = ` numFmtId="${nf}" fontId="${font}" fillId="${fill}" borderId="${border}" xfId="0"`;
    if (nf) a += ` applyNumberFormat="1"`;
    if (font) a += ` applyFont="1"`;
    if (fill) a += ` applyFill="1"`;
    if (border) a += ` applyBorder="1"`;
    if (inner.includes("<alignment")) a += ` applyAlignment="1"`;
    if (inner.includes("<protection")) a += ` applyProtection="1"`;
    return this.xfs.id(inner ? `<xf${a}>${inner}</xf>` : `<xf${a}/>`);
  }

  toXml(): string {
    const numFmts = [...this.custom]
      .map(([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`)
      .join("");
    const list = (tag: string, p: Pool) => `<${tag} count="${p.list.length}">${p.list.join("")}</${tag}>`;
    return (
      HEAD +
      `<styleSheet xmlns="${NS_MAIN}">` +
      (this.custom.size ? `<numFmts count="${this.custom.size}">${numFmts}</numFmts>` : "") +
      list("fonts", this.fonts) +
      list("fills", this.fills) +
      list("borders", this.borders) +
      `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
      list("cellXfs", this.xfs) +
      `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
      `</styleSheet>`
    );
  }
}

class SharedStrings {
  readonly index = new Map<string, number>();
  readonly list: string[] = [];
  count = 0;
  id(s: string): number {
    this.count++;
    let i = this.index.get(s);
    if (i === undefined) {
      i = this.list.length;
      this.list.push(s);
      this.index.set(s, i);
    }
    return i;
  }
  toXml(): string {
    const items = this.list
      .map((s) => `<si><t${/^\s|\s$|\n/.test(s) ? ' xml:space="preserve"' : ""}>${escapeText(s)}</t></si>`)
      .join("");
    return HEAD + `<sst xmlns="${NS_MAIN}" count="${this.count}" uniqueCount="${this.list.length}">${items}</sst>`;
  }
}

interface SheetOut {
  xml: string;
  /** External hyperlink targets, written to the sheet's .rels as rId1, rId2, … */
  links: string[];
  /** Cells with notes; their comments part and VML drawing follow the links in the .rels. */
  notes: Cell[];
}

const fmtNum = (n: number, what: string) => {
  if (!Number.isFinite(n) || n < 0) throw new Error(`bad ${what}: ${n}`);
  return numStr(n);
};

function rowAttrs(info: RowInfo | undefined): string {
  if (!info) return "";
  let a = "";
  if (info.height !== undefined) a += ` ht="${fmtNum(info.height, "row height")}" customHeight="1"`;
  if (info.hidden) a += ` hidden="1"`;
  return a;
}

function colsXml(ws: Worksheet): string {
  const cols = [...ws.columns].filter(([, c]) => c.width !== undefined || c.hidden).sort(([a], [b]) => a - b);
  if (!cols.length) return "";
  // Neighbouring columns with the same settings share one <col min max>.
  const groups: { min: number; max: number; c: (typeof cols)[number][1] }[] = [];
  for (const [n, c] of cols) {
    const g = groups[groups.length - 1];
    if (g && g.max === n - 1 && g.c.width === c.width && !!g.c.hidden === !!c.hidden) g.max = n;
    else groups.push({ min: n, max: n, c });
  }
  const items = groups.map(({ min, max, c }) => {
    let a = ` min="${min}" max="${max}"`;
    // Excel needs a width on every <col>; 8.43 is its default column width.
    a += ` width="${c.width !== undefined ? fmtNum(c.width, "column width") : "8.43"}"`;
    if (c.width !== undefined) a += ` customWidth="1"`;
    if (c.hidden) a += ` hidden="1"`;
    return `<col${a}/>`;
  });
  return `<cols>${items.join("")}</cols>`;
}

function sheetViewsXml(ws: Worksheet): string {
  const f = ws.freeze;
  if (!f || (!f.rows && !f.cols)) return "";
  for (const [k, v] of Object.entries(f)) if (!Number.isInteger(v) || v < 0) throw new Error(`${ws.name}: bad freeze ${k}: ${v}`);
  const pane = f.rows && f.cols ? "bottomRight" : f.rows ? "bottomLeft" : "topRight";
  let a = "";
  if (f.cols) a += ` xSplit="${f.cols}"`;
  if (f.rows) a += ` ySplit="${f.rows}"`;
  const tl = encodeAddress(f.rows + 1, f.cols + 1);
  return (
    `<sheetViews><sheetView workbookViewId="0">` +
    `<pane${a} topLeftCell="${tl}" activePane="${pane}" state="frozen"/>` +
    `<selection pane="${pane}" activeCell="${tl}" sqref="${tl}"/>` +
    `</sheetView></sheetViews>`
  );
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
  const cells = ws.cells().filter((c) => !(c.value === null && c.formula === undefined && c.numFmt === undefined && c.style === undefined));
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
  const dim = ws.dimension ?? "A1";
  const merges = ws.merges.length ? `<mergeCells count="${ws.merges.length}">${ws.merges.map((m) => `<mergeCell ref="${m}"/>`).join("")}</mergeCells>` : "";
  const xml =
    HEAD +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><dimension ref="${dim}"/>` +
    sheetViewsXml(ws) +
    colsXml(ws) +
    `<sheetData>${parts.join("")}</sheetData>` +
    merges +
    (ws.validations.length
      ? `<dataValidations count="${ws.validations.length}">${ws.validations.map((v) => validationXml(ws, v)).join("")}</dataValidations>`
      : "") +
    (hyperlinks.length ? `<hyperlinks>${hyperlinks.join("")}</hyperlinks>` : "") +
    (notes.length ? `<legacyDrawing r:id="rId${links.length + 2}"/>` : "") +
    `</worksheet>`;
  return { xml, links, notes };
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

function cellXml(ws: Worksheet, c: Cell, sst: SharedStrings, styles: StyleTable, date1904: boolean): string {
  let fmt = c.numFmt;
  const v = c.value;
  if (v instanceof Date && fmt === undefined) {
    fmt = v.getTime() % 86400000 === 0 ? DATE_FMT : DATETIME_FMT;
  }
  const s = styles.xfFor(fmt, c.style);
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
    return `<c r="${r}"${sAttr} t="s"><v>${sst.id(v)}</v></c>`;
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

export async function writeWorkbook(wb: Workbook): Promise<Uint8Array> {
  if (wb.sheets.length === 0) throw new Error("a workbook needs at least one sheet");
  const sst = new SharedStrings();
  const styles = new StyleTable();
  const enc = new TextEncoder();
  const files: [string, string][] = [];
  const sheetFiles: [string, string][] = [];
  const noteSheets: number[] = [];
  wb.sheets.forEach((ws, i) => {
    const { xml, links, notes } = sheetXml(ws, sst, styles, wb.date1904);
    sheetFiles.push([`xl/worksheets/sheet${i + 1}.xml`, xml]);
    const rels = links.map((t, j) => `<Relationship Id="rId${j + 1}" Type="${REL}/hyperlink" Target="${escapeAttr(t)}" TargetMode="External"/>`);
    if (notes.length) {
      noteSheets.push(i + 1);
      rels.push(
        `<Relationship Id="rId${links.length + 1}" Type="${REL}/comments" Target="../comments${i + 1}.xml"/>`,
        `<Relationship Id="rId${links.length + 2}" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing${i + 1}.vml"/>`,
      );
      sheetFiles.push([`xl/comments${i + 1}.xml`, commentsXml(ws, notes)], [`xl/drawings/vmlDrawing${i + 1}.vml`, notesVml(i, notes)]);
    }
    if (rels.length) sheetFiles.push([`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, HEAD + `<Relationships xmlns="${NS_PKG_REL}">` + rels.join("") + `</Relationships>`]);
  });

  const ct =
    HEAD +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    (noteSheets.length ? `<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>` : "") +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    wb.sheets
      .map(
        (_, i) =>
          `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
      )
      .join("") +
    noteSheets
      .map((n) => `<Override PartName="/xl/comments${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>`)
      .join("") +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>` +
    (sst.list.length
      ? `<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>`
      : "") +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
    `</Types>`;
  files.push(["[Content_Types].xml", ct]);
  files.push([
    "_rels/.rels",
    HEAD +
      `<Relationships xmlns="${NS_PKG_REL}">` +
      `<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>` +
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
      `<Relationship Id="rId3" Type="${REL}/extended-properties" Target="docProps/app.xml"/>` +
      `</Relationships>`,
  ]);
  files.push([
    "docProps/core.xml",
    HEAD +
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"/>`,
  ]);
  files.push([
    "docProps/app.xml",
    HEAD +
      `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>`,
  ]);
  files.push([
    "xl/workbook.xml",
    HEAD +
      `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}">` +
      (wb.date1904 ? `<workbookPr date1904="1"/>` : "") +
      `<sheets>` +
      wb.sheets.map((ws, i) => `<sheet name="${escapeAttr(ws.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join("") +
      `</sheets>` +
      definedNamesXml(wb) +
      `</workbook>`,
  ]);
  const n = wb.sheets.length;
  files.push([
    "xl/_rels/workbook.xml.rels",
    HEAD +
      `<Relationships xmlns="${NS_PKG_REL}">` +
      wb.sheets
        .map((_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`)
        .join("") +
      `<Relationship Id="rId${n + 1}" Type="${REL}/styles" Target="styles.xml"/>` +
      (sst.list.length ? `<Relationship Id="rId${n + 2}" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>` : "") +
      `</Relationships>`,
  ]);
  files.push(...sheetFiles);
  files.push(["xl/styles.xml", styles.toXml()]);
  if (sst.list.length) files.push(["xl/sharedStrings.xml", sst.toXml()]);
  const entries: ZipEntry[] = files.map(([name, xml]) => ({ name, data: enc.encode(xml) }));
  return writeZip(entries);
}
