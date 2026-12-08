import { CellError, type Workbook, type Worksheet } from "./workbook.js";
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

function sheetXml(ws: Worksheet, sst: SharedStrings, styles: StyleTable, date1904: boolean): string {
  const parts: string[] = [];
  let curRow = 0;
  for (const c of ws.cells()) {
    if (c.value === null && c.formula === undefined && c.numFmt === undefined && c.style === undefined) continue;
    if (c.row !== curRow) {
      if (curRow) parts.push("</row>");
      parts.push(`<row r="${c.row}">`);
      curRow = c.row;
    }
    let fmt = c.numFmt;
    const v = c.value;
    if (v instanceof Date && fmt === undefined) {
      fmt = v.getTime() % 86400000 === 0 ? DATE_FMT : DATETIME_FMT;
    }
    const s = styles.xfFor(fmt, c.style);
    const sAttr = s ? ` s="${s}"` : "";
    const f = c.formula !== undefined ? `<f>${escapeText(c.formula)}</f>` : "";
    const r = c.address;
    if (v === null) {
      parts.push(f ? `<c r="${r}"${sAttr}>${f}</c>` : `<c r="${r}"${sAttr}/>`);
    } else if (typeof v === "number") {
      if (!Number.isFinite(v)) throw new Error(`${ws.name}!${r}: cannot store ${v} in a cell`);
      parts.push(`<c r="${r}"${sAttr}>${f}<v>${numStr(v)}</v></c>`);
    } else if (typeof v === "string") {
      if (v.length > 32767) throw new Error(`${ws.name}!${r}: text longer than 32767 characters`);
      if (f) parts.push(`<c r="${r}"${sAttr} t="str">${f}<v>${escapeText(v)}</v></c>`);
      else parts.push(`<c r="${r}"${sAttr} t="s"><v>${sst.id(v)}</v></c>`);
    } else if (typeof v === "boolean") {
      parts.push(`<c r="${r}"${sAttr} t="b">${f}<v>${v ? 1 : 0}</v></c>`);
    } else if (v instanceof Date) {
      if (dateToSerial(v, date1904) < 0) throw new Error(`${ws.name}!${r}: date before ${date1904 ? 1904 : 1900} cannot be stored`);
      parts.push(`<c r="${r}"${sAttr}>${f}<v>${numStr(dateToSerial(v, date1904))}</v></c>`);
    } else if (v instanceof CellError) {
      parts.push(`<c r="${r}"${sAttr} t="e">${f}<v>${escapeText(v.code)}</v></c>`);
    } else {
      throw new Error(`${ws.name}!${r}: unsupported value ${String(v)}`);
    }
  }
  if (curRow) parts.push("</row>");
  const dim = ws.dimension ?? "A1";
  return (
    HEAD +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><dimension ref="${dim}"/>` +
    `<sheetData>${parts.join("")}</sheetData></worksheet>`
  );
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
  const sheetFiles = wb.sheets.map((ws, i) => {
    const xml = sheetXml(ws, sst, styles, wb.date1904);
    return [`xl/worksheets/sheet${i + 1}.xml`, xml] as [string, string];
  });

  const ct =
    HEAD +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    wb.sheets
      .map(
        (_, i) =>
          `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
      )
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
      `</sheets></workbook>`,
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
