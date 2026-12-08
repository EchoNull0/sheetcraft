// Tables (Insert ▸ Table in Excel): a named range with a header row, filter buttons, a style and an
// optional totals row. Each table is its own part (xl/tables/tableN.xml) linked from its sheet.
//
// The header cells and the table's column names must agree, or Excel repairs the file. With a
// header row, the names written are the header cells' text, so renaming a column means changing
// its header cell.
import { decodeRange, encodeAddress, encodeRange, rangesOverlap, type Range } from "./address.js";
import { attr, escapeAttr, escapeText, kid, kids, parseXml, text, unescapeOoxml, type XmlElement } from "./xml.js";
import { nsOf, rootAttrs, serialize, type Pkg, type Rel } from "./carry.js";
import type { CellValue, Workbook, Worksheet } from "./workbook.js";

/** What the totals row shows under a column. Every function but "custom" is a SUBTOTAL. */
export type TotalsFunction = "sum" | "min" | "max" | "average" | "count" | "countNums" | "stdDev" | "var" | "custom";

/** SUBTOTAL function numbers Excel uses for each totals function (the 10x forms skip hidden rows). */
const SUBTOTAL: Record<string, number> = { average: 101, countNums: 102, count: 103, max: 104, min: 105, stdDev: 107, sum: 109, var: 110 };
const FUNCTIONS = new Set(["sum", "min", "max", "average", "count", "countNums", "stdDev", "var", "custom"]);

export interface TableColumn {
  /**
   * The column's name. With a header row it is the header cell's text, which is what gets written:
   * change the header cell to rename the column. Without one, this is the name.
   */
  name: string;
  /**
   * Formula of a calculated column, without "=", as Excel stores it: `"Sales[[#This Row],[Price]]*2"`.
   * It tells Excel how to fill new rows; the cells keep their own formulas.
   */
  formula?: string;
  /** What the totals row shows for this column. The totals cell holds the formula itself (see addTable). */
  totalsRowFunction?: TotalsFunction;
  /** The formula of a "custom" totals function, without "=". */
  totalsRowFormula?: string;
  /** Text in the totals row instead of a function, such as "Total". */
  totalsRowLabel?: string;
  /** true hides this column's filter button (the others stay). */
  hiddenButton?: boolean;
}

export interface TableStyle {
  /** "TableStyleMedium2", "TableStyleLight1", … or a custom table style of the workbook. */
  name?: string;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  /** Banded rows. */
  showRowStripes?: boolean;
  /** Banded columns. */
  showColumnStripes?: boolean;
}

export interface Table {
  /** Used in formulas (`Sales[Amount]`); unique in the workbook, not a defined name. */
  name: string;
  /** The whole table, header and totals rows included: "A1:D10". */
  ref: string;
  /** One per column of `ref`, left to right. */
  columns: TableColumn[];
  /** false: no header row (and no filter buttons). Undefined means a header row. */
  headerRow?: boolean;
  /** A totals row as the last row of `ref`. */
  totalsRow?: boolean;
  /** false hides the filter buttons. Undefined means shown (when there is a header row). */
  autoFilter?: boolean;
  /** Undefined means no style: plain cells. */
  style?: TableStyle;
  comment?: string;
}

/** What addTable takes: a column can be just its name, and the column names can come from the header cells. */
export interface TableOptions {
  name: string;
  ref: string;
  /**
   * Column names or settings. With a header row they are written into the header cells; left out,
   * the header cells' text is used (empty ones become "Column1", "Column2", … as in Excel).
   */
  columns?: (string | TableColumn)[];
  headerRow?: boolean;
  totalsRow?: boolean;
  autoFilter?: boolean;
  /** Undefined means Excel's default for a new table (TableStyleMedium2, banded rows); null means none. */
  style?: TableStyle | null;
  comment?: string;
}

/**
 * Parts of a table we read but do not model: other attributes (styles of its areas, query table
 * settings, …), the filter and sort settings, extensions, and the parts it links to. Kept while the
 * table object is the one read and its range is unchanged.
 */
export interface TableSource {
  wb: Workbook;
  root: XmlElement;
  ref: string;
  pkg: Pkg;
  path: string;
  rels: Map<string, Rel>;
}
export const tableSources = new WeakMap<Table, TableSource>();
/** A column's unmodelled attributes and children (xmlColumnPr, extLst). */
const columnExtras = new WeakMap<TableColumn, XmlElement>();

// ---------- names ----------

/** Same rules as defined names: a letter, "_" or "\" first, then letters, digits, "_", "."; not a cell reference. */
export function checkTableName(name: string) {
  if (typeof name !== "string" || name.length > 255 || !/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name) || /^[A-Za-z]{1,3}\d+$/.test(name) || /^[rRcC]$/.test(name) || /^[rR]\d*[cC]\d*$/.test(name))
    throw new Error(`bad table name: "${name}"`);
}

/** A column name inside a structured reference: Sales[Unit Price], Sales[[Price (€)]], with ' before [ ] # '. */
export function structuredRef(table: string, column: string): string {
  const esc = column.replace(/['#[\]]/g, "'$&");
  return /[\t\n\r,:.'#"{}$^&*+=\-<>/[\]]/.test(column) ? `${table}[[${esc}]]` : `${table}[${esc}]`;
}

/** The formula a totals cell holds for a column, or undefined (label, none). */
export function totalsFormula(table: string, c: TableColumn): string | undefined {
  const f = c.totalsRowFunction;
  if (!f) return undefined;
  if (f === "custom") return c.totalsRowFormula;
  return `SUBTOTAL(${SUBTOTAL[f]},${structuredRef(table, c.name)})`;
}

// ---------- checks ----------

interface Shape {
  r: Range;
  header: boolean;
  totals: boolean;
}

function shape(ws: Worksheet, t: Table): Shape {
  let r: Range;
  try {
    r = decodeRange(t.ref);
  } catch {
    throw new Error(`${ws.name}: table ${t.name}: bad range "${t.ref}"`);
  }
  const header = t.headerRow !== false;
  const totals = t.totalsRow === true;
  const rows = r.bottom - r.top + 1;
  if (rows < (header ? 1 : 0) + (totals ? 1 : 0) + 1) throw new Error(`${ws.name}: table ${t.name}: ${t.ref} leaves no data row`);
  if (!Array.isArray(t.columns) || t.columns.length !== r.right - r.left + 1)
    throw new Error(`${ws.name}: table ${t.name}: ${r.right - r.left + 1} columns in ${t.ref}, ${t.columns?.length ?? 0} in columns`);
  return { r, header, totals };
}

/**
 * Column names as they will be written: the header cells' text with a header row, otherwise the
 * columns' names. `headerCell` gives a header cell's value.
 */
export function columnNames(ws: Worksheet, t: Table, headerCell: (row: number, col: number) => CellValue | undefined): string[] {
  const { r, header } = shape(ws, t);
  const seen = new Set<string>();
  return t.columns.map((c, i) => {
    let name: string;
    if (header) {
      const v = headerCell(r.top, r.left + i);
      const at = encodeAddress(r.top, r.left + i);
      if (typeof v !== "string" || v === "")
        throw new Error(`${ws.name}!${at}: header cell of table ${t.name} must hold the column name as text${typeof v === "string" || v == null ? "" : `, not ${String(v)}`}`);
      name = v;
    } else name = c.name;
    if (typeof name !== "string" || name === "") throw new Error(`${ws.name}: table ${t.name}: column ${i + 1} has no name`);
    if (name.length > 255) throw new Error(`${ws.name}: table ${t.name}: column name longer than 255 characters`);
    const k = name.toLowerCase();
    if (seen.has(k)) throw new Error(`${ws.name}: table ${t.name}: duplicate column name "${name}"`);
    seen.add(k);
    if (c.totalsRowFunction !== undefined && !FUNCTIONS.has(c.totalsRowFunction))
      throw new Error(`${ws.name}: table ${t.name}: bad totals function "${c.totalsRowFunction}"`);
    if (c.totalsRowFunction === "custom" && !c.totalsRowFormula) throw new Error(`${ws.name}: table ${t.name}: custom totals for "${name}" need totalsRowFormula`);
    return name;
  });
}

/** Names, ranges and overlaps of every table in the workbook; throws on the first problem. */
export function checkTables(wb: Workbook) {
  const names = new Set<string>();
  for (const n of wb.names) names.add(n.name.toLowerCase());
  const seen = new Set<string>();
  for (const ws of wb.sheets) checkSheetTables(ws, seen, names);
}

export function checkSheetTables(ws: Worksheet, seen: Set<string>, definedNames: Set<string>, tables: Table[] = ws.tables) {
  const placed: { name: string; r: Range }[] = [];
  for (const t of tables) {
    checkTableName(t.name);
    const k = t.name.toLowerCase();
    if (seen.has(k)) throw new Error(`duplicate table name: "${t.name}"`);
    if (definedNames.has(k)) throw new Error(`table name "${t.name}" is also a defined name`);
    seen.add(k);
    const { r } = shape(ws, t);
    for (const p of placed) if (rangesOverlap(r, p.r)) throw new Error(`${ws.name}: tables ${p.name} and ${t.name} overlap`);
    for (const m of ws.merges) if (rangesOverlap(r, decodeRange(m))) throw new Error(`${ws.name}: table ${t.name} overlaps merged cells ${m}`);
    placed.push({ name: t.name, r });
  }
}

// ---------- reading ----------

const bool = (v: string | undefined) => v === "1" || v === "true";
const attrsWithout = (el: XmlElement, skip: Set<string>) => {
  const out: Record<string, string> = {};
  for (const k in el.attrs) if (!skip.has(k)) out[k] = el.attrs[k];
  return out;
};
const TABLE_MODELLED = new Set(["id", "name", "displayName", "ref", "headerRowCount", "totalsRowCount", "comment"]);
const COLUMN_MODELLED = new Set(["id", "name", "totalsRowFunction", "totalsRowLabel"]);

/** A table part. `rels` are the part's own relationships (a query table, for example). */
export function readTable(xml: string, wb: Workbook, pkg: Pkg, path: string, rels: Map<string, Rel>): Table | undefined {
  const root = parseXml(xml);
  const ref = root.attrs.ref;
  const name = root.attrs.displayName ?? root.attrs.name;
  if (!ref || !name) return undefined;
  let r: Range;
  try {
    r = decodeRange(ref);
  } catch {
    return undefined;
  }
  const t: Table = { name, ref: encodeRange(r), columns: [] };
  if (root.attrs.headerRowCount === "0") t.headerRow = false;
  if (Number(root.attrs.totalsRowCount ?? 0) > 0) t.totalsRow = true;
  if (root.attrs.comment !== undefined) t.comment = root.attrs.comment;
  if (t.headerRow !== false && !kid(root, "autoFilter")) t.autoFilter = false;
  const hidden = new Set<number>();
  const af = kid(root, "autoFilter");
  for (const fc of af ? kids(af, "filterColumn") : []) if (bool(fc.attrs.hiddenButton)) hidden.add(Number(fc.attrs.colId));
  const cols = kid(root, "tableColumns");
  for (const c of cols ? kids(cols, "tableColumn") : []) {
    const col: TableColumn = { name: unescapeOoxml(c.attrs.name ?? "") };
    const calc = kid(c, "calculatedColumnFormula");
    if (calc) col.formula = text(calc);
    const f = c.attrs.totalsRowFunction;
    if (f && f !== "none") col.totalsRowFunction = f as TotalsFunction;
    const tf = kid(c, "totalsRowFormula");
    if (tf) col.totalsRowFormula = text(tf);
    if (c.attrs.totalsRowLabel !== undefined) col.totalsRowLabel = c.attrs.totalsRowLabel;
    if (hidden.has(t.columns.length)) col.hiddenButton = true;
    const extra = { ...c, attrs: attrsWithout(c, COLUMN_MODELLED), children: kids(c).filter((e) => e.name !== "calculatedColumnFormula" && e.name !== "totalsRowFormula") };
    if (Object.keys(extra.attrs).length || extra.children.length) columnExtras.set(col, extra);
    t.columns.push(col);
  }
  const si = kid(root, "tableStyleInfo");
  if (si) {
    const s: TableStyle = {};
    if (si.attrs.name !== undefined) s.name = si.attrs.name;
    for (const k of ["showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes"] as const) if (si.attrs[k] !== undefined) s[k] = bool(si.attrs[k]);
    t.style = s;
  }
  tableSources.set(t, { wb, root, ref: t.ref, pkg, path, rels });
  return t;
}

/** The tables a sheet's <tableParts> point at, in order. `file` gives a part's text. */
export function readTables(doc: XmlElement, rels: Map<string, Rel>, wb: Workbook, pkg: Pkg, file: (path: string) => string | undefined, relsOf: (path: string) => Map<string, Rel>): Table[] {
  const out: Table[] = [];
  const parts = kid(doc, "tableParts");
  for (const p of parts ? kids(parts, "tablePart") : []) {
    const rel = rels.get(attr(p, "id") ?? "");
    if (!rel || rel.external) continue;
    const xml = file(rel.target);
    if (xml === undefined) continue;
    const t = readTable(xml, wb, pkg, rel.target, relsOf(rel.target));
    if (t) out.push(t);
  }
  return out;
}

/** Paths of the table parts a sheet links to. */
export function tablePaths(rels: Map<string, Rel>): string[] {
  return [...rels.values()].filter((r) => !r.external && r.type.endsWith("/table")).map((r) => r.target);
}

// ---------- writing ----------

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
/** Excel writes line breaks and tabs in column names as _xHHHH_, as in cell text. */
const nameAttr = (n: string) => escapeAttr(n).replace(/&#(10|13|9);/g, (_, c: string) => `_x${Number(c).toString(16).padStart(4, "0")}_`);
const DXF_ATTRS = /DxfId$/;
const FOREIGN = new Set(["tableType", "connectionId", "uniqueName", "queryTableFieldId"]);

/**
 * A table part. `id` is unique in the workbook; `names` come from columnNames(). `wb` is the
 * workbook being written: style ids (dxf) and linked parts of a table read from another workbook
 * are dropped, they would point at the wrong things.
 */
export function tableXml(ws: Worksheet, t: Table, id: number, names: string[], wb: Workbook): { xml: string; src?: TableSource } {
  const { r, header, totals } = shape(ws, t);
  const src = tableSources.get(t);
  const same = src?.wb === wb;
  const ns = src ? nsOf(src.root) : new Map<string, string>();
  const kept = src && src.ref === encodeRange(r) ? src : undefined;
  // From another workbook, style ids and query table links would point at the wrong things.
  const keep = (k: string) => same || !(DXF_ATTRS.test(k) || FOREIGN.has(k));

  let a = ` id="${id}" name="${escapeAttr(t.name)}" displayName="${escapeAttr(t.name)}"`;
  if (t.comment !== undefined) a += ` comment="${escapeAttr(t.comment)}"`;
  a += ` ref="${encodeRange(r)}"`;
  // "1" is the default, but exceljs takes a table without it for one without a header row.
  a += ` headerRowCount="${header ? 1 : 0}"`;
  if (totals) a += ` totalsRowCount="1"`;
  if (src) {
    for (const k in src.root.attrs) {
      if (TABLE_MODELLED.has(k) || k.startsWith("xmlns") || k.endsWith(":Ignorable") || !keep(k)) continue;
      if (k === "totalsRowShown" && totals) continue;
      a += ` ${k}="${escapeAttr(src.root.attrs[k])}"`;
    }
  } else if (!totals) a += ` totalsRowShown="0"`;

  let body = "";
  if (header && t.autoFilter !== false) {
    const af = encodeRange({ ...r, bottom: r.bottom - (totals ? 1 : 0) });
    // Filter settings refer to columns by position: kept only while the range is the one read.
    const old = kept && kid(kept.root, "autoFilter");
    // Filter columns in column order, with hiddenButton from the model; then the rest (sortState).
    // When a button is hidden, every column gets one, saying hidden or not: exceljs reads them
    // by position, not by colId.
    const byCol = new Map<number, XmlElement>();
    for (const fc of old ? kids(old, "filterColumn") : []) byCol.set(Number(fc.attrs.colId), fc);
    const anyHidden = t.columns.some((c) => c.hiddenButton);
    let inner = "";
    for (let i = 0; i < t.columns.length; i++) {
      const fc = byCol.get(i);
      const attrs: Record<string, string> = { ...fc?.attrs, colId: String(i) };
      delete attrs.hiddenButton;
      if (anyHidden) attrs.hiddenButton = t.columns[i].hiddenButton ? "1" : "0";
      const children = fc ? kids(fc) : [];
      if (Object.keys(attrs).length === 1 && !children.length) continue;
      inner += serialize({ name: "filterColumn", qname: fc?.qname ?? "filterColumn", attrs, children }, ns);
    }
    if (old) inner += kids(old).filter((e) => e.name !== "filterColumn").map((e) => serialize(e, ns)).join("");
    body += inner ? `<autoFilter ref="${af}">${inner}</autoFilter>` : `<autoFilter ref="${af}"/>`;
  }
  const sort = kept && kid(kept.root, "sortState");
  if (sort) body += serialize(sort, ns);
  body += `<tableColumns count="${t.columns.length}">`;
  t.columns.forEach((c, i) => {
    let ca = ` id="${i + 1}" name="${nameAttr(names[i])}"`;
    if (c.totalsRowFunction) ca += ` totalsRowFunction="${c.totalsRowFunction}"`;
    if (c.totalsRowLabel !== undefined) ca += ` totalsRowLabel="${escapeAttr(c.totalsRowLabel)}"`;
    const extra = columnExtras.get(c);
    if (extra) for (const k in extra.attrs) if (keep(k)) ca += ` ${k}="${escapeAttr(extra.attrs[k])}"`;
    let inner = "";
    if (c.formula !== undefined) inner += `<calculatedColumnFormula>${escapeText(c.formula)}</calculatedColumnFormula>`;
    if (c.totalsRowFunction === "custom" && c.totalsRowFormula !== undefined) inner += `<totalsRowFormula>${escapeText(c.totalsRowFormula)}</totalsRowFormula>`;
    if (extra) inner += extra.children.map((e) => (typeof e === "string" ? "" : serialize(e, ns))).join("");
    body += inner ? `<tableColumn${ca}>${inner}</tableColumn>` : `<tableColumn${ca}/>`;
  });
  body += `</tableColumns>`;
  if (t.style) {
    const s = t.style;
    let sa = s.name !== undefined ? ` name="${escapeAttr(s.name)}"` : "";
    for (const k of ["showFirstColumn", "showLastColumn", "showRowStripes", "showColumnStripes"] as const) sa += ` ${k}="${s[k] ? 1 : 0}"`;
    body += `<tableStyleInfo${sa}/>`;
  }
  const ext = src ? kid(src.root, "extLst") : undefined;
  if (ext) body += serialize(ext, ns);
  const xml = HEAD + `<table xmlns="${NS_MAIN}"${src ? rootAttrs(src.root, []) : ""}${a}>${body}</table>`;
  return { xml, src: same && src!.rels.size ? src : undefined };
}

// ---------- building ----------

/** Make a table from options, filling header and totals cells as Excel does. Used by ws.addTable. */
export function buildTable(ws: Worksheet, o: TableOptions): Table {
  checkTableName(o.name);
  for (const t of ws.tables) if (t.name.toLowerCase() === o.name.toLowerCase()) throw new Error(`duplicate table name: "${o.name}"`);
  const r = decodeRange(o.ref);
  const width = r.right - r.left + 1;
  if (o.columns && o.columns.length !== width) throw new Error(`table ${o.name}: ${width} columns in ${o.ref}, ${o.columns.length} given`);
  const header = o.headerRow !== false;
  const columns: TableColumn[] = [];
  for (let i = 0; i < width; i++) {
    const given = o.columns?.[i];
    let col: TableColumn;
    if (given !== undefined) col = typeof given === "string" ? { name: given } : { ...given };
    else if (header) {
      const v = ws.getCell(r.top, r.left + i)?.value;
      if (v instanceof Date || (typeof v === "object" && v !== null)) throw new Error(`${ws.name}!${encodeAddress(r.top, r.left + i)}: a header cell needs text`);
      col = { name: v === null || v === undefined || v === "" ? `Column${i + 1}` : String(v) };
    } else col = { name: `Column${i + 1}` };
    columns.push(col);
  }
  const t: Table = { name: o.name, ref: encodeRange(r), columns };
  if (!header) t.headerRow = false;
  if (o.totalsRow) t.totalsRow = true;
  if (o.autoFilter === false) t.autoFilter = false;
  if (o.style !== null) t.style = o.style ?? { name: "TableStyleMedium2", showFirstColumn: false, showLastColumn: false, showRowStripes: true, showColumnStripes: false };
  if (o.comment !== undefined) t.comment = o.comment;
  // Check the shape and names before touching any cell.
  const names = columnNames(ws, t, (_row, col) => columns[col - r.left].name);
  checkSheetTables(ws, new Set(), new Set(), [...ws.tables, t]);
  if (header) names.forEach((n, i) => (ws.cell(r.top, r.left + i).value = n));
  if (t.totalsRow) {
    columns.forEach((c, i) => {
      const f = totalsFormula(t.name, c);
      if (c.totalsRowLabel !== undefined) ws.cell(r.bottom, r.left + i).value = c.totalsRowLabel;
      else if (f !== undefined) {
        const cell = ws.cell(r.bottom, r.left + i);
        cell.value = null;
        cell.formula = f;
      }
    });
  }
  ws.tables.push(t);
  return t;
}
