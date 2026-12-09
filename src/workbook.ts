import type { DocumentProperties } from "./props.js";
import { decodeAddress, decodeRange, encodeAddress, encodeRange, nameToCol, rangesOverlap, MAX_ROWS } from "./address.js";
import { deepFreeze, type Color, type Font, type NamedStyle, type Style } from "./styles.js";
import { palettes, resolveColor } from "./color.js";
import type { ConditionalFormat } from "./cf.js";
import type { AutoFilter } from "./filter.js";
import { buildTable, type Table, type TableOptions } from "./table.js";
import { buildPicture, type AddPictureOptions, type Picture } from "./picture.js";
import { owners, shiftRows } from "./rows.js";
import { getPrintArea, getPrintTitles, setPrintArea, setPrintTitles, type PrintTitles } from "./print.js";
import type { HeaderFooter, OutlineSummary, PageMargins, PageSetup, PrintOptions, SheetProtection, SheetView } from "./page.js";
import { sheetPasswordHash } from "./page.js";

/** An Excel error value such as #DIV/0! or #N/A. */
export class CellError {
  constructor(readonly code: string) {}
  toString() {
    return this.code;
  }
}

export type CellValue = string | number | boolean | Date | CellError | null;

/**
 * A piece of text with its own font, for text that is partly bold, colored, etc. A run without a
 * font uses the cell's font. A run's font is complete as Excel writes it; when writing, missing
 * properties are filled in from the cell's font.
 */
export interface TextRun {
  text: string;
  font?: Font;
}

export class Cell {
  #value: CellValue = null;
  #richText?: readonly TextRun[];
  /** The value. Setting it drops `richText`. Rich text reads as its plain string. */
  get value(): CellValue {
    return this.#value;
  }
  set value(v: CellValue) {
    this.#value = v;
    this.#richText = undefined;
  }
  /**
   * Text with formatting inside the cell, as runs; undefined for plain text. Setting it also sets
   * `value` to the joined text; the runs are copied and frozen, so assign a new array to change them.
   * Formula results are always plain.
   */
  get richText(): readonly TextRun[] | undefined {
    return this.#richText;
  }
  set richText(runs: readonly TextRun[] | undefined) {
    if (runs === undefined) {
      this.#richText = undefined;
      return;
    }
    const copy = runs.map((r) => {
      if (typeof r?.text !== "string") throw new TypeError("a text run needs a text string");
      return deepFreeze(r.font ? { text: r.text, font: copyFont(r.font) } : { text: r.text });
    });
    this.#value = copy.map((r) => r.text).join("");
    this.#richText = Object.freeze(copy);
  }
  /** Formula without the leading "=". `value` holds the last calculated result, if any. */
  formula?: string;
  /**
   * For an array formula (entered with Ctrl+Shift+Enter): the range its results fill, such as
   * "C1:C5", with this cell at its top-left. The other cells of the range hold only their values.
   * Undefined for an ordinary formula.
   */
  arrayRange?: string;
  /** Number format code, e.g. "0.00%" or "yyyy-mm-dd". Undefined means General. */
  numFmt?: string;
  /**
   * Font, fill, border, alignment and protection. Styles read from a file are frozen and may be
   * shared by many cells; assign a new object to change one:
   * `cell.style = { ...cell.style, font: { ...cell.style?.font, bold: true } }`.
   */
  style?: Style;
  /**
   * The named cell style the cell is based on ("Good", "Heading 1", …; one of `wb.cellStyles`).
   * Undefined means Normal. Setting it does not change how the cell looks, `style` and `numFmt` do;
   * `wb.applyCellStyle` sets all three.
   */
  styleName?: string;
  /** Link target: a URL ("https://…", "mailto:…") or a place in the workbook starting with "#" ("#Sheet2!A1"). */
  hyperlink?: string;
  /** Text shown when hovering over the link. */
  hyperlinkTooltip?: string;
  /**
   * When the link covers more than this cell, the whole range ("A1:C1"); this cell is its top-left.
   * Clicking any cell in the range follows the link.
   */
  hyperlinkRange?: string;
  /** A note (Excel's classic cell comment), shown when hovering over the cell. */
  note?: Note;
  constructor(
    readonly row: number,
    readonly col: number,
  ) {}
  get address() {
    return encodeAddress(this.row, this.col);
  }
}

/**
 * A cell note. Excel usually starts the text with "Author:" on its own line; that is part of `text`.
 * Formatting inside a note's text is read as plain text.
 */
export interface Note {
  text: string;
  author?: string;
}

const copyFont = (f: Font): Font => (f.color ? { ...f, color: { ...f.color } } : { ...f });

const key = (row: number, col: number) => row * 16385 + col;

export interface ColumnInfo {
  /** Width in characters of the default font's digit, as Excel shows it. */
  width?: number;
  hidden?: boolean;
  /** Group level 1-7 (Data ▸ Group); undefined means not grouped. */
  outlineLevel?: number;
  /** Set on the column after a collapsed group (its summary column); the grouped columns are also hidden. */
  collapsed?: boolean;
  /**
   * Format of the whole column: number format, style and named cell style, as on a cell. Excel uses it
   * for the column's empty cells and gives it to cells typed in later. Cells that exist keep their own
   * format (a cell without one shows General, not the column's); setting this does not change them.
   */
  numFmt?: string;
  /** See numFmt. Frozen when read from a file; assign a new object to change it. */
  style?: Style;
  /** See numFmt. One of `wb.cellStyles`; undefined means Normal. */
  styleName?: string;
}

export interface RowInfo {
  /** Height in points. */
  height?: number;
  hidden?: boolean;
  /** Group level 1-7 (Data ▸ Group); undefined means not grouped. */
  outlineLevel?: number;
  /** Set on the row below a collapsed group (its summary row); the grouped rows are also hidden. */
  collapsed?: boolean;
  /**
   * Format of the whole row: number format, style and named cell style, as on a cell. Excel uses it
   * for the row's empty cells and gives it to cells typed in later. Cells that exist keep their own
   * format (a cell without one shows General, not the row's); setting this does not change them.
   */
  numFmt?: string;
  /** See numFmt. Frozen when read from a file; assign a new object to change it. */
  style?: Style;
  /** See numFmt. One of `wb.cellStyles`; undefined means Normal. */
  styleName?: string;
}

export type ValidationType = "any" | "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom";
export type ValidationOperator =
  | "between"
  | "notBetween"
  | "equal"
  | "notEqual"
  | "lessThan"
  | "lessThanOrEqual"
  | "greaterThan"
  | "greaterThanOrEqual";

/**
 * A data validation rule (Data ▸ Data Validation in Excel).
 *
 * Formulas are written without "=". A fixed list is a quoted, comma-separated string:
 * `formula1: '"Yes,No"'` (see listFormula()); a list from cells is a range: `"$D$1:$D$5"`.
 * Dates and times are serial numbers or formulas such as `"DATE(2026,1,1)"`.
 */
export interface DataValidation {
  /** Cells it applies to: one or more ranges separated by spaces, "A2:A100 C2". */
  ref: string;
  /** "any" only shows the input message and checks nothing. */
  type: ValidationType;
  /** Comparison for whole, decimal, date, time and textLength. Undefined means "between". */
  operator?: ValidationOperator;
  formula1?: string;
  /** Upper bound for between and notBetween. */
  formula2?: string;
  /** Empty cells pass. */
  allowBlank?: boolean;
  /** Hide the in-cell drop-down arrow of a list. (The file stores this as showDropDown, with the meaning reversed.) */
  hideDropDown?: boolean;
  showInputMessage?: boolean;
  /** Input message title, up to 32 characters. */
  promptTitle?: string;
  /** Input message, up to 255 characters. */
  prompt?: string;
  showErrorMessage?: boolean;
  /** Undefined means "stop" (reject the value). */
  errorStyle?: "stop" | "warning" | "information";
  /** Error title, up to 32 characters. */
  errorTitle?: string;
  /** Error message, up to 255 characters. */
  error?: string;
}

/**
 * The formula1 for a fixed drop-down list: `listFormula(["Yes", "No"])` → `"Yes,No"` (with the quotes).
 * Excel has no way to put a comma inside an item, and the whole list must fit in 255 characters.
 */
export function listFormula(items: string[]): string {
  if (!items.length) throw new Error("a list needs at least one item");
  for (const s of items) if (s.includes(",")) throw new Error(`list items cannot contain commas: "${s}"`);
  const f = `"${items.join(",").replace(/"/g, '""')}"`;
  if (f.length > 257) throw new Error("list longer than 255 characters; put the items in cells and use a range");
  return f;
}

/** Frozen rows at the top and columns at the left. */
export interface Freeze {
  rows: number;
  cols: number;
}

export class Worksheet {
  /** Cells keyed internally by position; use cell()/getCell()/cells(). */
  private readonly map = new Map<number, Cell>();
  /** Bumped whenever a cell is added or removed, so indexes over the cells know to rebuild. */
  private version = 0;
  /** Merged ranges as "A1:B2". Use merge()/unmerge() to keep them valid. */
  readonly merges: string[] = [];
  /** Column widths and visibility by 1-based column number. Use column(). */
  readonly columns = new Map<number, ColumnInfo>();
  /** Row heights and visibility by 1-based row number. Use row(). */
  readonly rows = new Map<number, RowInfo>();
  /** Frozen panes, e.g. { rows: 1, cols: 0 } keeps the header row in view. */
  freeze?: Freeze;
  /** Data validation rules, checked when the file is written. */
  readonly validations: DataValidation[] = [];
  /** Conditional formatting: rules over ranges, checked when the file is written. */
  readonly conditionalFormats: ConditionalFormat[] = [];
  /**
   * The sheet's filter buttons (Data ▸ Filter) and their criteria. Rows the criteria leave out are
   * hidden through row(n).hidden; nothing here works that out.
   */
  autoFilter?: AutoFilter;
  /** Tables (Insert ▸ Table), checked when the file is written. Add them with addTable(). */
  readonly tables: Table[] = [];
  /**
   * Pictures on the sheet, in drawing order (later ones on top). Add them with addPicture(). Charts
   * and shapes in a file read are kept and written back around them.
   */
  readonly pictures: Picture[] = [];
  /** Hidden from the tab bar; "veryHidden" can only be shown again by a macro. Undefined means visible. */
  state?: "hidden" | "veryHidden";
  /** Color of the sheet's tab. */
  tabColor?: Color;
  /** Whether outline summary rows sit below and summary columns to the right of their details. */
  outlineSummary?: OutlineSummary;
  /** On-screen view: zoom, gridlines, headings, right to left. */
  view?: SheetView;
  /** Page margins in inches. */
  margins?: PageMargins;
  printOptions?: PrintOptions;
  /** Paper size, orientation, scale or fit to pages. */
  pageSetup?: PageSetup;
  /** Text printed at the top and bottom of every page. */
  headerFooter?: HeaderFooter;
  /** Sheet protection flags and password hash; undefined means not protected. */
  protection?: SheetProtection;
  /** Manual page breaks: a break after each of these rows (1-based), sorted. */
  rowBreaks: number[] = [];
  /** Manual page breaks after each of these columns (1-based). */
  colBreaks: number[] = [];

  /**
   * Cells printed, as ranges ("A1:F40"); undefined prints everything used. Kept in the workbook's
   * sheet-local defined name _xlnm.Print_Area, so the sheet must be in a workbook to set it.
   */
  get printArea(): string[] | undefined {
    return getPrintArea(owners.get(this), this);
  }
  set printArea(areas: string | string[] | undefined) {
    setPrintArea(owners.get(this), this, areas);
  }
  /** Rows ("1:2") and columns ("A:B") repeated on every page, kept in the name _xlnm.Print_Titles. */
  get printTitles(): PrintTitles | undefined {
    return getPrintTitles(owners.get(this), this);
  }
  set printTitles(titles: PrintTitles | undefined) {
    setPrintTitles(owners.get(this), this, titles);
  }

  /**
   * Protects the sheet. With a password, stores Excel's old 16-bit hash (a deterrent, not security).
   * `options` sets flags such as { formatCells: false } to allow an action.
   */
  protect(password?: string, options: Omit<SheetProtection, "password" | "algorithmName" | "hashValue" | "saltValue" | "spinCount"> = {}): void {
    this.protection = { sheet: true, ...options, ...(password ? { password: sheetPasswordHash(password) } : {}) };
  }
  /** Removes sheet protection. */
  unprotect(): void {
    this.protection = undefined;
  }

  constructor(public name: string) {
    validateSheetName(name);
  }

  /** Get or create a cell. Accepts "B3" or (row, col). */
  cell(ref: string): Cell;
  cell(row: number, col: number): Cell;
  cell(a: string | number, b?: number): Cell {
    const { row, col } = typeof a === "string" ? decodeAddress(a) : { row: a, col: b! };
    encodeAddress(row, col); // validates range
    const k = key(row, col);
    let c = this.map.get(k);
    if (!c) {
      c = new Cell(row, col);
      this.map.set(k, c);
      this.version++;
      indexAdd(this, c);
    }
    return c;
  }

  /** Get a cell without creating it. */
  getCell(ref: string): Cell | undefined;
  getCell(row: number, col: number): Cell | undefined;
  getCell(a: string | number, b?: number): Cell | undefined {
    const { row, col } = typeof a === "string" ? decodeAddress(a) : { row: a, col: b! };
    return this.map.get(key(row, col));
  }

  /** Set a value (and optionally a number format) in one call. */
  set(ref: string, value: CellValue, numFmt?: string): Cell {
    const c = this.cell(ref);
    c.value = value;
    if (numFmt !== undefined) c.numFmt = numFmt;
    return c;
  }

  get(ref: string): CellValue {
    return this.getCell(ref)?.value ?? null;
  }

  /** Append a row of values after the last used row. */
  addRow(values: CellValue[]): number {
    const row = this.lastRow + 1;
    values.forEach((v, i) => {
      if (v !== null && v !== undefined) this.cell(row, i + 1).value = v;
    });
    return row;
  }

  deleteCell(ref: string) {
    const { row, col } = decodeAddress(ref);
    if (this.map.delete(key(row, col))) this.version++;
  }

  /** Column settings (created on first use). Accepts a number or a letter name such as "C". */
  column(col: number | string): ColumnInfo {
    const n = typeof col === "string" ? nameToCol(col) : col;
    encodeAddress(1, n);
    let c = this.columns.get(n);
    if (!c) this.columns.set(n, (c = {}));
    return c;
  }

  /** Row settings (created on first use). */
  row(row: number): RowInfo {
    if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) throw new RangeError(`row out of range: ${row}`);
    let r = this.rows.get(row);
    if (!r) this.rows.set(row, (r = {}));
    return r;
  }

  /** Merge a range such as "A1:C2". Throws if it overlaps an existing merge or is a single cell. */
  merge(ref: string) {
    const r = decodeRange(ref);
    if (r.top === r.bottom && r.left === r.right) throw new Error(`cannot merge a single cell: ${ref}`);
    for (const m of this.merges)
      if (rangesOverlap(r, decodeRange(m))) throw new Error(`${ref} overlaps merged range ${m}`);
    this.merges.push(encodeRange(r));
  }

  /**
   * Turn a range into a table, as Insert ▸ Table does: the header cells get the column names (or
   * give them, when no names are passed), and a totals row gets its labels and SUBTOTAL formulas.
   * `ws.addTable({ name: "Sales", ref: "A1:C20", totalsRow: true, columns: ["Item", "Qty", { name: "Amount", totalsRowFunction: "sum" }] })`
   */
  addTable(options: TableOptions): Table {
    return buildTable(this, options);
  }

  /**
   * Place a picture (PNG, JPEG, GIF, BMP; others with { type }). At one cell ("B2") it keeps its
   * size in pixels (its own, or { width, height }); over a range ("B2:E10") it fills the range
   * and moves with it, as a picture Excel inserts. Returns the picture, whose anchor can be changed.
   */
  addPicture(data: Uint8Array, at: string, options: AddPictureOptions = {}): Picture {
    const p = buildPicture(data, at, options, decodeRange);
    this.pictures.push(p);
    return p;
  }

  /**
   * Insert `count` empty rows before row `at`, as Excel's Insert ▸ Sheet Rows: cells below move
   * down, and formulas (on every sheet of the workbook), defined names, merges, links, validation,
   * conditional formatting, the filter, tables and pictures follow them; ranges that span `at` grow.
   * The new rows are blank. Throws, changing nothing, if cells would be pushed off the sheet or an
   * array formula split.
   */
  insertRows(at: number, count = 1): void {
    if (!Number.isInteger(count) || count < 0) throw new RangeError(`row count must be a whole number ≥ 0: ${count}`);
    shiftRows(this, { at, count });
  }

  /**
   * Delete `count` rows starting at row `at`, as Excel's Delete ▸ Sheet Rows: their cells go, cells
   * below move up, and what points at cells follows; references to deleted cells become #REF!,
   * ranges shrink, and merges, rules and pictures left with no rows go. Throws, changing nothing,
   * if it would split an array formula or delete a table's header or totals row without the table.
   */
  deleteRows(at: number, count = 1): void {
    if (!Number.isInteger(count) || count < 0) throw new RangeError(`row count must be a whole number ≥ 0: ${count}`);
    shiftRows(this, { at, count: -count });
  }

  /**
   * Insert `count` empty columns before column `at` (a number or a letter such as "C"), as Excel's
   * Insert ▸ Sheet Columns: cells to the right move over, and formulas (on every sheet), defined
   * names, merges, links, validation, conditional formatting, the filter, tables and pictures follow
   * them; ranges that span `at` grow. A table the new columns land inside gets table columns named
   * "Column1", … with header cells. The new columns are blank, with no width or format. Throws,
   * changing nothing, if cells would be pushed off the sheet or an array formula split.
   */
  insertColumns(at: number | string, count = 1): void {
    if (!Number.isInteger(count) || count < 0) throw new RangeError(`column count must be a whole number ≥ 0: ${count}`);
    shiftRows(this, { at: typeof at === "string" ? nameToCol(at) : at, count, cols: true });
  }

  /**
   * Delete `count` columns starting at column `at` (a number or a letter), as Excel's Delete ▸ Sheet
   * Columns: their cells go, cells to the right move left, and what points at cells follows;
   * references to deleted cells become #REF!, ranges shrink, and merges, rules, pictures and table
   * columns left with no columns go. Throws, changing nothing, if it would split an array formula.
   */
  deleteColumns(at: number | string, count = 1): void {
    if (!Number.isInteger(count) || count < 0) throw new RangeError(`column count must be a whole number ≥ 0: ${count}`);
    shiftRows(this, { at: typeof at === "string" ? nameToCol(at) : at, count: -count, cols: true });
  }

  /** Remove the table with this name (case-insensitive); its cells stay. Returns whether one was removed. */
  removeTable(name: string): boolean {
    const i = this.tables.findIndex((t) => t.name.toLowerCase() === name.toLowerCase());
    if (i >= 0) this.tables.splice(i, 1);
    return i >= 0;
  }

  /** Remove the merge that covers the given cell or range; returns whether one was removed. */
  unmerge(ref: string): boolean {
    const r = decodeRange(ref);
    const i = this.merges.findIndex((m) => rangesOverlap(r, decodeRange(m)));
    if (i < 0) return false;
    this.merges.splice(i, 1);
    return true;
  }

  /** All cells in row-major order. */
  cells(): Cell[] {
    return [...this.map.values()].sort((a, b) => a.row - b.row || a.col - b.col);
  }

  get lastRow(): number {
    return rowIndex(this).last;
  }

  /** Used range as A1 reference, or undefined if empty. */
  get dimension(): string | undefined {
    if (this.map.size === 0) return undefined;
    let r1 = Infinity, c1 = Infinity, r2 = 0, c2 = 0;
    for (const c of this.map.values()) {
      r1 = Math.min(r1, c.row);
      c1 = Math.min(c1, c.col);
      r2 = Math.max(r2, c.row);
      c2 = Math.max(c2, c.col);
    }
    const a = encodeAddress(r1, c1);
    const b = encodeAddress(r2, c2);
    return a === b ? a : `${a}:${b}`;
  }

  /** Values as a 2D array from A1 to the last used cell (empty cells are null). */
  toArray(): CellValue[][] {
    const out: CellValue[][] = [];
    for (const c of this.map.values()) {
      while (out.length < c.row) out.push([]);
      const r = out[c.row - 1];
      while (r.length < c.col) r.push(null);
      r[c.col - 1] = c.value;
    }
    let width = 0;
    for (const r of out) if (r.length > width) width = r.length;
    for (const r of out) while (r.length < width) r.push(null);
    return out;
  }
}

/**
 * Remove and return the cells in rows up to `lastRow`, row-major. For the streaming writer, which
 * writes rows out and forgets them.
 */
export function takeCells(ws: Worksheet, lastRow: number): Cell[] {
  const map = ws["map"];
  const out: Cell[] = [];
  for (const [k, c] of map)
    if (c.row <= lastRow) {
      out.push(c);
      map.delete(k);
    }
  ws["version"]++;
  return out.sort((a, b) => a.row - b.row || a.col - b.col);
}

/** Put cells made elsewhere (by the streaming reader) into an empty sheet. */
export function putCells(ws: Worksheet, cells: Cell[]): void {
  const map = ws["map"];
  for (const c of cells) map.set(key(c.row, c.col), c);
  ws["version"]++;
}

interface RowIndex {
  version: number;
  rows: Map<number, Cell[]>;
  /** The highest row number with a cell. */
  last: number;
}
const rowIndexes = new WeakMap<Worksheet, RowIndex>();

function rowIndex(ws: Worksheet): RowIndex {
  const v = ws["version"];
  const known = rowIndexes.get(ws);
  if (known && known.version === v) return known;
  const rows = new Map<number, Cell[]>();
  let last = 0;
  for (const c of ws.cells()) {
    let list = rows.get(c.row);
    if (!list) rows.set(c.row, (list = []));
    list.push(c);
    last = c.row;
  }
  const index = { version: v, rows, last };
  rowIndexes.set(ws, index);
  return index;
}

/**
 * A new cell goes into the row index, if there is one and it was up to date, so filling a sheet
 * row by row does not rebuild the index each time. A cell that would come before an existing row
 * leaves the index to be rebuilt, as the rows are kept in order.
 */
function indexAdd(ws: Worksheet, c: Cell) {
  const known = rowIndexes.get(ws);
  if (!known || known.version !== ws["version"] - 1) return;
  let list = known.rows.get(c.row);
  if (!list) {
    if (c.row < known.last) return;
    known.rows.set(c.row, (list = []));
    known.last = c.row;
  }
  let i = list.length;
  while (i > 0 && list[i - 1].col > c.col) i--;
  list.splice(i, 0, c);
  known.version++;
}

/** The sheet's cells by row (in row order), each row's cells by column; rebuilt only when needed. */
export function cellsByRow(ws: Worksheet): Map<number, Cell[]> {
  return rowIndex(ws).rows;
}

/** Number of cells a sheet holds. */
export const cellCount = (ws: Worksheet) => ws["map"].size;

export function validateSheetName(name: string) {
  if (name.length < 1 || name.length > 31) throw new Error(`sheet name must be 1-31 characters: "${name}"`);
  if (/[\\/?*[\]:]/.test(name)) throw new Error(`sheet name contains a forbidden character: "${name}"`);
  if (name.startsWith("'") || name.endsWith("'")) throw new Error(`sheet name cannot start or end with ': "${name}"`);
  if (name.toLowerCase() === "history") throw new Error(`"History" is a reserved sheet name`);
}

/** A defined name: a named cell, range, constant or formula. */
export interface DefinedName {
  name: string;
  /** What it refers to, without "=": "Sheet1!$A$1:$B$5", "0.08", "SUM(Data!$B:$B)". */
  ref: string;
  /** Sheet name if the name is local to one sheet; undefined for workbook scope. */
  sheet?: string;
  hidden?: boolean;
  comment?: string;
}

export class Workbook {
  readonly sheets: Worksheet[] = [];
  /** Defined names. Built-in names such as print areas use the "_xlnm." prefix. */
  readonly names: DefinedName[] = [];
  /** Use the 1904 date system (old Mac Excel files). */
  date1904 = false;
  /**
   * The font cells use unless their style says otherwise. Read from the file; undefined means
   * Calibri 11. When writing, a style's font is filled in from this one.
   */
  defaultFont?: Font;
  /**
   * Named cell styles (Excel's Cell Styles gallery), without Normal. Read from the file; a cell's
   * `styleName` must be one of these when writing. Names are case-insensitive, as in Excel.
   */
  readonly cellStyles: NamedStyle[] = [];
  /** Title, author, dates and the other document properties. Read from the file; written as they are. */
  properties: DocumentProperties = {};

  /** Find a named cell style, case-insensitive. */
  cellStyle(name: string): NamedStyle | undefined {
    const lower = name.toLowerCase();
    return this.cellStyles.find((s) => s.name.toLowerCase() === lower);
  }

  /**
   * Give a cell a named style: its name, formatting and number format. "Normal" clears all three.
   * Later changes to the named style do not reach cells it was applied to, as with Excel's own files.
   */
  applyCellStyle(cell: Cell, name: string): void {
    if (name.toLowerCase() === "normal") {
      cell.styleName = cell.style = cell.numFmt = undefined;
      return;
    }
    const ns = this.cellStyle(name);
    if (!ns) throw new Error(`no cell style named "${name}"`);
    cell.styleName = ns.name;
    cell.style = ns.style;
    cell.numFmt = ns.numFmt;
  }

  /**
   * The RGB Excel shows for a color, as ARGB ("FFD9E1F2"): theme colors are looked up in this
   * file's theme (Office's default theme for a new workbook), indexed colors in its palette, and
   * the tint is applied. Undefined for automatic and system colors, which depend on where they are used.
   */
  resolveColor(color: Color | undefined): string | undefined {
    return resolveColor(color, palettes.get(this));
  }

  addSheet(name?: string): Worksheet {
    const n = name ?? `Sheet${this.sheets.length + 1}`;
    if (this.sheet(n)) throw new Error(`duplicate sheet name: "${n}"`);
    const ws = new Worksheet(n);
    this.sheets.push(ws);
    owners.set(ws, this);
    return ws;
  }

  /** Find a sheet by name (case-insensitive, as Excel does) or 0-based index. */
  sheet(nameOrIndex: string | number): Worksheet | undefined {
    if (typeof nameOrIndex === "number") return this.sheets[nameOrIndex];
    const lower = nameOrIndex.toLowerCase();
    return this.sheets.find((s) => s.name.toLowerCase() === lower);
  }

  removeSheet(name: string) {
    const i = this.sheets.findIndex((s) => s.name.toLowerCase() === name.toLowerCase());
    if (i < 0) return;
    const removed = this.sheets[i].name.toLowerCase();
    this.sheets.splice(i, 1);
    for (let j = this.names.length - 1; j >= 0; j--) if (this.names[j].sheet?.toLowerCase() === removed) this.names.splice(j, 1);
  }
}
