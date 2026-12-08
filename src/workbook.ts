import { decodeAddress, encodeAddress } from "./address.js";
import type { Style } from "./styles.js";

/** An Excel error value such as #DIV/0! or #N/A. */
export class CellError {
  constructor(readonly code: string) {}
  toString() {
    return this.code;
  }
}

export type CellValue = string | number | boolean | Date | CellError | null;

export class Cell {
  value: CellValue = null;
  /** Formula without the leading "=". `value` holds the last calculated result, if any. */
  formula?: string;
  /** Number format code, e.g. "0.00%" or "yyyy-mm-dd". Undefined means General. */
  numFmt?: string;
  /**
   * Font, fill, border, alignment and protection. Styles read from a file are frozen and may be
   * shared by many cells; assign a new object to change one:
   * `cell.style = { ...cell.style, font: { ...cell.style?.font, bold: true } }`.
   */
  style?: Style;
  constructor(
    readonly row: number,
    readonly col: number,
  ) {}
  get address() {
    return encodeAddress(this.row, this.col);
  }
}

const key = (row: number, col: number) => row * 16385 + col;

export class Worksheet {
  /** Cells keyed internally by position; use cell()/getCell()/cells(). */
  private readonly map = new Map<number, Cell>();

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
    this.map.delete(key(row, col));
  }

  /** All cells in row-major order. */
  cells(): Cell[] {
    return [...this.map.values()].sort((a, b) => a.row - b.row || a.col - b.col);
  }

  get lastRow(): number {
    let m = 0;
    for (const c of this.map.values()) if (c.row > m) m = c.row;
    return m;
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

export function validateSheetName(name: string) {
  if (name.length < 1 || name.length > 31) throw new Error(`sheet name must be 1-31 characters: "${name}"`);
  if (/[\\/?*[\]:]/.test(name)) throw new Error(`sheet name contains a forbidden character: "${name}"`);
  if (name.startsWith("'") || name.endsWith("'")) throw new Error(`sheet name cannot start or end with ': "${name}"`);
  if (name.toLowerCase() === "history") throw new Error(`"History" is a reserved sheet name`);
}

export class Workbook {
  readonly sheets: Worksheet[] = [];
  /** Use the 1904 date system (old Mac Excel files). */
  date1904 = false;

  addSheet(name?: string): Worksheet {
    const n = name ?? `Sheet${this.sheets.length + 1}`;
    if (this.sheet(n)) throw new Error(`duplicate sheet name: "${n}"`);
    const ws = new Worksheet(n);
    this.sheets.push(ws);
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
    if (i >= 0) this.sheets.splice(i, 1);
  }
}
