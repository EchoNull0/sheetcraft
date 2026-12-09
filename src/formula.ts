// Moving a formula to another cell, as Excel does when it fills or copies one: relative references
// move with it, absolute ($) ones stay. Used to expand shared formulas, which a file stores once
// for a block of cells (Excel's fill-down).

import { MAX_COLS, MAX_ROWS, colToName, nameToCol } from "./address.js";

const WORD = /[A-Za-z0-9_.\\]/;

/** A cell, column or row part: "$A$1", "A", "$3". */
const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})/;
const CELLS = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7}):(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})/;
const COLS = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/;
const ROWS = /^(\$?)([0-9]{1,7}):(\$?)([0-9]{1,7})/;

/** One end of a reference: a cell ("$A1"), or only a column ("A") or a row ("3") of a column or row range. */
export interface RefEnd {
  col?: number;
  colAbs?: boolean;
  row?: number;
  rowAbs?: boolean;
}

/** A reference found in a formula: one cell, or a range from `a` to `b`. */
export interface FormulaRef {
  /** The sheet named before "!", unquoted; undefined when the reference is to the formula's own sheet. */
  sheet?: string;
  /** In another workbook ([1]Sheet!A1) or across sheets (Sheet1:Sheet3!A1): `sheet` is not one of ours. */
  elsewhere?: boolean;
  a: RefEnd;
  b?: RefEnd;
}

/** A reference written back: `$A$1`, `A1:B2`, `A:C`, `$3:5`. */
export function refText(r: { a: RefEnd; b?: RefEnd }): string {
  const end = (e: RefEnd) =>
    (e.col !== undefined ? (e.colAbs ? "$" : "") + colToName(e.col) : "") + (e.row !== undefined ? (e.rowAbs ? "$" : "") + e.row : "");
  return r.b ? `${end(r.a)}:${end(r.b)}` : end(r.a);
}

/**
 * Rewrite each A1-style reference in a formula. `fn` returns the reference's new text (without its
 * sheet), or undefined to keep it as written. Text in quotes, structured references ([…]), names
 * and functions are left alone.
 */
export function mapRefs(formula: string, fn: (ref: FormulaRef) => string | undefined): string {
  let out = "";
  let i = 0;
  const n = formula.length;
  let sheetAt = -1; // where a reference after "Sheet!" starts
  let sheet: { name: string; elsewhere: boolean } | undefined;
  const col = (abs: string, name: string): RefEnd | undefined => {
    const c = nameToColOrZero(name);
    return c ? { col: c, colAbs: !!abs } : undefined;
  };
  const row = (abs: string, digits: string): RefEnd | undefined => {
    const r = Number(digits);
    return r >= 1 && r <= MAX_ROWS ? { row: r, rowAbs: !!abs } : undefined;
  };
  const cell = (c: RefEnd | undefined, r: RefEnd | undefined) => (c && r ? { ...c, ...r } : undefined);
  while (i < n) {
    const ch = formula[i];
    if (ch === '"' || ch === "'") {
      // a string, or a quoted sheet name; a doubled quote is an escaped one
      let j = i + 1;
      while (j < n) {
        if (formula[j] === ch) {
          if (formula[j + 1] === ch) j += 2;
          else break;
        } else j++;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === "[") {
      // structured reference or external workbook index; brackets nest, ' escapes inside
      let depth = 0;
      let j = i;
      for (; j < n; j++) {
        if (formula[j] === "'") j++;
        else if (formula[j] === "[") depth++;
        else if (formula[j] === "]" && --depth === 0) break;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (ch === "!") {
      sheet = sheetBefore(formula, i);
      sheetAt = i + 1;
      out += ch;
      i++;
      continue;
    }
    const prev = i > 0 ? formula[i - 1] : "";
    if ((ch === "$" || /[A-Za-z0-9]/.test(ch)) && !WORD.test(prev) && prev !== "$") {
      const rest = formula.slice(i);
      let m: RegExpExecArray | null;
      let found: { a: RefEnd; b?: RefEnd } | undefined;
      let len = 0;
      if ((m = CELLS.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const a = cell(col(m[1], m[2]), row(m[3], m[4])), b = cell(col(m[5], m[6]), row(m[7], m[8]));
        if (a && b) (found = { a, b }), (len = m[0].length);
      }
      if (!found && (m = COLS.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const a = col(m[1], m[2]), b = col(m[3], m[4]);
        if (a && b) (found = { a, b }), (len = m[0].length);
      }
      if (!found && (m = ROWS.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const a = row(m[1], m[2]), b = row(m[3], m[4]);
        if (a && b) (found = { a, b }), (len = m[0].length);
      }
      if (!found && (m = CELL.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const a = cell(col(m[1], m[2]), row(m[3], m[4]));
        if (a) (found = { a }), (len = m[0].length);
      }
      if (found) {
        const ref: FormulaRef = found;
        if (sheetAt === i && sheet) {
          ref.sheet = sheet.name;
          if (sheet.elsewhere) ref.elsewhere = true;
        }
        out += fn(ref) ?? formula.slice(i, i + len);
        i += len;
        continue;
      }
      // a name, function, number or sheet name: copy the whole word
      let j = i + 1;
      while (j < n && (WORD.test(formula[j]) || formula[j] === "$")) j++;
      out += formula.slice(i, j);
      i = j;
      continue;
    }
    out += ch;
    i++;
  }
  return out;
}

/** The sheet name ending just before the "!" at `bang`: quoted ('My Sheet'), or a bare word. */
function sheetBefore(s: string, bang: number): { name: string; elsewhere: boolean } {
  let j = bang - 1;
  let name: string;
  if (s[j] === "'") {
    // walk back to the opening quote; a doubled quote is an escaped one
    j--;
    while (j >= 0) {
      if (s[j] === "'") {
        if (s[j - 1] === "'") j -= 2;
        else break;
      } else j--;
    }
    name = s.slice(j + 1, bang - 1).replace(/''/g, "'");
    // inside the quotes: [1]Sheet or Sheet1:Sheet3
    return { name, elsewhere: /^\[|:/.test(name) };
  }
  while (j >= 0 && !BARE_END.test(s[j])) j--;
  name = s.slice(j + 1, bang);
  return { name, elsewhere: s[j] === "]" || s[j] === ":" };
}

/** Characters that end an unquoted sheet name, reading backwards. */
const BARE_END = /[\s+\-*\/^&=<>(),;{}%!:\]\[]/;

/**
 * The formula as it reads when moved `rows` down and `cols` right (negative: up, left). A reference
 * moved off the sheet becomes #REF!, as in Excel. Text in quotes, sheet names, structured
 * references ([…]) and function names are left alone.
 */
export function translateFormula(formula: string, rows: number, cols: number): string {
  if (rows === 0 && cols === 0) return formula;
  const move = (e: RefEnd): RefEnd | undefined => {
    const out = { ...e };
    if (e.col !== undefined && !e.colAbs) {
      out.col = e.col + cols;
      if (out.col < 1 || out.col > MAX_COLS) return undefined;
    }
    if (e.row !== undefined && !e.rowAbs) {
      out.row = e.row + rows;
      if (out.row < 1 || out.row > MAX_ROWS) return undefined;
    }
    return out;
  };
  return mapRefs(formula, (r) => {
    const a = move(r.a), b = r.b && move(r.b);
    if (!a || (r.b && !b)) return "#REF!";
    return refText({ a, b });
  });
}

/** A reference ends here: not followed by more of a name, a "(" (a function) or "!" (a sheet name). */
function endsToken(s: string, at: number): boolean {
  const c = s[at];
  return c === undefined || !(WORD.test(c) || c === "(" || c === "!" || c === "$");
}

function nameToColOrZero(name: string): number {
  try {
    return nameToCol(name);
  } catch {
    return 0;
  }
}

/**
 * Rows (or, with `cols`, columns) inserted or deleted on a sheet: `count` > 0 inserts that many empty
 * lines before line `at`; `count` < 0 deletes lines `at` to `at - count - 1`.
 */
export interface RowShift {
  at: number;
  count: number;
  /** Columns, not rows: `at` is a column number. */
  cols?: boolean;
}

/** The last row or column of the sheet, by the shift's direction. */
export const lineMax = (s: RowShift) => (s.cols ? MAX_COLS : MAX_ROWS);

/** Where line `r` goes; undefined when it is deleted or pushed off the sheet. */
export function shiftRow(r: number, s: RowShift): number | undefined {
  if (r < s.at) return r;
  if (s.count > 0) return r + s.count <= lineMax(s) ? r + s.count : undefined;
  const end = s.at - s.count - 1;
  return r <= end ? undefined : r + s.count;
}

/**
 * Where lines `top` to `bottom` go, as Excel moves a range: lines inserted inside it make it
 * bigger, deleted ones smaller. Undefined when all of it is deleted or pushed off the sheet.
 */
export function shiftSpan(top: number, bottom: number, s: RowShift): [number, number] | undefined {
  if (s.count > 0) {
    if (top >= s.at) top += s.count;
    if (bottom >= s.at) bottom += s.count;
    if (top > lineMax(s)) return undefined;
    return [top, Math.min(bottom, lineMax(s))];
  }
  const end = s.at - s.count - 1;
  if (top >= s.at && bottom <= end) return undefined;
  const t = top < s.at ? top : top <= end ? s.at : top + s.count;
  const b = bottom < s.at ? bottom : bottom <= end ? s.at - 1 : bottom + s.count;
  return [t, b];
}

/**
 * A formula after rows (or columns) were inserted or deleted on sheet `target`, as Excel rewrites
 * it: references to lines that moved follow them, absolute or not; ranges grow and shrink; a
 * reference to a deleted cell becomes #REF!. `own` is the sheet the formula is on (references
 * without a sheet name are to it); undefined for a workbook-level name.
 */
export function shiftFormulaRows(formula: string, own: string | undefined, target: string, s: RowShift): string {
  const t = target.toLowerCase();
  const k = s.cols ? "col" : "row";
  return mapRefs(formula, (r) => {
    if (r.elsewhere || (r.sheet ?? own)?.toLowerCase() !== t) return undefined;
    const a = r.a[k], b = r.b?.[k];
    if (a === undefined || (r.b && b === undefined)) return undefined; // whole rows, or whole columns
    if (!r.b) {
      const at = shiftRow(a, s);
      if (at === undefined) return "#REF!";
      return at === a ? undefined : refText({ a: { ...r.a, [k]: at } });
    }
    const fwd = a <= b!;
    const span = shiftSpan(fwd ? a : b!, fwd ? b! : a, s);
    if (!span) return "#REF!";
    const [na, nb] = fwd ? span : [span[1], span[0]];
    if (na === a && nb === b) return undefined;
    return refText({ a: { ...r.a, [k]: na }, b: { ...r.b, [k]: nb } });
  });
}
