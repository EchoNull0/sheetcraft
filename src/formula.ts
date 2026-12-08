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

/**
 * The formula as it reads when moved `rows` down and `cols` right (negative: up, left). A reference
 * moved off the sheet becomes #REF!, as in Excel. Text in quotes, sheet names, structured
 * references ([…]) and function names are left alone.
 */
export function translateFormula(formula: string, rows: number, cols: number): string {
  if (rows === 0 && cols === 0) return formula;
  let out = "";
  let i = 0;
  const n = formula.length;
  const moveCol = (abs: string, name: string): string | undefined => {
    const c = nameToColOrZero(name);
    if (!c) return undefined;
    if (abs) return abs + name;
    const m = c + cols;
    return m >= 1 && m <= MAX_COLS ? colToName(m) : "";
  };
  const moveRow = (abs: string, digits: string): string | undefined => {
    const r = Number(digits);
    if (r < 1 || r > MAX_ROWS) return undefined;
    if (abs) return abs + digits;
    const m = r + rows;
    return m >= 1 && m <= MAX_ROWS ? String(m) : "";
  };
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
    const prev = i > 0 ? formula[i - 1] : "";
    if ((ch === "$" || /[A-Za-z0-9]/.test(ch)) && !WORD.test(prev) && prev !== "$") {
      const rest = formula.slice(i);
      let m: RegExpExecArray | null;
      if ((m = CELLS.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const parts = [moveCol(m[1], m[2]), moveRow(m[3], m[4]), moveCol(m[5], m[6]), moveRow(m[7], m[8])];
        if (parts.every((p) => p !== undefined)) {
          out += parts.includes("") ? "#REF!" : `${parts[0]}${parts[1]}:${parts[2]}${parts[3]}`;
          i += m[0].length;
          continue;
        }
      }
      if ((m = COLS.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const a = moveCol(m[1], m[2]), b = moveCol(m[3], m[4]);
        if (a !== undefined && b !== undefined) {
          out += a === "" || b === "" ? "#REF!" : `${a}:${b}`;
          i += m[0].length;
          continue;
        }
      }
      if ((m = ROWS.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const a = moveRow(m[1], m[2]), b = moveRow(m[3], m[4]);
        if (a !== undefined && b !== undefined) {
          out += a === "" || b === "" ? "#REF!" : `${a}:${b}`;
          i += m[0].length;
          continue;
        }
      }
      if ((m = CELL.exec(rest)) && endsToken(formula, i + m[0].length)) {
        const c = moveCol(m[1], m[2]), r = moveRow(m[3], m[4]);
        if (c !== undefined && r !== undefined) {
          out += c === "" || r === "" ? "#REF!" : c + r;
          i += m[0].length;
          continue;
        }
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
