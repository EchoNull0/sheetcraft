// Inserting and deleting whole rows, as Excel does: cells below move, and everything that points at
// cells follows them — formulas on every sheet, defined names, merges, links, validation,
// conditional formatting, the filter, tables and pictures.

import { decodeRange, encodeRange, MAX_ROWS } from "./address.js";
import { shiftFormulaRows, shiftRow, shiftSpan, type RowShift } from "./formula.js";
import { shiftPictures } from "./picture.js";
import type { Cell, Workbook, Worksheet } from "./workbook.js";

/** The workbook each sheet belongs to, so a sheet's row edits can reach formulas on other sheets. */
export const owners = new WeakMap<Worksheet, Workbook>();

/** A range after the shift, or undefined when it is gone; ranges that cannot be read are kept. */
function shiftRange(ref: string, s: RowShift): string | undefined {
  let r;
  try {
    r = decodeRange(ref);
  } catch {
    return ref;
  }
  const span = shiftSpan(r.top, r.bottom, s);
  return span ? encodeRange({ ...r, top: span[0], bottom: span[1] }) : undefined;
}

/** A space-separated list of ranges after the shift; undefined when none is left. */
function shiftSqref(ref: string, s: RowShift): string | undefined {
  const parts = ref.trim().split(/\s+/).filter(Boolean).map((p) => shiftRange(p, s)).filter((p): p is string => p !== undefined);
  return parts.length ? parts.join(" ") : undefined;
}

const fmt = (s: RowShift) => (s.count > 0 ? `insert ${s.count} row(s) at ${s.at}` : `delete rows ${s.at}-${s.at - s.count - 1}`);

/** Throw, before anything changes, if Excel would refuse the edit. */
function check(ws: Worksheet, s: RowShift) {
  const where = `${ws.name}: cannot ${fmt(s)}`;
  const end = s.at - s.count - 1;
  if (s.count > 0) {
    for (const c of ws.cells())
      if (c.row + s.count > MAX_ROWS) throw new Error(`${where}: cell ${c.address} would be pushed off the sheet`);
  }
  for (const c of ws.cells()) {
    if (!c.arrayRange) continue;
    const r = decodeRange(c.arrayRange);
    const cuts = s.count > 0 ? r.top < s.at && s.at <= r.bottom : r.top <= end && r.bottom >= s.at && !(r.top >= s.at && r.bottom <= end);
    if (cuts) throw new Error(`${where}: it would split the array formula in ${c.arrayRange}`);
  }
  if (s.count > 0) return;
  for (const t of ws.tables) {
    const r = decodeRange(t.ref);
    if (r.bottom < s.at || r.top > end || (r.top >= s.at && r.bottom <= end)) continue;
    const header = t.headerRow !== false ? r.top : 0;
    const totals = t.totalsRow ? r.bottom : 0;
    if ((header && header >= s.at && header <= end) || (totals && totals >= s.at && totals <= end))
      throw new Error(`${where}: it would delete the ${header >= s.at && header <= end ? "header" : "totals"} row of table ${t.name} but not the whole table`);
    const kept = shiftSpan(r.top, r.bottom, s)!;
    const dataRows = kept[1] - kept[0] + 1 - (header ? 1 : 0) - (totals ? 1 : 0);
    if (dataRows < 1) throw new Error(`${where}: table ${t.name} would have no data rows left`);
  }
}

/**
 * Insert `count` empty rows before row `at` (count > 0) or delete rows `at`…`at - count - 1`
 * (count < 0) on `ws`, moving what follows. Inserted rows are blank: no values, formatting or height.
 */
export function shiftRows(ws: Worksheet, s: RowShift): void {
  if (!Number.isInteger(s.at) || s.at < 1 || s.at > MAX_ROWS) throw new RangeError(`row out of range: ${s.at}`);
  if (!Number.isInteger(s.count)) throw new RangeError(`row count must be a whole number: ${s.count}`);
  if (s.count === 0) return;
  if (s.count < 0) s = { at: s.at, count: Math.max(s.count, s.at - MAX_ROWS - 1) };
  check(ws, s);
  const owner = owners.get(ws);
  const wb = owner?.sheets.includes(ws) ? owner : undefined;
  const name = ws.name;

  // cells: new positions; deleted rows' cells go
  const map = ws["map"] as Map<number, Cell>;
  const cells = [...map.values()];
  map.clear();
  for (const c of cells) {
    const row = shiftRow(c.row, s);
    if (row === undefined) continue;
    (c as { row: number }).row = row;
    map.set(row * 16385 + c.col, c);
    if (c.arrayRange) c.arrayRange = shiftRange(c.arrayRange, s);
    if (c.hyperlinkRange) {
      c.hyperlinkRange = shiftRange(c.hyperlinkRange, s);
      if (c.hyperlinkRange && !c.hyperlinkRange.includes(":")) c.hyperlinkRange = undefined;
    }
  }
  (ws as unknown as { version: number }).version++;

  // row heights and visibility
  const infos = [...ws.rows];
  ws.rows.clear();
  for (const [r, info] of infos) {
    const row = shiftRow(r, s);
    if (row !== undefined) ws.rows.set(row, info);
  }

  // merges: grow, shrink, or go when a single cell or nothing is left
  const merges = ws.merges.splice(0).map((m) => shiftRange(m, s)).filter((m): m is string => m !== undefined && m.includes(":"));
  ws.merges.push(...merges);

  for (let i = ws.validations.length - 1; i >= 0; i--) {
    const ref = shiftSqref(ws.validations[i].ref, s);
    if (ref === undefined) ws.validations.splice(i, 1);
    else ws.validations[i].ref = ref;
  }
  for (let i = ws.conditionalFormats.length - 1; i >= 0; i--) {
    const ref = shiftSqref(ws.conditionalFormats[i].ref, s);
    if (ref === undefined) ws.conditionalFormats.splice(i, 1);
    else ws.conditionalFormats[i].ref = ref;
  }
  if (ws.autoFilter) {
    const ref = shiftRange(ws.autoFilter.ref, s);
    if (ref === undefined) ws.autoFilter = undefined;
    else ws.autoFilter.ref = ref;
  }
  for (let i = ws.tables.length - 1; i >= 0; i--) {
    const ref = shiftRange(ws.tables[i].ref, s);
    if (ref === undefined) ws.tables.splice(i, 1);
    else ws.tables[i].ref = ref;
  }
  shiftPictures(ws, s);

  // formulas that point at the sheet, wherever they are
  const fix = (f: string, own: string | undefined) => shiftFormulaRows(f, own, name, s);
  for (const sheet of wb ? wb.sheets : [ws]) {
    const own = sheet.name;
    for (const c of (sheet["map"] as Map<number, Cell>).values()) if (c.formula) c.formula = fix(c.formula, own);
    for (const v of sheet.validations) {
      if (v.formula1) v.formula1 = fix(v.formula1, own);
      if (v.formula2) v.formula2 = fix(v.formula2, own);
    }
    for (const cf of sheet.conditionalFormats)
      for (const r of cf.rules) if (r.formulas) r.formulas = r.formulas.map((f) => fix(String(f), own));
    for (const t of sheet.tables)
      for (const col of t.columns) {
        if (col.formula) col.formula = fix(col.formula, own);
        if (col.totalsRowFormula) col.totalsRowFormula = fix(col.totalsRowFormula, own);
      }
  }
  if (wb) for (const n of wb.names) n.ref = fix(n.ref, n.sheet);
}
