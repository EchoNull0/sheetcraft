// Inserting and deleting whole rows or columns, as Excel does: cells after them move, and everything
// that points at cells follows them — formulas on every sheet, defined names, merges, links,
// validation, conditional formatting, the filter, tables and pictures.

import { decodeRange, encodeRange, type Range } from "./address.js";
import { lineMax, shiftFormulaRows, shiftRow, shiftSpan, type RowShift } from "./formula.js";
import { shiftPictures } from "./picture.js";
import type { Table, TableColumn } from "./table.js";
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
  const span = s.cols ? shiftSpan(r.left, r.right, s) : shiftSpan(r.top, r.bottom, s);
  if (!span) return undefined;
  return encodeRange(s.cols ? { ...r, left: span[0], right: span[1] } : { ...r, top: span[0], bottom: span[1] });
}

/** A space-separated list of ranges after the shift; undefined when none is left. */
function shiftSqref(ref: string, s: RowShift): string | undefined {
  const parts = ref.trim().split(/\s+/).filter(Boolean).map((p) => shiftRange(p, s)).filter((p): p is string => p !== undefined);
  return parts.length ? parts.join(" ") : undefined;
}

const fmt = (s: RowShift) => {
  const w = s.cols ? "column" : "row";
  return s.count > 0 ? `insert ${s.count} ${w}(s) at ${s.at}` : `delete ${w}s ${s.at}-${s.at - s.count - 1}`;
};

/** The first and last row or column of a range, by the shift's direction. */
const lines = (r: Range, s: RowShift): [number, number] => (s.cols ? [r.left, r.right] : [r.top, r.bottom]);

/** Throw, before anything changes, if Excel would refuse the edit. */
function check(ws: Worksheet, s: RowShift) {
  const where = `${ws.name}: cannot ${fmt(s)}`;
  const end = s.at - s.count - 1;
  if (s.count > 0) {
    for (const c of ws.cells())
      if ((s.cols ? c.col : c.row) + s.count > lineMax(s)) throw new Error(`${where}: cell ${c.address} would be pushed off the sheet`);
  }
  for (const c of ws.cells()) {
    if (!c.arrayRange) continue;
    const [top, bottom] = lines(decodeRange(c.arrayRange), s);
    const cuts = s.count > 0 ? top < s.at && s.at <= bottom : top <= end && bottom >= s.at && !(top >= s.at && bottom <= end);
    if (cuts) throw new Error(`${where}: it would split the array formula in ${c.arrayRange}`);
  }
  if (s.count > 0 || s.cols) return;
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
 * A table whose columns are cut by inserted or deleted sheet columns: new columns inside it get a
 * name ("Column1", …) and a header cell, deleted ones leave the table. Done after the cells moved.
 */
function shiftTableColumns(ws: Worksheet, t: Table, before: Range, s: RowShift) {
  const header = t.headerRow !== false;
  if (s.count > 0) {
    if (!(before.left < s.at && s.at <= before.right)) return;
    const inside = s.at - before.left;
    // names in use: the header cells' text (that is what is written), read where they are now that the cells have moved
    const used = new Set(
      t.columns.map((c, i) => {
        const at = i < inside ? before.left + i : before.left + i + s.count;
        const v = header ? ws.getCell(before.top, at)?.value : c.name;
        return String(v ?? c.name).toLowerCase();
      }),
    );
    const added: TableColumn[] = [];
    for (let k = 1; added.length < s.count; k++) {
      const name = `Column${k}`;
      if (used.has(name.toLowerCase())) continue;
      used.add(name.toLowerCase());
      added.push({ name });
    }
    t.columns.splice(inside, 0, ...added);
    if (header) added.forEach((c, i) => (ws.cell(before.top, s.at + i).value = c.name));
    return;
  }
  const end = s.at - s.count - 1;
  const keep = t.columns.filter((_, i) => {
    const col = before.left + i;
    return col < s.at || col > end;
  });
  t.columns.splice(0, t.columns.length, ...keep);
}

/**
 * Insert `count` empty rows before row `at` (count > 0) or delete rows `at`…`at - count - 1`
 * (count < 0) on `ws`, moving what follows; with `cols`, the same for columns. Inserted lines are
 * blank: no values, formatting, height or width.
 */
export function shiftRows(ws: Worksheet, s: RowShift): void {
  const w = s.cols ? "column" : "row";
  if (!Number.isInteger(s.at) || s.at < 1 || s.at > lineMax(s)) throw new RangeError(`${w} out of range: ${s.at}`);
  if (!Number.isInteger(s.count)) throw new RangeError(`${w} count must be a whole number: ${s.count}`);
  if (s.count === 0) return;
  if (s.count < 0) s = { ...s, count: Math.max(s.count, s.at - lineMax(s) - 1) };
  check(ws, s);
  const owner = owners.get(ws);
  const wb = owner?.sheets.includes(ws) ? owner : undefined;
  const name = ws.name;

  // cells: new positions; deleted rows' cells go
  const map = ws["map"] as Map<number, Cell>;
  const cells = [...map.values()];
  map.clear();
  for (const c of cells) {
    const to = shiftRow(s.cols ? c.col : c.row, s);
    if (to === undefined) continue;
    (c as { row: number; col: number })[s.cols ? "col" : "row"] = to;
    map.set(c.row * 16385 + c.col, c);
    if (c.arrayRange) c.arrayRange = shiftRange(c.arrayRange, s);
    if (c.hyperlinkRange) {
      c.hyperlinkRange = shiftRange(c.hyperlinkRange, s);
      if (c.hyperlinkRange && !c.hyperlinkRange.includes(":")) c.hyperlinkRange = undefined;
    }
  }
  (ws as unknown as { version: number }).version++;

  // row heights and visibility, or column widths
  const lineInfos = s.cols ? ws.columns : ws.rows;
  const infos = [...lineInfos] as [number, never][];
  lineInfos.clear();
  for (const [r, info] of infos) {
    const to = shiftRow(r, s);
    if (to !== undefined) (lineInfos as Map<number, unknown>).set(to, info);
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
    const af = ws.autoFilter;
    const old = decodeRange(af.ref);
    const ref = shiftRange(af.ref, s);
    if (ref === undefined) ws.autoFilter = undefined;
    else {
      af.ref = ref;
      if (s.cols && af.columns) {
        // filter columns count from the range's first column: follow the columns, drop deleted ones
        const left = decodeRange(ref).left;
        af.columns = af.columns.flatMap((c) => {
          const to = shiftRow(old.left + c.colId, s);
          if (to === undefined) return [];
          c.colId = to - left;
          return [c];
        });
        if (!af.columns.length) delete af.columns;
      }
    }
  }
  for (let i = ws.tables.length - 1; i >= 0; i--) {
    const t = ws.tables[i];
    const before = decodeRange(t.ref);
    const ref = shiftRange(t.ref, s);
    if (ref === undefined) ws.tables.splice(i, 1);
    else {
      t.ref = ref;
      if (s.cols) shiftTableColumns(ws, t, before, s);
    }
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
