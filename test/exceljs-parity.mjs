// Run the same code against exceljs and sheetcraft/exceljs and compare what each sees, what each
// writes (read back by both, and by openpyxl when SHEETCRAFT_PYTHON is set) and what each reads
// from the other's file.
// Usage: npm install --no-save exceljs@4.4.0 && npm run build && node test/exceljs-parity.mjs
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
import * as ours from "../dist/src/exceljs.js";

const require = createRequire(process.env.EXCELJS_DIR ? join(process.env.EXCELJS_DIR, "x.js") : import.meta.url);
const theirs = require("exceljs");
const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "oracle.py");
const dir = process.env.PARITY_DIR ?? mkdtempSync(join(tmpdir(), "sheetcraft-parity-"));
let failures = 0;

// a 2×1 PNG and a 1×1 GIF
const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEUlEQVR42mP8z8DwnwEIGAEOBQIA/5bX4QAAAABJRU5ErkJggg==", "base64");
const GIF = Buffer.from("R0lGODlhAQABAIAAAP///wAAACwAAAAAAQABAAACAkQBADs=", "base64");

const stops = [{ position: 0, color: { argb: "FF000000" } }, { position: 1, color: { argb: "FFFFFFFF" } }];

/** The code under test: what a typical exceljs program does. */
function build(lib, { strict = false } = {}) {
  const wb = new lib.Workbook();
  wb.creator = "me";
  Object.assign(wb, {
    lastModifiedBy: "you",
    created: new Date(Date.UTC(2024, 1, 29, 13, 14, 15)),
    modified: new Date(Date.UTC(2026, 11, 9, 1, 2, 3)),
    lastPrinted: new Date(Date.UTC(2025, 0, 2, 3, 4, 5)),
    title: "Report <&>",
    subject: "Sales",
    keywords: "q3",
    category: "Finance",
    description: "two\nlines",
    company: "Tiller & Sons",
    manager: "Chloé",
    language: "pt-BR",
    revision: 7,
    contentStatus: "Draft",
  });
  const ws = wb.addWorksheet("Sales", { views: [{ state: "frozen", ySplit: 1 }] });
  ws.columns = [
    { header: "Id", key: "id", width: 10 },
    { header: "Name", key: "name", width: 32 },
    { header: "D.O.B.", key: "dob", width: 15 },
  ];
  ws.addRow({ id: 1, name: "John Doe", dob: new Date(Date.UTC(1970, 0, 1)) });
  ws.addRow([2, "Jane Doe", new Date(Date.UTC(1965, 0, 7, 12, 30))]);
  ws.addRows([[3, "한글 <&>"], { id: 4, name: "x", nokey: 9 }]);
  const sparse = [];
  sparse[2] = "sparse B";
  ws.addRow(sparse);
  ws.getCell("D2").value = { formula: "A2*2", result: 2 };
  ws.getCell("D3").value = { sharedFormula: "D2", result: 4 };
  ws.getCell("D4").value = { formula: "A4&\"x\"" };
  ws.getCell("E2").value = { text: "site", hyperlink: "https://example.com/" };
  ws.getCell("E3").value = { richText: [{ text: "a " }, { text: "bold", font: { bold: true, color: { argb: "FFFF0000" } } }] };
  ws.getCell("E4").value = { error: "#N/A" };
  ws.getCell("E5").value = true;
  ws.getCell(6, 5).value = -1.5e-7;
  ws.getCell(7, 5).value = "row/col";
  ws.getCell("F2").value = 0.125;
  ws.getCell("F2").numFmt = "0.00%";
  ws.getRow(1).font = { bold: true, underline: true };
  ws.getCell("A2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
  ws.getCell("A3").fill = { type: "pattern", pattern: "darkTrellis", fgColor: { argb: "FFFF0000" }, bgColor: { theme: 4, tint: 0.4 } };
  ws.getCell("B2").border = { top: { style: "thin" }, bottom: { style: "double", color: { argb: "FF0000FF" } }, diagonal: { up: true, style: "dashed" } };
  ws.getCell("B3").alignment = { horizontal: "center", vertical: "middle", wrapText: true, textRotation: -30 };
  ws.getCell("B4").alignment = { textRotation: "vertical", readingOrder: "rtl", indent: 2 };
  ws.getCell("B5").alignment = { textRotation: 45, vertical: "top", shrinkToFit: true };
  ws.getCell("C5").fill = { type: "gradient", gradient: "angle", degree: 45, stops };
  ws.getCell("C6").fill = { type: "gradient", gradient: "path", center: { left: 0.5, top: 0.5 }, stops };
  ws.getCell("C7").font = { name: "Arial", size: 14, italic: true, strike: true, underline: "double", vertAlign: "superscript", color: { theme: 1 } };
  ws.getCell("C7").value = "styled";
  ws.mergeCells("G1:H2");
  ws.getCell("G1").value = "merged";
  ws.mergeCells(4, 7, 5, 8);
  ws.getCell("H5").value = "into master";
  ws.getRow(3).height = 30;
  ws.getColumn("C").hidden = true;
  ws.getColumn(4).width = 12.5;
  ws.getRow(6).hidden = true;
  ws.getCell("A8").value = "unlocked";
  ws.getCell("A8").protection = { locked: false };
  ws.getCell("A9").value = "noted";
  ws.getCell("A9").note = "a note";
  ws.getCell("A10").value = "all";
  ws.getCell("A10").style = { numFmt: "@", font: { bold: true }, alignment: { horizontal: "right" } };
  const other = wb.addWorksheet("Other", { state: "hidden" });
  other.getCell("A1").value = "x";
  const third = wb.addWorksheet("Third");
  third.views = [{ state: "frozen", xSplit: 2, ySplit: 3 }];
  third.getColumn(2).values = [1, 2, 3];
  third.getRow(5).values = { };
  third.getRow(6).values = [, "B6", , "D6"];
  third.unMergeCells("A1");
  third.autoFilter = { from: { row: 1, column: 2 }, to: "D6" };
  // Extras: validation, names and images. Its row counts are not compared: exceljs makes rows for
  // the cells validations are set on and for image corners, and writes them empty.
  const ex = wb.addWorksheet("Extras");
  ex.getCell("A1").value = "extras";
  ex.getColumn(4).width = 12.5;
  ex.getRow(16).height = 20;
  // data validation
  ex.getCell("A11").dataValidation = { type: "list", allowBlank: true, formulae: ['"One,Two,Three"'] };
  for (let r = 12; r <= 14; r++) ex.getCell(`A${r}`).dataValidation = { type: "whole", operator: "greaterThan", showErrorMessage: true, errorTitle: "Bad", error: "Too small", formulae: [5] };
  ex.getCell("B12").dataValidation = { type: "decimal", operator: "between", allowBlank: true, showInputMessage: true, promptTitle: "P", prompt: "between", formulae: [1.5, 7.25] };
  ex.getCell("B13").dataValidation = { type: "date", operator: "lessThan", formulae: [new Date(Date.UTC(2026, 0, 1))] };
  ex.getCell("B14").dataValidation = { type: "textLength", operator: "lessThanOrEqual", errorStyle: "warning", showErrorMessage: true, formulae: [10] };
  ex.getCell("C12").dataValidation = { type: "custom", formulae: ["ISNUMBER(C12)"] };
  ex.dataValidations.add("D12:E13", { type: "list", formulae: ["$A$1:$A$3"] });
  // names
  ex.getCell("A2").name = "first";
  ex.getCell("A3").addName("ids");
  ex.getCell("A4").addName("ids");
  ex.getCell("B3").addName("ids");
  wb.definedNames.add("Extras!$B$5:$C$6", "block");
  ex.getCell("C6").addName("corner");
  // images
  const png = wb.addImage({ buffer: PNG, extension: "png" });
  const gif = wb.addImage({ base64: `data:image/gif;base64,${Buffer.from(GIF).toString("base64")}`, extension: "gif" });
  ex.addImage(png, "B16:C18");
  ex.addImage(png, { tl: { col: 3.5, row: 15.25 }, ext: { width: 20, height: 10 } });
  ex.addImage(gif, { tl: { col: 0, row: 20 }, br: { col: 2.25, row: 22 }, editAs: "absolute" });
  ws.getCell("B2").addName("ids");
  // tables
  const tb = wb.addWorksheet("Tables");
  tb.addTable({
    name: "Orders",
    ref: "B2",
    totalsRow: true,
    style: { theme: "TableStyleLight9", showRowStripes: true },
    columns: [
      { name: "Item", totalsRowLabel: "Sum:", filterButton: true },
      { name: "Qty", totalsRowFunction: "sum", filterButton: true },
      { name: "Price", totalsRowFunction: "max", totalsRowResult: 3 },
      { name: "Note", totalsRowFunction: "custom", totalsRowFormula: "COUNTA(Orders[Note])", totalsRowResult: 2 },
    ],
    rows: [["pen", 1, 1.5, "a"], ["ink", 2, 3, null], ["pad", 3, 2.25, "c"]],
  });
  const plain = tb.addTable({ name: "Plain", ref: "H2", columns: [{ name: "k" }, { name: "v" }], rows: [[1, "one"], [2, "two"]] });
  plain.addRow([3, "three"]);
  plain.removeRows(0);
  plain.getColumn(1).name = "value";
  plain.commit();
  const all = tb.addTable({ name: "AllButtons", ref: "K2", style: { theme: null }, columns: [{ name: "x", filterButton: true }, { name: "y", filterButton: true }], rows: [[1, 2]] });
  all.showFirstColumn = true;
  // conditional formatting
  const fm = wb.addWorksheet("Formats");
  for (let r = 1; r <= 6; r++) fm.getRow(r).values = [r, r * 2, `t${r}`, r - 3];
  const red = { type: "pattern", pattern: "solid", bgColor: { argb: "FFFFC7CE" } };
  fm.addConditionalFormatting({
    ref: "A1:B6",
    rules: [
      { type: "expression", formulae: ["MOD(ROW()+COLUMN(),2)=0"], style: { fill: red, font: { bold: true, color: { argb: "FF9C0006" } } } },
      { type: "cellIs", operator: "between", formulae: [2, 5], style: { font: { italic: true } } },
      { type: "top10", rank: 2, percent: true, style: { border: { bottom: { style: "thin", color: { argb: "FF0000FF" } } } } },
      { type: "aboveAverage", aboveAverage: false, style: { numFmt: "0.0" } },
    ],
  });
  fm.addConditionalFormatting({
    ref: "C1:C6",
    rules: [
      { type: "containsText", operator: "containsText", text: "t3", style: { fill: red } },
      // exceljs writes these with operator="containsBlanks" and so on, which openpyxl refuses
      ...(strict ? [] : [
        { type: "containsText", operator: "containsBlanks", style: { font: { strike: true } } },
        { type: "containsText", operator: "notContainsErrors", style: { font: { underline: true } } },
      ]),
      { type: "timePeriod", timePeriod: "lastWeek", style: { fill: red } },
    ],
  });
  fm.addConditionalFormatting({
    ref: "D1:D6",
    rules: [
      { type: "colorScale", cfvo: [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }], color: [{ argb: "FFF8696B" }, { argb: "FFFFEB84" }, { argb: "FF63BE7B" }] },
      { type: "iconSet", iconSet: "3Arrows", cfvo: [{ type: "percent", value: 0 }, { type: "percent", value: 33 }, { type: "percent", value: 67 }] },
    ],
  });
  fm.addConditionalFormatting({ ref: "E1:E6", rules: [{ type: "dataBar", cfvo: [{ type: "min" }, { type: "max" }], color: { argb: "FF638EC6" } }] });
  fm.addConditionalFormatting({ ref: "F1:F2", rules: [{ type: "expression", formulae: ["F1>0"], style: {} }] });
  fm.removeConditionalFormatting((cf) => cf.ref !== "F1:F2");
  fm.autoFilter = "A1:D1";

  // Inserting and removing rows. Left out, as exceljs moves only values, styles and names: formulas
  // pointing below an edit, merges, and heights of rows below one (an inserted row keeps the height
  // its place had in exceljs).
  const rw = wb.addWorksheet("Rows");
  for (let r = 1; r <= 10; r++) rw.getRow(r).values = [`r${r}`, r];
  rw.getCell("C1").value = { formula: "B1*2", result: 2 };
  rw.getRow(1).height = 24;
  rw.getCell("A1").font = { bold: true };
  rw.getCell("D1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
  rw.getCell("A4").font = { italic: true };
  rw.getRow(6).font = { color: { argb: "FF00AA00" } };
  wb.definedNames.add("Rows!$B$9", "nine");
  rw.insertRow(3, ["ins", 1], "i");
  rw.insertRows(5, [["a"], ["b", 2]], "o+");
  rw.spliceRows(2, 1);
  rw.spliceRows(4, 1, ["rep", 9]);
  rw.duplicateRow(1, 2, true);
  rw.spliceRows(12, 1, ["x"], ["y"]);
  rw.addRow(["end"], "i");
  return wb;
}

const CELLS = ["B2", "C3", "E5", "B6", "C6", "D6", "E6", "H2", "I2", "H3", "I4", "H5", "K2", "A11", "A12", "A13", "A14", "B12", "B13", "B14", "C12", "D12", "E13", "C6", "A1", "B1", "C1", "A2", "B2", "C2", "D2", "D3", "D4", "E2", "E3", "E4", "E5", "E6", "E7", "F2", "A3", "B3", "B4", "B5", "C5", "C6", "C7", "G1", "H2", "G4", "H5", "A5", "B6", "A8", "A9", "A10", "Z99"];
/** JSON with sorted keys and dates as ISO text, so values compare whatever their key order. */
const json = (v) =>
  JSON.stringify(v, function (k, x) {
    const raw = this[k];
    if (raw instanceof Date) return `date:${raw.toISOString()}`;
    if (x && typeof x === "object" && !Array.isArray(x)) return Object.fromEntries(Object.keys(x).sort().map((key) => [key, x[key]]));
    return x;
  });
/** Style objects without empty parts, keys sorted, so the two libraries' shapes compare. */
function tidy(o) {
  if (o === undefined || o === null) return undefined;
  if (Array.isArray(o)) return o.map(tidy);
  if (typeof o !== "object" || o instanceof Date) return o;
  const out = {};
  for (const k of Object.keys(o).sort()) {
    const v = tidy(o[k]);
    if (v === undefined || v === false) continue;
    if (typeof v === "object" && !Array.isArray(v) && !(v instanceof Date) && Object.keys(v).length === 0) continue;
    out[k] = v;
  }
  return Object.keys(out).length ? out : undefined;
}
/** A font without the default font's properties, which files spell out and readers fill in. */
function fontTidy(font) {
  if (!font) return undefined;
  const f = { ...font };
  if (f.name === "Calibri") delete f.name;
  if (f.size === 11) delete f.size;
  if (f.family === 2) delete f.family;
  if (f.scheme === "minor") delete f.scheme;
  if (f.color?.theme === 1 && Object.keys(f.color).length === 1) delete f.color;
  return Object.keys(f).length ? f : undefined;
}
/** What exceljs fills in when reading a file: the default font and empty fills/borders. */
function readTidy(style) {
  const s = tidy(style) ?? {};
  if (s.font) s.font = fontTidy(s.font);
  if (s.fill?.pattern === "none") delete s.fill;
  return tidy(s);
}
/**
 * A read value in one form. Known difference: exceljs reads a shared formula as { formula, ref,
 * shareType } and { sharedFormula } in the other cells; sheetcraft reads plain formulas (the same
 * cell.formula text). Rich-text fonts: as readTidy.
 */
function readValue(v, cell) {
  if (v && typeof v === "object" && ("sharedFormula" in v || v.shareType === "shared")) return { formula: cell.formula, result: v.result };
  if (v && typeof v === "object" && "richText" in v) return { richText: v.richText.map((r) => (fontTidy(r.font) ? { text: r.text, font: fontTidy(r.font) } : { text: r.text })) };
  return v;
}

/**
 * Conditional formats as read. Known differences: exceljs does not read a rule's `text` (sheetcraft
 * writes and reads it), reads number formats as { id, formatCode } and fills in the defaults of its
 * Excel 2010 data bar extension (which sheetcraft does not write: its data bars are Excel 2007's).
 */
const X14_BAR = ["x14Id", "gradient", "border", "negativeBarColorSameAsPositive", "negativeBarBorderColorSameAsPositive", "axisPosition", "direction", "minLength", "maxLength"];
const cfFix = (list) =>
  list.map((f) => ({
    ...f,
    rules: f.rules.map((r) => {
      const o = { ...r };
      delete o.text;
      if (o.type === "dataBar") for (const k of X14_BAR) delete o[k];
      if (o.style?.numFmt?.formatCode) o.style = { ...o.style, numFmt: o.style.numFmt.formatCode };
      if (o.style?.font) o.style = tidy({ ...o.style, font: fontTidy(o.style.font) }) ?? {};
      return tidy(o);
    }),
  }));

/** Everything the test looks at, as one comparable object. */
const PROPS = ["creator", "lastModifiedBy", "created", "modified", "lastPrinted", "title", "subject", "keywords", "category", "description", "company", "manager", "language", "revision", "contentStatus"];
function probe(wb, { styleFix = tidy, valueFix = (v) => v } = {}) {
  const out = {};
  // Built-in names left out: exceljs reads the hidden _xlnm._FilterDatabase that sheetcraft writes
  // for a filtered sheet (as Excel and openpyxl do) as one of its own names; sheetcraft does not.
  out.names = wb.definedNames.model.filter((n) => !n.name.startsWith("_xlnm.")).map((n) => [n.name, [...n.ranges].sort()]).sort();
  out.sheets = wb.worksheets.map((w) => [w.name, w.state, w.id]);
  out.props = json(Object.fromEntries(PROPS.map((k) => [k, wb[k]])));
  wb.eachSheet((ws, id) => {
    const p = (out[ws.name] = {});
    p.id = id;
    p.counts = [ws.rowCount, ws.actualRowCount, ws.columnCount, ws.actualColumnCount];
    p.views = (ws.views ?? []).filter((v) => v.state === "frozen").map((v) => [v.xSplit ?? 0, v.ySplit ?? 0]);
    p.rows = [];
    ws.eachRow((row, n) => p.rows.push([n, json(row.values.map((v, i) => valueFix(v, row.getCell(i)))), row.cellCount, row.actualCellCount, row.hasValues, row.height, row.hidden]));
    p.emptyRows = [];
    ws.eachRow({ includeEmpty: true }, (row, n) => p.emptyRows.push(n));
    p.sheetValues = json(ws.getSheetValues().map((r, n) => (r && r.length ? r.map((v, i) => valueFix(v, ws.getCell(n, i))) : null)));
    p.cells = {};
    for (const a of CELLS) {
      const c = ws.getCell(a);
      p.cells[a] = {
        type: c.type,
        value: json(valueFix(c.value, c)),
        text: c.type === 4 ? undefined : c.text,
        merged: [c.isMerged, c.master.address],
        formula: c.formula,
        result: json(c.result),
        hyperlink: c.hyperlink,
        note: c.note === undefined ? undefined : typeof c.note === "string" ? c.note : c.note.texts.map((t) => t.text).join(""),
        numFmt: c.numFmt === "General" ? undefined : c.numFmt,
        validation: json(c.dataValidation),
        names: c.names.filter((n) => !n.startsWith("_xlnm.")).sort(),
        style: styleFix({ font: c.font, fill: c.fill, border: c.border, alignment: c.alignment, protection: c.protection }),
      };
    }
    p.autoFilter = json(ws.autoFilter);
    p.cf = cfFix(tidy(ws.conditionalFormattings) ?? []);
    p.images = ws.getImages().map((i) => [i.imageId, i.range.tl.model, i.range.br?.model, i.range.ext, i.range.editAs, wb.getImage(i.imageId).extension]);
    p.columns = ws.columns.map((c) => [c.number, c.letter, c.width, c.hidden]);
    const eachCell = [];
    ws.getRow(2).eachCell((c, n) => eachCell.push(n));
    ws.getRow(2).eachCell({ includeEmpty: true }, (c, n) => eachCell.push(-n));
    p.eachCell = eachCell;
    const colB = [];
    ws.getColumn(2).eachCell((c, n) => colB.push([n, json(c.value)]));
    p.colB = colB;
    p.colBValues = json(ws.getColumn(2).values);
    // exceljs's theme getter reads a property it never sets, so it is left out
    p.tables = Object.fromEntries(
      ws.getTables().map((t) => {
        const m = t.model;
        const columns = Object.fromEntries(
          m.columns.map((c) => [c.name, { filterButton: !!c.filterButton, label: c.totalsRowLabel, fn: c.totalsRowFunction === "none" ? undefined : c.totalsRowFunction, formula: c.totalsRowFormula }]),
        );
        return [t.name, { flags: [t.headerRow, t.totalsRow, t.showFirstColumn, t.showRowStripes], tableRef: m.tableRef, autoFilterRef: m.autoFilterRef, style: m.style, columns }];
      }),
    );
  });
  return out;
}

/**
 * Known differences: the Extras sheet's row counts (see build); and in memory, exceljs does not find a
 * validation added for a range from its cells (it does once the file is read back), sheetcraft does.
 */
const EXTRA_ROWS = [".Extras.counts", ".Extras.emptyRows", ".Extras.sheetValues"];
function compare(label, a, b, expected = EXTRA_ROWS) {
  const diffs = [];
  const walk = (x, y, path) => {
    if (json(x) === json(y)) return;
    if (expected.some((e) => path.startsWith(e))) return;
    if (x && y && typeof x === "object" && typeof y === "object" && !Array.isArray(x)) {
      for (const k of new Set([...Object.keys(x), ...Object.keys(y)])) walk(x[k], y[k], `${path}.${k}`);
    } else diffs.push(`${path}: exceljs ${json(x)} | sheetcraft ${json(y)}`);
  };
  walk(a, b, "");
  if (diffs.length) {
    failures++;
    console.error(`✗ ${label}\n  ${diffs.join("\n  ")}`);
  } else console.log(`✓ ${label}`);
}

// Probing makes cells (getCell does), so the files are written from fresh builds.
compare("in memory", probe(build(theirs)), probe(build(ours)), [...EXTRA_ROWS, ".Extras.cells.D12.validation", ".Extras.cells.E13.validation"]);

const fileTheirs = join(dir, "exceljs.xlsx");
const fileOurs = join(dir, "sheetcraft.xlsx");
writeFileSync(fileTheirs, await build(theirs).xlsx.writeBuffer());
writeFileSync(fileOurs, await build(ours).xlsx.writeBuffer());

async function load(lib, file) {
  const wb = new lib.Workbook();
  await wb.xlsx.readFile(file);
  return wb;
}
const opts = { styleFix: readTidy, valueFix: readValue };
const tt = probe(await load(theirs, fileTheirs), opts);
// Tables with no filter buttons have no filter in sheetcraft's file (exceljs writes one with every
// button hidden); exceljs takes a button as hidden unless the file says it is not, and does not
// read a custom totals formula back.
const NO_FILTER = ".Tables.tables.Plain.autoFilterRef";
compare("exceljs reads both files the same", tt, probe(await load(theirs, fileOurs), opts), [...EXTRA_ROWS, NO_FILTER, ".Tables.tables.AllButtons.columns.x.filterButton", ".Tables.tables.AllButtons.columns.y.filterButton"]);
compare("both read exceljs's file the same", tt, probe(await load(ours, fileTheirs), opts));
compare("both read their own file the same", tt, probe(await load(ours, fileOurs), opts), [...EXTRA_ROWS, NO_FILTER, ".Tables.tables.Orders.columns.Note.formula"]);

if (PY) {
  const dump = (f) => {
    const r = spawnSync(PY, ["-I", ORACLE, "dump", f], { encoding: "utf8" });
    if (r.status !== 0) throw new Error(r.stderr);
    const d = JSON.parse(r.stdout);
    delete d.namedStyles;
    // cells by address, so a difference points at the cell
    // and without the default font, which exceljs spells out on every styled cell; note authors
    // differ (exceljs writes "Author", sheetcraft none)
    for (const sh of d.sheets) {
      sh.cells = Object.fromEntries(
        sh.cells.map((c) => {
          if (c.style?.font) {
            const font = fontTidy(c.style.font);
            if (font) c.style.font = font;
            else delete c.style.font;
            if (!Object.keys(c.style).length) delete c.style;
          }
          return [c.ref, c];
        }),
      );
      for (const n of Object.values(sh.notes ?? {})) delete n.author;
    }
    d.sheets = Object.fromEntries(d.sheets.map((sh) => [sh.name, sh]));
    return d;
  };
  // exceljs's file has blank and error rules openpyxl cannot read; sheetcraft's can be read
  dump(fileOurs);
  const strictTheirs = join(dir, "exceljs-strict.xlsx");
  const strictOurs = join(dir, "sheetcraft-strict.xlsx");
  writeFileSync(strictTheirs, await build(theirs, { strict: true }).xlsx.writeBuffer());
  writeFileSync(strictOurs, await build(ours, { strict: true }).xlsx.writeBuffer());
  compare("openpyxl reads both files the same", dump(strictTheirs), dump(strictOurs));
  const cf = (f) => {
    const r = spawnSync(PY, ["-I", ORACLE, "cf", f], { encoding: "utf8" });
    if (r.status !== 0) throw new Error(r.stderr);
    return JSON.parse(r.stdout).Formats;
  };
  // sheetcraft also writes a text rule's text, and its operator as Excel does
  const noText = (list) => list.map((f) => ({ ...f, rules: f.rules.map(({ text, ...r }) => (r.type === "containsText" ? { ...r, operator: undefined } : r)) }));
  const [cfT, cfO] = [cf(strictTheirs), cf(strictOurs)];
  compare("openpyxl reads the conditional formats of both files the same", noText(cfT), noText(cfO));
  compare("…and sheetcraft's text rule has its text", cfO[1].rules[0].text, "t3");
  compare(
    "openpyxl reads sheetcraft's blank and error rules",
    cf(fileOurs)[1].rules.slice(1, 3).map((r) => [r.type, r.operator, r.formulas]),
    [["containsBlanks", undefined, ["LEN(TRIM(C1))=0"]], ["notContainsErrors", undefined, ["NOT(ISERROR(C1))"]]],
  );
  const tables = (f) => {
    const r = spawnSync(PY, ["-I", ORACLE, "tables", f], { encoding: "utf8" });
    if (r.status !== 0) throw new Error(r.stderr);
    const d = JSON.parse(r.stdout);
    return Object.fromEntries(Object.entries(d).map(([sheet, ts]) => [sheet, Object.fromEntries(ts.map((t) => [t.name, t]))]));
  };
  // exceljs writes no <totalsRowFormula> for a custom totals function (the cell has the formula)
  const ordersColumns = (d) => d.Tables.Orders.columns.map(({ totalsRowFormula, ...c }) => c);
  const [tt2, to2] = [tables(strictTheirs), tables(fileOurs)];
  compare("openpyxl reads the tables of both files the same", tt2, to2, [".Tables.Orders.columns", ".Tables.Plain"]);
  compare("…apart from custom totals formulas, which exceljs does not write", ordersColumns(tt2), ordersColumns(to2));
  compare("sheetcraft writes the custom totals formula", to2.Tables.Orders.columns[3].totalsRowFormula, "COUNTA(Orders[Note])");
  const plainTable = ({ filterRef, autoFilter, ...t }) => ({ ...t, columns: t.columns.map(({ hiddenButton, ...c }) => c) });
  compare("…and a table with no buttons has no filter at all", [to2.Tables.Plain.filterRef, to2.Tables.Plain.autoFilter], [undefined, false]);
  compare("…otherwise the same", plainTable(tt2.Tables.Plain), plainTable(to2.Tables.Plain));
  const filters = (f) => {
    const r = spawnSync(PY, ["-I", ORACLE, "filters", f], { encoding: "utf8" });
    if (r.status !== 0) throw new Error(r.stderr);
    return JSON.parse(r.stdout);
  };
  // exceljs writes no hidden _xlnm._FilterDatabase name; Excel keeps one per filtered sheet
  const noNames = (d) => Object.fromEntries(Object.entries(d).map(([k, { names, ...v }]) => [k, v]));
  const [ft, fo] = [filters(strictTheirs), filters(strictOurs)];
  compare("openpyxl reads the autoFilters of both files the same", noNames(ft), noNames(fo));
  compare("…and sheetcraft's file names each filter range", [fo.Third.names, fo.Formats.names], [{ _FilterDatabase: "Third!$B$1:$D$6" }, { _FilterDatabase: "Formats!$A$1:$D$1" }]);
  const pics = (f) => {
    const r = spawnSync(PY, ["-I", ORACLE, "pics", f], { encoding: "utf8" });
    if (r.status !== 0) throw new Error(r.stderr);
    return JSON.parse(r.stdout);
  };
  // openpyxl finds no pictures in exceljs's file, so ours are checked against what was placed
  const sha = (b) => createHash("sha256").update(b).digest("hex");
  const seen = pics(fileOurs).Extras.pictures.map((p) => [p.anchor, p.sha, p.format]);
  compare("openpyxl reads the pictures in sheetcraft's file", seen, [
    [{ type: "oneCell", from: { col: 4, colOffset: 62500, row: 16, rowOffset: 50000 }, width: 190500, height: 95250 }, sha(PNG), "png"],
    [{ type: "twoCell", editAs: "oneCell", from: { col: 2, row: 16 }, to: { col: 4, row: 19 } }, sha(PNG), "png"],
    [{ type: "twoCell", editAs: "absolute", from: { col: 1, row: 21 }, to: { col: 3, colOffset: 160000, row: 23 } }, sha(GIF), "gif"],
  ]);
}

if (failures) {
  console.error(`${failures} comparison(s) differ`);
  process.exit(1);
}
console.log("sheetcraft/exceljs matches exceljs");
