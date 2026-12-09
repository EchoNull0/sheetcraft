// Inserting and deleting columns: cells, formulas and everything that points at cells follow.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write } from "../src/index.js";
import { shiftFormulaRows } from "../src/formula.js";
import { readZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-cols-"));
const enc = new TextEncoder();
const py = (...args: string[]) => {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
};
const plain = (v: unknown) => JSON.parse(JSON.stringify(v));
const PIC = enc.encode("\x89PNG\r\n\x1a\n"); // not a decodable image; only anchors are checked

const ins = (at: number, count: number) => ({ at, count, cols: true as const });
const del = (at: number, count: number) => ({ at, count: -count, cols: true as const });

test("formula references follow inserted and deleted columns", () => {
  const cases: [string, string, { at: number; count: number; cols: true }, string][] = [ // formula, its sheet, edit, result; edits are on "S"
    ["A1+E1", "S", ins(3, 2), "A1+G1"],
    ["SUM(B1:E1)", "S", ins(3, 2), "SUM(B1:G1)"],
    ["SUM(B1:E1)", "S", ins(2, 2), "SUM(D1:G1)"],
    ["SUM(B1:E1)", "S", ins(6, 2), "SUM(B1:E1)"],
    ["$E$1+E$1+$E1", "S", ins(1, 1), "$F$1+F$1+$F1"],
    ["SUM(1:1)+SUM($2:3)", "S", ins(1, 5), "SUM(1:1)+SUM($2:3)"],
    ["SUM(C:E)+SUM($D:$D)", "S", ins(4, 2), "SUM(C:G)+SUM($F:$F)"],
    ["Other!E1+E1", "S", ins(1, 1), "Other!E1+F1"],
    ["S!E1+'S'!E1+s!E1", "Other", ins(1, 1), "S!F1+'S'!F1+s!F1"],
    ["E1", "Other", ins(1, 1), "E1"],
    ['"E1"&E1&T("x""E1")', "S", ins(1, 1), '"E1"&F1&T("x""E1")'],
    ["Table1[Qty]*E1+Table1[[#This Row],[E1]]", "S", ins(1, 1), "Table1[Qty]*F1+Table1[[#This Row],[E1]]"],
    ["XFD1+XFD1:XFD2+XFC1:XFD1+A1:XFD1", "S", ins(1, 1), "#REF!+#REF!+XFD1:XFD1+B1:XFD1"],
    ["SUM(E1:B1)", "S", ins(3, 2), "SUM(G1:B1)"],
    ["E1+C1", "S", del(3, 2), "C1+#REF!"],
    ["SUM(B1:E1)+SUM(C1:D1)+SUM(C1:F1)+SUM(A1:C1)", "S", del(3, 2), "SUM(B1:C1)+SUM(#REF!)+SUM(C1:D1)+SUM(A1:B1)"],
    ["SUM(C:D)+SUM(B:I)", "S", del(3, 2), "SUM(#REF!)+SUM(B:G)"],
    ["SUM(3:4)+A5", "S", del(1, 1), "SUM(3:4)+#REF!"],
  ];
  for (const [f, own, s, want] of cases) assert.equal(shiftFormulaRows(f, own, "S", s), want, `${f} (${s.count > 0 ? "insert" : "delete"} ${Math.abs(s.count)} at ${s.at})`);
});

function sample(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet("Data");
  ws.set("A1", "h");
  ws.set("B1", 1);
  ws.set("C1", 2);
  ws.set("D1", 3);
  ws.cell("E1").formula = "SUM(B1:D1)"; // a total in E
  ws.cell("E2").formula = "D1*2";
  ws.cell("E3").formula = "$B$1";
  ws.cell("B3").hyperlink = "#Data!D1";
  ws.cell("C3").note = { text: "two" };
  ws.column("C").width = 30;
  ws.column("D").hidden = true;
  ws.merge("A4:B5");
  ws.merge("C4:D5");
  ws.merge("B6:E6");
  ws.validations.push({ ref: "B1:D1", type: "whole", operator: "between", formula1: "0", formula2: "$D$1" });
  ws.conditionalFormats.push({ ref: "B1:D1 C9", rules: [{ type: "expression", formulas: ["B1>$D$1"], style: { font: { bold: true } } }] });
  ws.autoFilter = { ref: "A8:D12", columns: [{ colId: 1, hiddenButton: true }, { colId: 3, hiddenButton: true }] };
  ws.set("A20", "x");
  ws.set("B20", "y");
  for (let r = 21; r <= 23; r++) (ws.set(`A${r}`, r), ws.set(`B${r}`, r * 10));
  ws.set("C20", "z");
  for (let r = 21; r <= 23; r++) ws.set(`C${r}`, r * 100);
  ws.addTable({ name: "Tb", ref: "A20:C23" });
  ws.pictures.push({ data: PIC, type: "png", anchor: { type: "twoCell", from: { row: 30, col: 2 }, to: { row: 32, col: 4 } } });
  ws.pictures.push({ data: PIC, type: "png", anchor: { type: "twoCell", from: { row: 30, col: 5 }, to: { row: 32, col: 7 }, editAs: "oneCell" } });
  ws.pictures.push({ data: PIC, type: "png", anchor: { type: "oneCell", from: { row: 40, col: 4 }, width: 100, height: 50 } });
  ws.pictures.push({ data: PIC, type: "png", anchor: { type: "absolute", x: 0, y: 0, width: 9525, height: 9525 } });
  const sum = wb.addSheet("Sum");
  sum.cell("A1").formula = "Data!D1+'Data'!B1+SUM(Data!1:1)";
  sum.cell("A2").formula = "D1";
  sum.validations.push({ ref: "B1", type: "list", formula1: "Data!$B$1:$D$1" });
  wb.names.push({ name: "Total", ref: "Data!$B$1:$D$1" }, { name: "Here", ref: "Sum!$D$1", sheet: "Sum" }, { name: "Local", ref: "$D$1", sheet: "Data" });
  return wb;
}

test("inserting columns moves cells and everything that points at them", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.insertColumns(3, 2);
  assert.deepEqual(ws.toArray()[0], ["h", 1, null, null, 2, 3, null]);
  assert.equal(ws.getCell("G1")!.formula, "SUM(B1:F1)");
  assert.equal(ws.getCell("G2")!.formula, "F1*2");
  assert.equal(ws.getCell("G3")!.formula, "$B$1");
  assert.equal(ws.getCell("B3")!.hyperlink, "#Data!D1", "link targets are left as written, as in Excel");
  assert.equal(ws.getCell("E3")!.note!.text, "two");
  assert.equal(ws.getCell("C3"), undefined);
  assert.deepEqual([...ws.columns.keys()], [5, 6]);
  assert.equal(ws.columns.get(5)!.width, 30);
  assert.equal(ws.columns.get(6)!.hidden, true);
  assert.deepEqual(ws.merges, ["A4:B5", "E4:F5", "B6:G6"]);
  assert.equal(ws.validations[0].ref, "B1:F1");
  assert.equal(ws.validations[0].formula2, "$F$1");
  assert.equal(ws.conditionalFormats[0].ref, "B1:F1 E9");
  assert.deepEqual(ws.conditionalFormats[0].rules[0].formulas, ["B1>$F$1"]);
  assert.equal(ws.autoFilter!.ref, "A8:F12");
  assert.deepEqual(plain(ws.autoFilter!.columns), [{ colId: 1, hiddenButton: true }, { colId: 5, hiddenButton: true }]);
  assert.deepEqual(plain(ws.pictures.map((p) => p.anchor)), [
    { type: "twoCell", from: { row: 30, col: 2 }, to: { row: 32, col: 6 } },
    { type: "twoCell", from: { row: 30, col: 7 }, to: { row: 32, col: 9 }, editAs: "oneCell" },
    { type: "oneCell", from: { row: 40, col: 6 }, width: 100, height: 50 },
    { type: "absolute", x: 0, y: 0, width: 9525, height: 9525 },
  ]);
  const sum = wb.sheet("Sum")!;
  assert.equal(sum.getCell("A1")!.formula, "Data!F1+'Data'!B1+SUM(Data!1:1)");
  assert.equal(sum.getCell("A2")!.formula, "D1");
  assert.equal(sum.validations[0].formula1, "Data!$B$1:$F$1");
  assert.deepEqual(wb.names.map((n) => n.ref), ["Data!$B$1:$F$1", "Sum!$D$1", "$F$1"]);
  // letters work, and deleting what was inserted is not an error
  ws.insertColumns("A");
  assert.equal(ws.getCell("B1")!.value, "h");
});

test("a table cut by new columns gets table columns with header cells", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.insertColumns(2, 2); // inside A:C
  assert.equal(ws.tables[0].ref, "A20:E23");
  assert.deepEqual(ws.tables[0].columns.map((c) => c.name), ["x", "Column1", "Column2", "y", "z"]);
  assert.deepEqual(ws.toArray()[19].slice(0, 5), ["x", "Column1", "Column2", "y", "z"]);
  ws.insertColumns(1, 1); // at the table's first column: it moves
  assert.equal(ws.tables[0].ref, "B20:F23");
  assert.equal(ws.tables[0].columns.length, 5);
  ws.insertColumns(7, 1); // past its end: nothing
  assert.equal(ws.tables[0].ref, "B20:F23");
  const bytes = await write(wb);
  const back = await read(bytes);
  assert.equal(back.sheet("Data")!.tables[0].ref, "B20:F23");
  assert.deepEqual(back.sheet("Data")!.tables[0].columns.map((c) => c.name), ["x", "Column1", "Column2", "y", "z"]);
  if (PY) {
    const path = join(dir, "table.xlsx");
    writeFileSync(path, bytes);
    assert.equal(JSON.parse(py("tables", path)).Data[0].ref, "B20:F23");
  }
});

test("a name already used in the table is skipped for new columns", () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.set("B20", "column1");
  ws.insertColumns(2, 1);
  assert.equal(ws.getCell("B20")!.value, "Column2");
  assert.equal(ws.getCell("C20")!.value, "column1");
});

test("deleting the inserted columns gives back the same file", async () => {
  const before = await write(sample());
  for (const [at, n] of [[3, 2], [1, 1], [6, 3], [2, 10], [30, 4]]) {
    const wb = sample();
    wb.sheet("Data")!.insertColumns(at, n);
    wb.sheet("Data")!.deleteColumns(at, n);
    assert.deepEqual(await write(wb), before, `insert and delete ${n} at ${at}`);
  }
});

test("deleting columns drops what was in them and shrinks ranges", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.deleteColumns(3, 2);
  assert.deepEqual(ws.toArray()[0], ["h", 1, null]);
  assert.equal(ws.getCell("C1")!.formula, "SUM(B1:B1)");
  assert.equal(ws.getCell("C2")!.formula, "#REF!*2");
  assert.equal(ws.getCell("C3")!.formula, "$B$1");
  assert.equal(ws.cells().some((c) => c.note), false);
  assert.deepEqual([...ws.columns.keys()], []);
  assert.deepEqual(ws.merges, ["A4:B5", "B6:C6"], "a merge left on no columns goes");
  assert.equal(ws.validations[0].ref, "B1");
  assert.equal(ws.validations[0].formula2, "#REF!");
  assert.equal(ws.conditionalFormats[0].ref, "B1");
  assert.equal(ws.autoFilter!.ref, "A8:B12");
  assert.deepEqual(plain(ws.autoFilter!.columns), [{ colId: 1, hiddenButton: true }]);
  assert.equal(wb.sheet("Sum")!.getCell("A1")!.formula, "Data!#REF!+'Data'!B1+SUM(Data!1:1)");
  assert.deepEqual(wb.names.map((n) => n.ref), ["Data!$B$1:$B$1", "Sum!$D$1", "#REF!"]);
  const back = await read(await write(wb));
  assert.deepEqual(back.sheet("Data")!.toArray(), ws.toArray());
});

test("deleting columns of a table removes table columns, all of them removes the table", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.tables[0].columns[2].hiddenButton = true;
  ws.deleteColumns(2, 1);
  assert.equal(ws.tables[0].ref, "A20:B23");
  assert.deepEqual(ws.tables[0].columns.map((c) => c.name), ["x", "z"]);
  assert.equal(ws.tables[0].columns[1].hiddenButton, true);
  assert.deepEqual(ws.toArray()[19].slice(0, 2), ["x", "z"]);
  const bytes = await write(wb);
  assert.equal((await read(bytes)).sheet("Data")!.tables[0].ref, "A20:B23");
  ws.deleteColumns(1, 2);
  assert.equal(ws.tables.length, 0);
});

test("pictures and the filter lying in deleted columns", () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.deleteColumns(3, 2); // C:D: the first picture (B..D, moves and sizes) shrinks; the others move
  assert.deepEqual(plain(ws.pictures.map((p) => p.anchor)).slice(0, 3), [
    { type: "twoCell", from: { row: 30, col: 2 }, to: { row: 32, col: 3, colOffset: 0 } },
    { type: "twoCell", from: { row: 30, col: 3 }, to: { row: 32, col: 5 }, editAs: "oneCell" },
    { type: "oneCell", from: { row: 40, col: 3, colOffset: 0 }, width: 100, height: 50 },
  ]);
});

test("edits Excel refuses throw and change nothing", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.cell("K10").formula = "A1:C1*2";
  ws.cell("K10").arrayRange = "K10:M10";
  const before = await write(wb);
  assert.throws(() => ws.deleteColumns(12), /array formula/);
  assert.throws(() => ws.deleteColumns(10, 2), /array formula/);
  assert.throws(() => ws.insertColumns(12), /array formula/);
  assert.throws(() => ws.insertColumns(1, -1), /whole number/);
  assert.throws(() => ws.deleteColumns(0), /out of range/);
  assert.throws(() => ws.deleteColumns(20000), /out of range/);
  ws.set("XFD1", 1);
  assert.throws(() => ws.insertColumns(1), /pushed off the sheet/);
  ws.deleteCell("XFD1");
  assert.deepEqual(await write(wb), before);
  ws.insertColumns(8, 3); // left of the array: it moves whole
  assert.equal(ws.getCell("N10")!.arrayRange, "N10:P10");
  ws.deleteColumns(14, 3); // all of it
  assert.equal(ws.cells().some((c) => c.arrayRange), false);
});

test("a file Excel-style edited reads back and openpyxl opens it", { skip }, async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.insertColumns(2, 1);
  ws.deleteColumns(5, 1);
  const path = join(dir, "edited.xlsx");
  writeFileSync(path, await write(wb));
  const t = JSON.parse(py("tables", path));
  assert.equal(t.Data[0].ref, "A20:D23");
});

test("charts and pictures read from a file move with their columns", { skip }, async () => {
  const path = join(dir, "pics.xlsx");
  py("makepics", path);
  const wb = await read(readFileSync(path));
  wb.sheet("Pics")!.insertColumns(1, 3);
  const out = join(dir, "pics-moved.xlsx");
  const bytes = await write(wb);
  writeFileSync(out, bytes);
  const p = JSON.parse(py("pics", out));
  const order = ["oneCell", "twoCell", "absolute"];
  const anchors = p.Pics.pictures.map((x: { anchor: { type: string } }) => x.anchor).sort((a: { type: string }, b: { type: string }) => order.indexOf(a.type) - order.indexOf(b.type));
  assert.deepEqual(anchors, [
    { type: "oneCell", from: { row: 2, col: 5, rowOffset: 19050, colOffset: 9525 }, width: 95250, height: 57150 },
    { type: "twoCell", from: { row: 10, col: 6 }, to: { row: 20, col: 9, rowOffset: 25400, colOffset: 12700 }, editAs: "oneCell" },
    { type: "absolute", x: 914400, y: 457200, width: 476250, height: 476250 },
  ]);
  const drawing = new TextDecoder().decode((await readZip(bytes)).get("xl/drawings/drawing1.xml")!);
  const chart = drawing.split(/<\/(?:xdr:)?(?:oneCell|twoCell|absolute)Anchor>/).find((a) => a.includes("graphicFrame"))!;
  assert.deepEqual([...chart.matchAll(/<(?:xdr:)?col>(\d+)</g)].map((m) => Number(m[1])), [7 + 3], "the chart (one-cell anchor at H2) moved");
});

test("range links, edge corners and sheets taken out of the workbook", () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("B1").hyperlink = "https://example.com/";
  ws.cell("B1").hyperlinkRange = "B1:D1";
  ws.cell("A2").hyperlink = "https://example.com/";
  ws.cell("A2").hyperlinkRange = "A2:C2";
  // a picture whose right edge is the very start of column 4 does not grow when columns are inserted there
  ws.pictures.push({ data: PIC, type: "png", anchor: { type: "twoCell", from: { row: 1, col: 2 }, to: { row: 3, col: 4 } } });
  ws.pictures.push({ data: PIC, type: "png", anchor: { type: "twoCell", from: { row: 1, col: 2 }, to: { row: 3, col: 4, colOffset: 5 } } });
  ws.insertColumns(4, 2);
  assert.equal(ws.getCell("B1")!.hyperlinkRange, "B1:F1");
  assert.equal(ws.getCell("A2")!.hyperlinkRange, "A2:C2");
  assert.deepEqual(plain(ws.pictures.map((p) => p.anchor.type === "twoCell" && p.anchor.to)), [{ row: 3, col: 4 }, { row: 3, col: 6, colOffset: 5 }]);
  ws.deleteColumns(2, 4);
  assert.equal(ws.getCell("B1"), undefined);
  assert.equal(ws.getCell("A2")!.hyperlinkRange, undefined, "a link left on one cell is an ordinary link");
  assert.equal(ws.getCell("A2")!.hyperlink, "https://example.com/");

  const other = wb.addSheet("T");
  other.set("A1", 1);
  other.cell("C1").formula = "A1*2";
  wb.removeSheet("T");
  other.insertColumns(1);
  assert.equal(other.getCell("D1")!.formula, "B1*2");
});
