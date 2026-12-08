// The exceljs-shaped API (sheetcraft/exceljs). Side-by-side checks against exceljs itself are in
// test/exceljs-parity.mjs; these cover what that script does not, and need no exceljs.
import { test } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PassThrough } from "node:stream";
import ExcelJS, { ValueType, Workbook } from "../src/exceljs.js";
import { read } from "../src/index.js";

test("default export has the classes exceljs code uses", () => {
  assert.equal(ExcelJS.Workbook, Workbook);
  assert.equal(ExcelJS.ValueType.Formula, 6);
});

test("values of every kind go in and come out", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const set = {
    A1: 1.5, A2: "text", A3: true, A4: new Date(Date.UTC(2024, 1, 29)),
    A5: { formula: "A1*2", result: 3 }, A6: { richText: [{ text: "a" }, { text: "b", font: { bold: true } }] },
    A7: { text: "go", hyperlink: "https://example.com/", tooltip: "tip" }, A8: { error: "#DIV/0!" },
    A9: { formula: "TRANSPOSE(A1:A2)", shareType: "array" as const, ref: "A9:B9" },
  };
  for (const [a, v] of Object.entries(set)) ws.getCell(a).value = v;
  const types = Object.keys(set).map((a) => ws.getCell(a).type);
  assert.deepEqual(types, [ValueType.Number, ValueType.String, ValueType.Boolean, ValueType.Date, ValueType.Formula, ValueType.RichText, ValueType.Hyperlink, ValueType.Error, ValueType.Formula]);
  assert.equal(ws.getCell("A7").text, "go");
  assert.equal(ws.getCell("A5").text, "3");
  assert.equal(ws.getCell("A8").text, "#DIV/0!");

  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  const s = back.getWorksheet("S")!;
  // a run's font is written whole, filled in from the default font
  const full = { ...set, A6: { richText: [{ text: "a" }, { text: "b", font: { bold: true, name: "Calibri", size: 11, family: 2, scheme: "minor" } }] } };
  for (const [a, v] of Object.entries(full)) assert.deepEqual(s.getCell(a).value, v, a);
  assert.equal(s.getCell("A4").numFmt, "mm-dd-yy"); // as exceljs writes dates
});

test("formulas drop a leading =, and a shared formula needs a formula to share", () => {
  const ws = new Workbook().addWorksheet();
  ws.getCell("A1").value = { formula: "=1+1" };
  assert.equal(ws.getCell("A1").formula, "1+1");
  ws.getCell("A2").value = 5;
  assert.throws(() => (ws.getCell("A3").value = { sharedFormula: "A2" }), /has no formula/);
  assert.throws(() => (ws.getCell("A4").value = { nope: 1 } as never), /unsupported cell value/);
});

test("setting a value clears what the old one had", () => {
  const ws = new Workbook().addWorksheet();
  const c = ws.getCell("B2");
  c.value = { text: "x", hyperlink: "https://example.com/" };
  c.value = new Date(Date.UTC(2020, 0, 1));
  assert.equal(c.hyperlink, undefined);
  assert.equal(c.sheetcraft.numFmt, "mm-dd-yy");
  c.value = 3;
  assert.equal(c.sheetcraft.numFmt, undefined); // the date format went with the date
  c.numFmt = "0.0";
  c.value = new Date(Date.UTC(2020, 0, 1));
  assert.equal(c.numFmt, "0.0"); // a format the user set stays
});

test("sheets by name and by id, ids not reused", () => {
  const wb = new Workbook();
  const a = wb.addWorksheet("A");
  const b = wb.addWorksheet();
  assert.equal(b.name, "sheet2");
  assert.deepEqual([a.id, b.id], [1, 2]);
  wb.removeWorksheet(1);
  const c = wb.addWorksheet("C");
  assert.equal(c.id, 3);
  assert.equal(wb.getWorksheet(2), b);
  assert.equal(wb.getWorksheet(), b);
  assert.equal(wb.getWorksheet("C"), c);
  assert.equal(wb.getWorksheet(1), undefined);
  const seen: [string, number][] = [];
  wb.eachSheet((ws, id) => seen.push([ws.name, id]));
  assert.deepEqual(seen, [["sheet2", 2], ["C", 3]]);
  assert.throws(() => (c.name = "SHEET2"), /duplicate/);
  assert.throws(() => (c.name = "a/b"), /forbidden/);
});

test("row and column styles reach cells made later", () => {
  const ws = new Workbook().addWorksheet();
  ws.getColumn("B").font = { italic: true };
  ws.getRow(2).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } };
  ws.getRow(3).font = { bold: true };
  assert.deepEqual(ws.getCell("B5").font, { italic: true });
  assert.deepEqual(ws.getCell("B2").fill, { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } });
  assert.deepEqual(ws.getCell("B3").font, { bold: true }); // the row's style wins
  assert.equal(ws.getCell("C5").font, undefined);
});

test("merges: three ways to give the range, values go to the top-left cell", () => {
  const ws = new Workbook().addWorksheet();
  ws.getCell("A1").value = "keep";
  ws.getCell("B1").value = "lost";
  ws.mergeCells("A1", "B2");
  ws.mergeCells(5, 4, 3, 3); // corners in any order
  ws.mergeCells("E1:F1");
  assert.deepEqual(ws.sheetcraft.merges, ["A1:B2", "C3:D5", "E1:F1"]);
  assert.equal(ws.getCell("B1").value, "keep");
  ws.getCell("D5").value = 7;
  assert.equal(ws.getCell("C3").value, 7);
  assert.equal(ws.getCell("D5").type, ValueType.Merge);
  ws.unMergeCells("C4");
  assert.deepEqual(ws.sheetcraft.merges, ["A1:B2", "E1:F1"]);
  assert.throws(() => ws.mergeCells("B2:C2"), /overlaps/);
  assert.throws(() => ws.mergeCells(1, 2, 3), /bad range/);
});

test("frozen panes through views", () => {
  const ws = new Workbook().addWorksheet("S", { views: [{ state: "frozen", xSplit: 1, ySplit: 2 }] });
  assert.deepEqual(ws.sheetcraft.freeze, { rows: 2, cols: 1 });
  assert.deepEqual(ws.views, [{ state: "frozen", xSplit: 1, ySplit: 2, topLeftCell: "B3" }]);
  ws.views = [{ state: "normal" }];
  assert.equal(ws.sheetcraft.freeze, undefined);
  assert.deepEqual(ws.views, []);
});

test("files and streams", async () => {
  const dir = mkdtempSync(join(tmpdir(), "sheetcraft-exceljs-"));
  const wb = new Workbook();
  wb.addWorksheet("S").addRow([1, "two"]);
  const file = join(dir, "a.xlsx");
  await wb.xlsx.writeFile(file);
  const back = await new Workbook().xlsx.readFile(file);
  assert.deepEqual(back.getWorksheet("S")!.getRow(1).values, [, 1, "two"]);

  const pass = new PassThrough();
  const chunks: Buffer[] = [];
  pass.on("data", (c) => chunks.push(c));
  await wb.xlsx.write(pass);
  pass.end();
  const streamed = Buffer.concat(chunks);
  assert.ok(Buffer.isBuffer(await wb.xlsx.writeBuffer()));
  const fromStream = await new Workbook().xlsx.read(PassThrough.from([streamed.subarray(0, 100), streamed.subarray(100)]));
  assert.equal(fromStream.getWorksheet("S")!.getCell("B1").value, "two");
});

test("the sheetcraft objects underneath can be used too", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  ws.getCell("A1").value = "via exceljs";
  ws.sheetcraft.set("A2", "via sheetcraft");
  ws.getCell("A1").sheetcraft.note = { text: "hi", author: "me" };
  const core = await read(await wb.xlsx.writeBuffer());
  assert.deepEqual(core.sheet("S")!.toArray(), [["via exceljs"], ["via sheetcraft"]]);
  assert.equal(ws.getCell("A1").note, "hi");
  assert.equal(wb.sheetcraft, wb.getWorksheet("S")!.workbook.sheetcraft);
});

test("rows: values in, keys, counts", () => {
  const ws = new Workbook().addWorksheet();
  ws.columns = [{ header: "Id", key: "id" }, { header: ["Two", "lines"], key: "name", width: 20 }];
  assert.equal(ws.getCell("B2").value, "lines");
  const r = ws.addRow({ id: 1, name: "x" });
  assert.equal(r.number, 3);
  assert.equal(r.getCell("name").value, "x");
  assert.equal(ws.getColumn("name").letter, "B");
  assert.equal(ws.getColumn(2).width, 20);
  assert.equal(ws.getColumn("name").header?.toString(), "Two,lines");
  r.values = [, , "only B"];
  assert.deepEqual(r.values, [, , "only B"]);
  r.height = 25;
  assert.equal(ws.sheetcraft.rows.get(3)?.height, 25);
  assert.equal(ws.findRow(4), undefined);
  assert.equal(ws.getRows(2, 2)!.map((x) => x.number).join(), "2,3");
  assert.equal(ws.lastRow!.number, 3);
});
