// The exceljs-shaped API (sheetcraft/exceljs). Side-by-side checks against exceljs itself are in
// test/exceljs-parity.mjs; these cover what that script does not, and need no exceljs.
import { test } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync, writeFileSync } from "node:fs";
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

test("validations: alike cells share one range, setting one cell splits it", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const list = { type: "list" as const, formulae: ['"a,b"'] };
  for (let r = 1; r <= 4; r++) ws.getCell(`A${r}`).dataValidation = { ...list };
  ws.getCell("B1").dataValidation = { ...list };
  ws.getCell("B2").dataValidation = { type: "whole", operator: "greaterThan", formulae: [0] };
  assert.deepEqual(ws.sheetcraft.validations.map((v) => v.ref), ["A1:A4 B1", "B2"]);
  assert.deepEqual(ws.getCell("A3").dataValidation, list);

  ws.getCell("A2").dataValidation = undefined;
  assert.equal(ws.getCell("A2").dataValidation, undefined);
  assert.deepEqual(ws.sheetcraft.validations.map((v) => v.ref), ["A1 B1 A3:A4", "B2"]);

  const custom = { type: "custom" as const, formulae: ["C1>0"] };
  ws.dataValidations.add("C1:D3", custom);
  assert.equal(ws.getCell("D2").dataValidation, custom); // given back as set, as exceljs does
  assert.equal(ws.dataValidations.find("C1:D9"), undefined); // only part of it is covered
  assert.equal(ws.dataValidations.find("C2:D3"), custom);
  // a list takes no operator, and "any" no allowBlank, as exceljs writes them
  ws.getCell("F1").dataValidation = { type: "list", operator: "greaterThan", formulae: ['"a"'] };
  ws.getCell("F2").dataValidation = { type: "any", allowBlank: true, showInputMessage: true, prompt: "hi" };
  assert.deepEqual(ws.sheetcraft.validations.slice(-2).map(({ operator, allowBlank }) => [operator, allowBlank]), [[undefined, undefined], [undefined, undefined]]);
  ws.dataValidations.remove("F1:F2");
  ws.dataValidations.remove("C2:D2");
  assert.deepEqual(ws.sheetcraft.validations[2].ref, "C1:D1 C3:D3");
  ws.dataValidations.remove("A1:D9");
  assert.deepEqual(ws.sheetcraft.validations, []);

  // read back: numbers and dates as values, the operator spelled out
  ws.getCell("E1").dataValidation = { type: "date", operator: "between", formulae: [new Date(Date.UTC(2020, 0, 1)), new Date(Date.UTC(2021, 0, 1))] };
  ws.getCell("E2").dataValidation = { type: "decimal", operator: "lessThan", formulae: [0.5], allowBlank: true };
  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  const s = back.getWorksheet("S")!;
  assert.deepEqual(s.getCell("E1").dataValidation, { type: "date", operator: "between", formulae: [new Date(Date.UTC(2020, 0, 1)), new Date(Date.UTC(2021, 0, 1))] });
  assert.deepEqual(s.getCell("E2").dataValidation, { type: "decimal", operator: "lessThan", formulae: [0.5], allowBlank: true });
  assert.deepEqual(Object.keys(s.dataValidations.model), ["E1", "E2"]);
});

test("validations over whole columns, read from a file", async () => {
  const wb = new Workbook();
  wb.addWorksheet("S").sheetcraft.validations.push({ ref: "A:A", type: "whole", formula1: "1", formula2: "9" });
  const ws = wb.getWorksheet("S")!;
  assert.deepEqual(ws.getCell("A500").dataValidation, { type: "whole", operator: "between", formulae: [1, 9] });
  ws.getCell("A5").dataValidation = { type: "list", formulae: ['"x"'] };
  assert.deepEqual(ws.sheetcraft.validations.map((v) => v.ref), ["A1:A4 A6:A1048576", "A5"]);
  const back = await read(await wb.xlsx.writeBuffer());
  assert.deepEqual(back.sheets[0].validations.map((v) => v.ref), ["A1:A4 A6:A1048576", "A5"]);
});

test("names: cells and ranges, quoted sheet names, other names left alone", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("My sheet");
  wb.sheetcraft.names.push({ name: "rate", ref: "0.08" }, { name: "local", ref: "'My sheet'!$A$1", sheet: "My sheet" });
  ws.getCell("A1").name = "top";
  ws.getCell("A2").addName("top");
  ws.getCell("B1").addName("top");
  ws.getCell("B2").addName("top");
  assert.equal(wb.sheetcraft.names.find((n) => n.name === "top")!.ref, "'My sheet'!$A$1:$B$2");
  ws.getCell("A1").addName("corner");
  assert.deepEqual(ws.getCell("A1").names, ["top", "corner"]);
  ws.getCell("A1").name = "only";
  assert.deepEqual(ws.getCell("A1").names, ["only"]);
  assert.deepEqual(wb.definedNames.getRanges("top"), { name: "top", ranges: ["'My sheet'!$B$1", "'My sheet'!$A$2:$B$2"] });
  ws.getCell("A1").removeName("only");
  assert.equal(wb.sheetcraft.names.some((n) => n.name === "only" || n.name === "corner"), false);
  // the constant and the sheet-local name are not cell names, and stay
  assert.deepEqual(wb.definedNames.model.map((n) => n.name), ["top"]);
  assert.deepEqual(wb.sheetcraft.names.map((n) => n.name), ["rate", "local", "top"]);

  ws.getCell("A2").value = 1;
  ws.getCell("B2").value = 2;
  const seen: string[] = [];
  wb.definedNames.forEach((name, cell) => seen.push(`${name}:${cell.address}`));
  assert.deepEqual(seen.sort(), ["top:A2", "top:B1", "top:B2"]);
  assert.throws(() => wb.definedNames.add("$A$1", "x"), /needs a sheet/);

  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  assert.deepEqual(back.getWorksheet("My sheet")!.getCell("B1").names, ["top"]);
  back.definedNames.model = [{ name: "fresh", ranges: ["'My sheet'!$C$3"] }];
  assert.deepEqual(back.sheetcraft.names.map((n) => n.name), ["rate", "local", "fresh"]);
});

// a 2×1 PNG
const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEUlEQVR42mP8z8DwnwEIGAEOBQIA/5bX4QAAAABJRU5ErkJggg==", "base64");

test("images: from a file, base64 or a buffer; ids back from a read file", async () => {
  const dir = mkdtempSync(join(tmpdir(), "sheetcraft-img-"));
  const file = join(dir, "a.png");
  writeFileSync(file, PNG);
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const a = wb.addImage({ filename: file, extension: "png" });
  const b = wb.addImage({ base64: PNG.toString("base64"), extension: "png" });
  assert.deepEqual([a, b], [0, 1]);
  ws.addImage(a, "A1:B2");
  ws.addImage(a, { tl: { col: 3, row: 0 }, ext: { width: 2, height: 1 } });
  ws.addImage(b, { tl: { nativeCol: 1, nativeColOff: 5, nativeRow: 4, nativeRowOff: 6 }, br: { col: 3, row: 6 } });
  assert.throws(() => ws.addImage(b, { tl: { col: 0, row: 0 }, ext: { width: 1, height: 1 }, hyperlinks: { hyperlink: "https://x" } }), /hyperlinks/);
  assert.throws(() => ws.addImage(9, "A1:B2"), /no image/);
  assert.throws(() => wb.addImage({ extension: "png" }), /buffer, base64 or filename/);
  const images = ws.getImages();
  assert.deepEqual(images.map((i) => [i.imageId, i.range.tl.model, i.range.br?.model, i.range.editAs]), [
    [0, { nativeCol: 0, nativeColOff: 0, nativeRow: 0, nativeRowOff: 0 }, { nativeCol: 2, nativeColOff: 0, nativeRow: 2, nativeRowOff: 0 }, "oneCell"],
    [0, { nativeCol: 3, nativeColOff: 0, nativeRow: 0, nativeRowOff: 0 }, undefined, undefined],
    [1, { nativeCol: 1, nativeColOff: 5, nativeRow: 4, nativeRowOff: 6 }, { nativeCol: 3, nativeColOff: 0, nativeRow: 6, nativeRowOff: 0 }, "oneCell"],
  ]);

  const bytes = await wb.xlsx.writeBuffer();
  const core = await read(bytes);
  assert.deepEqual(core.sheets[0].pictures.map((p) => Buffer.from(p.data).equals(PNG)), [true, true, true]);
  const back = new Workbook();
  await back.xlsx.load(bytes);
  const got = back.getWorksheet("S")!.getImages();
  // the file and the base64 image hold the same bytes; read back, each picture has its own id or a shared one
  assert.equal(got.length, 3);
  assert.equal(got[0].imageId, got[1].imageId);
  assert.deepEqual(got[1].range.ext, { width: 2, height: 1 });
  assert.equal(got[1].range.editAs, "oneCell");
  const img = back.getImage(got[0].imageId)!;
  assert.equal(img.extension, "png");
  assert.ok(Buffer.from(img.buffer!).equals(PNG));
  // a read picture placed again keeps its bytes
  back.getWorksheet("S")!.addImage(got[2].imageId, "D4:E5");
  const again = await read(await back.xlsx.writeBuffer());
  assert.equal(again.sheets[0].pictures.length, 4);
});

test("image corners in fractions of a cell use the column width and row height", () => {
  const ws = new Workbook().addWorksheet();
  ws.getColumn(2).width = 20;
  ws.getRow(3).height = 30;
  ws.sheetcraft.pictures.length = 0;
  const wb = ws.workbook;
  ws.addImage(wb.addImage({ buffer: PNG, extension: "png" }), { tl: { col: 1.5, row: 2.5 }, br: { col: 2.5, row: 3.5 } });
  const a = ws.sheetcraft.pictures[0].anchor;
  assert.deepEqual(a, { type: "twoCell", from: { col: 2, row: 3, colOffset: 100000, rowOffset: 150000 }, to: { col: 3, row: 4, colOffset: 320000, rowOffset: 90000 }, editAs: "oneCell" });
  assert.equal(ws.getImages()[0].range.tl.col, 1.5);
});
