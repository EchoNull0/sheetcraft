// The exceljs-shaped API (sheetcraft/exceljs). Side-by-side checks against exceljs itself are in
// test/exceljs-parity.mjs; these cover what that script does not, and need no exceljs.
import { test } from "node:test";
import assert from "node:assert/strict";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { PassThrough } from "node:stream";
import { spawnSync } from "node:child_process";
import { dirname } from "node:path";
import { fileURLToPath } from "node:url";
import ExcelJS, { Row, ValueType, Workbook } from "../src/exceljs.js";
import * as core from "../src/index.js";
import { read, type AutoFilter } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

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

test("addTable writes cells; column styles go on them; stdDev and var use Excel's SUBTOTAL numbers", async () => {
  const ws = new Workbook().addWorksheet("T");
  const t = ws.addTable({
    name: "Stats",
    ref: "$B$2",
    totalsRow: true,
    columns: [{ name: "Name" }, { name: "A", totalsRowFunction: "stdDev", style: { font: { bold: true } } }, { name: "B", totalsRowFunction: "var" }],
    rows: [["x", 1, 2], ["y", 3, 5]],
  });
  assert.equal(ws.getTable("Stats"), t);
  assert.deepEqual(ws.getTables(), [t]);
  assert.equal(t.sheetcraft.ref, "B2:D5");
  assert.deepEqual(ws.getRow(2).values, [, , "Name", "A", "B"]);
  assert.equal(ws.getCell("B5").value, "Total");
  assert.deepEqual(ws.getCell("C5").value, { formula: "SUBTOTAL(107,Stats[A])" });
  assert.equal(ws.getCell("D5").formula, "SUBTOTAL(110,Stats[B])");
  for (const a of ["C2", "C3", "C4", "C5"]) assert.equal(ws.getCell(a).font?.bold, true, a);
  assert.equal(ws.getCell("B3").font?.bold, undefined);
  // no column shows a button: no filter
  const core = await read(await ws.workbook.xlsx.writeBuffer());
  const ct = core.sheets[0].tables[0];
  assert.equal(ct.autoFilter, false);
  assert.deepEqual(t.sheetcraft.columns.map((c) => c.hiddenButton), [undefined, undefined, undefined]);
  assert.deepEqual(ct.style, { name: "TableStyleMedium2", showFirstColumn: false, showLastColumn: false, showRowStripes: false, showColumnStripes: false });
  assert.throws(() => ws.addTable({ name: "stats", ref: "H1", columns: [{ name: "a" }], rows: [[1]] }), /duplicate table name/);
  assert.throws(() => ws.addTable({ name: "X", ref: "H1", columns: [{ name: "" }], rows: [[1]] }), /Column 0 must have a name/);
  assert.throws(() => ws.addTable({ name: "X", ref: "H1", columns: [{ name: "a" }, { name: "b", totalsRowFunction: "median" as never }], rows: [] }), /Invalid Totals Row Function: median/);
});

test("tables read from a file: kept as they are, and can grow, move and lose rows", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("T");
  ws.addTable({ name: "Items", ref: "A1", columns: [{ name: "k", filterButton: true }, { name: "v" }], rows: [[1, "a"], [2, "b"]] });
  // a calculated column set through the sheetcraft API: not in the exceljs model, kept anyway
  ws.getTable("Items")!.sheetcraft.columns[1].formula = "Items[[#This Row],[k]]&\"!\"";
  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  const bs = back.getWorksheet("T")!;
  const t = bs.getTable("Items")!;
  assert.equal(t.ref, "A1");
  assert.deepEqual(t.model.rows, [[1, "a"], [2, "b"]]);
  assert.deepEqual(t.model.columns.map((c) => c.filterButton), [true, false]);
  assert.equal(t.dirty, false);
  // untouched, written back as read
  const same = await read(await back.xlsx.writeBuffer());
  assert.equal(same.sheets[0].tables[0].columns[1].formula, "Items[[#This Row],[k]]&\"!\"");
  // edits to the cells are what commit stores, not the rows as read
  bs.getCell("B2").value = "edited";
  t.addRow([3, "c"]);
  t.commit();
  assert.equal(t.sheetcraft.ref, "A1:B4");
  assert.deepEqual(bs.getCell("B2").value, "edited");
  assert.deepEqual(bs.getRow(4).values, [, 3, "c"]);
  // move: the old footprint is cleared
  t.ref = "D10";
  t.removeRows(0, 2);
  t.commit();
  assert.equal(t.sheetcraft.ref, "D10:E11");
  assert.equal(bs.getCell("A1").value, null);
  assert.deepEqual(bs.getRow(11).values, [, , , , 3, "c"]);
  // a button turned off: no filter left
  t.getColumn(0).filterButton = false;
  const moved = await read(await back.xlsx.writeBuffer());
  const mt = moved.sheets[0].tables[0];
  assert.equal(mt.ref, "D10:E11");
  assert.equal(mt.autoFilter, false);
  assert.equal(mt.columns[1].formula, "Items[[#This Row],[k]]&\"!\"");
  // removing a table leaves its cells
  bs.removeTable("Items");
  assert.deepEqual(bs.getTables(), []);
  assert.equal(bs.getCell("D11").value, 3);
});

test("columns added and removed; a table made with the sheetcraft API shows up", () => {
  const ws = new Workbook().addWorksheet("T");
  const t = ws.addTable({ name: "W", ref: "A1", columns: [{ name: "a" }, { name: "b" }, { name: "c" }], rows: [[1, 2, 3]] });
  t.removeColumns(1);
  t.addColumn({ name: "z" }, [9], 0);
  t.commit();
  assert.deepEqual(ws.getRow(1).values, [, "z", "a", "c"]);
  assert.deepEqual(ws.getRow(2).values, [, 9, 1, 3]);
  assert.equal(t.sheetcraft.ref, "A1:C2");
  // shrinking in place clears what is left below and to the right
  t.addRow([4, 5, 6]);
  t.commit();
  t.removeRows(0);
  t.removeColumns(2);
  t.commit();
  assert.equal(t.sheetcraft.ref, "A1:B2");
  assert.deepEqual(ws.getRow(2).values, [, 4, 5]);
  assert.deepEqual(ws.getRow(3).values, []);
  assert.equal(ws.getCell("C1").value, null);
  ws.getCell("F1").value = "h";
  ws.getCell("F2").value = 1;
  ws.sheetcraft.addTable({ name: "Core", ref: "F1:F2" });
  const c = ws.getTable("Core")!;
  assert.equal(c.theme, "TableStyleMedium2");
  assert.equal(c.showRowStripes, true);
  assert.deepEqual(c.model.rows, [[1]]);
  c.theme = "TableStyleDark1";
  c.showRowStripes = false;
  return ws.workbook.xlsx.writeBuffer().then(async (b) => {
    const st = (await read(b)).sheets[0].tables[1].style;
    assert.deepEqual(st, { name: "TableStyleDark1", showFirstColumn: false, showLastColumn: false, showRowStripes: false, showColumnStripes: false });
  });
});

test("conditional formatting: exceljs rule shapes become Excel's rules", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const red = { type: "pattern" as const, pattern: "solid" as const, bgColor: { argb: "FFFFC7CE" } };
  ws.addConditionalFormatting({
    ref: "$B$2:$B$9 D2:D9",
    rules: [
      { type: "containsText", operator: "containsErrors", style: { fill: red } },
      { type: "containsText", operator: "notContains", text: 'a"b', style: { fill: red } },
      { type: "timePeriod", timePeriod: "today", style: { font: { bold: true } } },
      { type: "iconSet", cfvo: [{ type: "percent", value: 0 }, { type: "percent", value: 50 }, { type: "num", value: "$A$1" }] },
      { type: "dataBar", cfvo: [{ type: "num", value: 0 }, { type: "max" }], color: { argb: "FF638EC6" }, minLength: 0, maxLength: 100, gradient: false },
      { type: "aboveAverage", stopIfTrue: true, equalAverage: true, style: { numFmt: "0.0%" } },
      { type: "iconSet", iconSet: "3TrafficLights", cfvo: [{ type: "min" }, { type: "num", value: 1 }, { type: "num", value: 2 }] },
    ],
  });
  const core = (await read(await wb.xlsx.writeBuffer())).sheets[0].conditionalFormats;
  assert.equal(core.length, 1);
  assert.equal(core[0].ref, "B2:B9 D2:D9");
  const [err, notText, today, icons, bar, avg, lights] = core[0].rules;
  assert.deepEqual([err.type, err.operator, err.formulas], ["containsErrors", undefined, ["ISERROR(B2)"]]);
  assert.deepEqual([notText.type, notText.operator, notText.text, notText.formulas], ["notContainsText", "notContains", 'a"b', ['ISERROR(SEARCH("a""b",B2))']]);
  assert.deepEqual(today.formulas, ["FLOOR(B2,1)=TODAY()"]);
  // exceljs's default icon set name is not one Excel knows
  assert.equal(icons.iconSet?.iconSet, "3TrafficLights1");
  assert.equal(lights.iconSet?.iconSet, "3TrafficLights1");
  assert.deepEqual(icons.iconSet?.values.map((v) => v.value), ["0", "50", "$A$1"]);
  assert.deepEqual(bar.dataBar, { values: [{ type: "num", value: "0" }, { type: "max" }], color: { rgb: "FF638EC6" }, minLength: 0, maxLength: 100 });
  assert.deepEqual([avg.stopIfTrue, avg.equalAverage, avg.style?.numFmt], [true, true, "0.0%"]);
  assert.deepEqual(core[0].rules.map((r) => r.priority), [1, 2, 3, 4, 5, 6, 7]);

  // and back in exceljs's shape, thresholds as numbers where they are numbers
  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  const rules = back.getWorksheet("S")!.conditionalFormattings[0].rules;
  assert.deepEqual([rules[0].type, rules[0].operator], ["containsText", "containsErrors"]);
  assert.deepEqual([rules[1].type, rules[1].operator, rules[1].text], ["notContainsText", "notContains", 'a"b']);
  assert.deepEqual(rules[3].cfvo, [{ type: "percent", value: 0 }, { type: "percent", value: 50 }, { type: "num", value: "$A$1" }]);
  assert.deepEqual(rules[4].color, { argb: "FF638EC6" });
  assert.deepEqual(rules[5].style, { numFmt: "0.0%" });
});

test("conditional formatting: what cannot be written is refused", async () => {
  const bad: [object, RegExp][] = [
    [{ type: "iconSet", iconSet: "3Stars", cfvo: [{ type: "min" }, { type: "num", value: 1 }, { type: "num", value: 2 }] }, /3Stars.*Excel 2010/],
    [{ type: "iconSet", iconSet: "3Arrows", icons: [{ iconSet: "3Flags", iconId: 0 }], cfvo: [{ type: "min" }, { type: "num", value: 1 }] }, /custom icons/],
    [{ type: "dataBar", cfvo: [{ type: "min" }, { type: "max" }] }, /2 cfvo and a color/],
    [{ type: "containsText", operator: "containsText" }, /needs text or a formula/],
    [{ type: "cellIs", operator: "between", formulae: [1] }, /needs 2 formulas/],
  ];
  for (const [rule, msg] of bad) {
    const wb = new Workbook();
    wb.addWorksheet("S").addConditionalFormatting({ ref: "A1:A3", rules: [rule as never] });
    await assert.rejects(wb.xlsx.writeBuffer(), msg, JSON.stringify(rule));
  }
});

test("conditional formatting: removing, replacing, and rules left as read keep their extension", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  ws.addConditionalFormatting({ ref: "A1:A3", rules: [{ type: "expression", formulae: ["A1>1"], style: { font: { bold: true } } }] });
  ws.addConditionalFormatting({ ref: "B1:B3", rules: [{ type: "expression", formulae: ["B1>1"], style: { font: { bold: true } } }] });
  ws.addConditionalFormatting({ ref: "C1:C3", rules: [{ type: "expression", formulae: ["C1>1"], style: { font: { bold: true } } }] });
  ws.removeConditionalFormatting(1);
  assert.deepEqual(ws.conditionalFormattings.map((f) => f.ref), ["A1:A3", "C1:C3"]);
  ws.removeConditionalFormatting((f) => f.ref === "C1:C3"); // as Array.filter: keeps C
  assert.deepEqual(ws.conditionalFormattings.map((f) => f.ref), ["C1:C3"]);
  ws.removeConditionalFormatting();
  assert.deepEqual(ws.conditionalFormattings, []);

  // a file with an Excel 2010 data bar link and a pivot flag
  const ext =
    `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
    `<x14:id>{00000000-0000-0000-0000-000000000001}</x14:id></ext></extLst>`;
  ws.conditionalFormattings = [
    { ref: "A1:A3", rules: [{ type: "dataBar", cfvo: [{ type: "min" }, { type: "max" }], color: { argb: "FF638EC6" } }] },
    { ref: "B1:B3", rules: [{ type: "dataBar", cfvo: [{ type: "min" }, { type: "max" }], color: { argb: "FF638EC6" } }] },
  ];
  const files = await readZip(await wb.xlsx.writeBuffer());
  const xml = new TextDecoder().decode(files.get("xl/worksheets/sheet1.xml")!).replaceAll("</dataBar>", `</dataBar>${ext}`).replace(`<conditionalFormatting sqref="B1:B3">`, `<conditionalFormatting pivot="1" sqref="B1:B3">`);
  files.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml));
  const patched = await writeZip([...files].map(([name, data]) => ({ name, data })));

  const back = new Workbook();
  await back.xlsx.load(patched);
  const s = back.getWorksheet("S")!;
  // the first rule is changed, the second left alone: only it keeps the link
  (s.conditionalFormattings[0].rules[0].color as { argb: string }).argb = "FFFF0000";
  const again = new TextDecoder().decode((await readZip(await back.xlsx.writeBuffer())).get("xl/worksheets/sheet1.xml")!);
  assert.equal(again.split(ext).length, 2, again);
  assert.match(again, /<conditionalFormatting sqref="A1:A3"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"\/><cfvo type="max"\/><color rgb="FFFF0000"\/><\/dataBar><\/cfRule>/);
  assert.match(again, /<conditionalFormatting pivot="1" sqref="B1:B3">/);

  // never asked for, the sheetcraft model is written as read
  const untouched = new Workbook();
  await untouched.xlsx.load(patched);
  const plain = new TextDecoder().decode((await readZip(await untouched.xlsx.writeBuffer())).get("xl/worksheets/sheet1.xml")!);
  assert.equal(plain.split(ext).length, 3);
});

test("autoFilter: exceljs's forms, and criteria read from a file kept while the range stays", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  assert.equal(ws.autoFilter, null);
  for (let r = 1; r <= 4; r++) ws.getRow(r).values = [r, r * 2, r * 3];
  ws.autoFilter = "A1:C1";
  assert.equal(ws.autoFilter, "A1:C1");
  assert.deepEqual(ws.sheetcraft.autoFilter, { ref: "A1:C1" });
  ws.autoFilter = { from: { row: 1, column: 1 }, to: "$C$4" };
  assert.deepEqual(ws.sheetcraft.autoFilter, { ref: "A1:C4" });
  ws.autoFilter = { from: "A1", to: undefined as unknown as string };
  assert.equal(ws.sheetcraft.autoFilter, undefined);
  ws.autoFilter = null;
  assert.equal(ws.sheetcraft.autoFilter, undefined);
  assert.deepEqual(wb.addWorksheet("T", { autoFilter: "B2:C3" }).sheetcraft.autoFilter, { ref: "B2:C3" });
  ws.autoFilter = "A1:C4";
  (ws.sheetcraft.autoFilter as AutoFilter).columns = [{ colId: 1, criteria: { type: "values", values: ["4"] } }];

  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  const s = back.getWorksheet("S")!;
  assert.equal(s.autoFilter, "A1:C4");
  assert.equal(back.getWorksheet("T")!.autoFilter, "B2:C3");
  // the same range keeps the criteria; another drops them
  s.autoFilter = { from: "A1", to: "C4" };
  assert.deepEqual(s.sheetcraft.autoFilter?.columns, [{ colId: 1, criteria: { type: "values", values: ["4"] } }]);
  s.autoFilter = "A1:C3";
  assert.deepEqual(s.sheetcraft.autoFilter, { ref: "A1:C3" });
  // not exceljs's own names: the hidden _FilterDatabase stays out of definedNames
  assert.deepEqual(back.definedNames.model, []);

  const plainSheet = new Workbook();
  plainSheet.addWorksheet("P").getCell("A1").value = 1;
  const p2 = new Workbook();
  await p2.xlsx.load(await plainSheet.xlsx.writeBuffer());
  assert.equal(p2.getWorksheet("P")!.autoFilter, undefined);
});

test("spliceRows: insert, delete and replace rows; what points at cells follows", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const other = wb.addWorksheet("T");
  for (let r = 1; r <= 6; r++) ws.getRow(r).values = [r, r * 10];
  ws.getCell("C6").value = { formula: "SUM(A1:A5)", result: 15 };
  other.getCell("A1").value = { formula: "S!B4", result: 40 };
  ws.mergeCells("A5:B5");
  ws.getRow(4).font = { bold: true };
  ws.getRow(4).height = 30;
  wb.definedNames.add("S!$B$4", "four");

  ws.spliceRows(3, 0, ["x"], ["y"]); // insert two rows before 3
  assert.deepEqual(ws.getColumn(1).values.slice(1), [1, 2, "x", "y", 3, 4, 5, 6]);
  assert.equal(ws.getCell("C8").formula, "SUM(A1:A7)");
  assert.equal(other.getCell("A1").formula, "S!B6");
  assert.deepEqual(ws.sheetcraft.merges, ["A7:B7"]);
  assert.equal(ws.getCell("B7").isMerged, true);
  assert.equal(ws.getRow(6).font?.bold, true);
  assert.equal(ws.getRow(6).height, 30);
  assert.equal(ws.getRow(4).font, undefined);
  assert.deepEqual(wb.definedNames.getRanges("four").ranges, ["S!$B$6"]);
  // a new cell in a moved styled row still takes the row's style
  assert.equal(ws.getCell("F6").font?.bold, true);

  ws.spliceRows(3, 2); // and delete them again
  assert.deepEqual(ws.getColumn(1).values.slice(1), [1, 2, 3, 4, 5, 6]);
  assert.equal(ws.getCell("C6").formula, "SUM(A1:A5)");
  assert.equal(other.getCell("A1").formula, "S!B4");
  assert.equal(ws.getRow(4).font?.bold, true);

  ws.spliceRows(2, 1, ["a", "b"], ["c"]); // replace row 2 and insert one
  assert.deepEqual(ws.getSheetValues().slice(1, 5).map((r) => r.slice(1)), [[1, 10], ["a", "b"], ["c"], [3, 30]]);
  assert.equal(ws.getCell("C7").formula, "SUM(A1:A6)");
  ws.spliceRows(2, 3, ["only"]); // replace one, delete two: the formula's range shrinks
  assert.deepEqual(ws.getColumn(1).values.slice(1), [1, "only", 4, 5, 6]);
  assert.equal(ws.getCell("C5").formula, "SUM(A1:A4)");

  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  assert.deepEqual(back.getWorksheet("S")!.getColumn(1).values.slice(1), [1, "only", 4, 5, 6]);
  assert.equal(back.getWorksheet("T")!.getCell("A1").formula, "S!B3");
});

test("insertRow, insertRows and duplicateRow copy styles as exceljs", () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  ws.getRow(1).values = ["top", "x"];
  ws.getCell("A1").font = { italic: true };
  ws.getCell("C1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFF0000" } }; // empty but styled
  ws.getRow(1).height = 25;
  ws.getRow(2).values = ["bottom"];
  ws.getCell("A2").font = { bold: true };

  const r = ws.insertRow(2, ["mid"], "i");
  assert.equal(r.number, 2);
  assert.equal(ws.getCell("A2").font?.italic, true);
  assert.equal(ws.sheetcraft.getCell("C2"), undefined); // empty cells only with "+"
  assert.equal(ws.getRow(2).height, 25);
  ws.insertRow(2, ["mid2"], "i+");
  assert.equal(ws.getCell("C2").fill?.type, "pattern");
  ws.insertRow(1, ["first"], "o");
  assert.equal(ws.getCell("A1").font?.italic, true);
  assert.equal(ws.getCell("A1").value, "first");

  const rows = ws.insertRows(5, [["p"], ["q"]], "o")!;
  assert.deepEqual(rows.map((x) => x.number), [5, 6]);
  assert.equal(ws.getCell("A5").font?.bold, true); // from the row below, "bottom"
  assert.deepEqual(ws.getColumn(1).values.slice(1), ["first", "top", "mid2", "mid", "p", "q", "bottom"]);

  ws.duplicateRow(2, 2, true);
  assert.deepEqual(ws.getColumn(1).values.slice(1), ["first", "top", "top", "top", "mid2", "mid", "p", "q", "bottom"]);
  assert.equal(ws.getCell("B4").value, "x");
  assert.equal(ws.getCell("C4").fill?.type, "pattern");
  assert.equal(ws.getRow(4).height, 25);
  ws.duplicateRow(7, 1); // over row 8
  assert.deepEqual(ws.getColumn(1).values.slice(1), ["first", "top", "top", "top", "mid2", "mid", "p", "p", "bottom"]);

  ws.addRow(["last"], "i");
  assert.equal(ws.getCell("A10").font?.bold, true);
});

test("spliceRows keeps tables, conditional formatting and the filter models in step", () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const table = ws.addTable({ name: "T1", ref: "A3", columns: [{ name: "N", filterButton: true }], rows: [[1], [2]] });
  ws.addConditionalFormatting({ ref: "C3:C9", rules: [{ type: "expression", priority: 1, formulae: ["C3>0"] }] });
  const cfBefore = ws.conditionalFormattings;
  ws.autoFilter = "E1:F4";
  const far = wb.addWorksheet("Far");
  far.addConditionalFormatting({ ref: "A1", rules: [{ type: "expression", priority: 1, formulae: ["A1>0"] }] });
  const farList = far.conditionalFormattings;

  ws.spliceRows(1, 0, ["new"]);
  assert.equal(table.table.tableRef, "A4:A6");
  assert.equal(table.table.ref, "A4");
  assert.deepEqual(table.table.rows, [[1], [2]]);
  assert.equal(ws.getTable("T1"), table);
  assert.notEqual(ws.conditionalFormattings, cfBefore); // made again from the sheet
  assert.equal(ws.conditionalFormattings[0].ref, "C4:C10");
  assert.deepEqual((ws.conditionalFormattings[0].rules[0] as { formulae: string[] }).formulae, ["C4>0"]);
  assert.equal(ws.autoFilter, "E2:F5");
  assert.equal(far.conditionalFormattings, farList); // untouched: stays as given

  // a table change not yet committed must be committed first; nothing moves
  table.addRow([3]);
  assert.throws(() => ws.spliceRows(1, 1), /commit\(\)/);
  assert.equal(ws.getCell("A1").value, "new");
  table.commit();
  assert.equal(table.table.tableRef, "A4:A7");

  ws.spliceRows(1, 1);
  assert.equal(table.table.tableRef, "A3:A6");
  assert.deepEqual(table.table.rows, [[1], [2], [3]]);
  ws.autoFilter = "E1:F2";
  ws.spliceRows(1, 2); // the filter's rows all go
  assert.equal(ws.autoFilter, null);
  assert.equal(table.table.tableRef, "A1:A4");
});

test("spliceRows that Excel would refuse changes nothing", () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  ws.getCell("A1").value = 1;
  ws.getCell("B2").value = { formula: "TRANSPOSE(A1:A2)", shareType: "array" as const, ref: "B2:B3" };
  assert.throws(() => ws.spliceRows(3, 0, ["x"]), /array formula/);
  assert.throws(() => ws.spliceRows(3, 1), /array formula/);
  assert.equal(ws.getCell("A1").value, 1);
  assert.equal(ws.sheetcraft.getCell("A3"), undefined);
  assert.throws(() => ws.spliceRows(0, 1), RangeError);
  assert.throws(() => ws.spliceRows(1, -1), RangeError);
});

test("spliceRows: replaced rows keep references to them; row styles of replaced and deleted rows go", () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const other = wb.addWorksheet("T");
  for (let r = 1; r <= 8; r++) ws.getRow(r).values = [r, r * 10];
  other.getCell("A1").value = { formula: "S!B2", result: 20 };
  ws.getRow(2).font = { bold: true };
  ws.getRow(5).font = { italic: true };
  ws.getRow(6).font = { underline: true };
  ws.spliceRows(2, 1, ["a"], ["b"]); // row 2 replaced in place, one row inserted after it
  assert.equal(other.getCell("A1").formula, "S!B2");
  assert.equal(ws.getCell("E2").font, undefined);
  assert.equal(ws.getCell("E6").font?.italic, true);
  ws.spliceRows(6, 1); // the italic row goes; the underlined one moves up
  assert.equal(ws.getCell("F6").font?.underline, true);
  assert.equal(ws.getCell("F7").font, undefined);
  assert.equal(ws.getCell("F5").font, undefined);
  // a merge that grows gets cells for its new places
  ws.mergeCells("H20:H21");
  ws.spliceRows(21, 0, []);
  assert.deepEqual(ws.sheetcraft.merges, ["H20:H22"]);
  assert.ok(ws.sheetcraft.getCell("H21") && ws.sheetcraft.getCell("H22"));
});

test("insertRows and insertRow: style sources and empty cells", () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  ws.getRow(1).values = ["one"];
  ws.getCell("B1").border = { top: { style: "thin" } }; // empty but styled
  ws.getRow(2).values = ["two"];
  ws.getCell("A2").font = { bold: true };
  ws.insertRows(2, [["p"], ["q"]], "i+");
  assert.equal(ws.getCell("B2").border?.top?.style, "thin");
  assert.equal(ws.getCell("B3").border?.top?.style, "thin");
  ws.insertRow(5, ["pre"], "o"); // after the last row: nothing below to copy
  assert.equal(ws.sheetcraft.getCell("B5"), undefined);
  ws.insertRow(4, ["pre"], "o"); // copies "two", now below it
  assert.equal(ws.getCell("A4").font?.bold, true);
  assert.equal(ws.getCell("A5").value, "two");
});

test("document properties: exceljs defaults, kept in the sheetcraft workbook, written and read", async () => {
  const wb = new Workbook();
  assert.equal(wb.title, "");
  assert.equal(wb.company, "");
  assert.ok(wb.created instanceof Date);
  assert.equal(wb.modified, wb.created);
  assert.equal(wb.creator, undefined);
  wb.creator = "me";
  wb.revision = 12;
  wb.lastPrinted = new Date(Date.UTC(2025, 0, 2));
  assert.equal(wb.sheetcraft.properties.creator, "me");
  assert.equal(wb.sheetcraft.properties.revision, "12");
  wb.title = undefined;
  assert.ok(!("title" in wb.sheetcraft.properties));
  (wb as { company?: string | null }).company = null;
  assert.ok(!("company" in wb.sheetcraft.properties));
  wb.addWorksheet("A");
  const core = await read(await wb.xlsx.writeBuffer());
  assert.equal(core.properties.creator, "me");
  assert.equal(core.properties.revision, "12");
  assert.equal(core.properties.lastPrinted?.toISOString(), "2025-01-02T00:00:00.000Z");
  assert.equal(core.properties.subject, "");
  // loading replaces them with the file's
  core.properties = { title: "only", revision: "draft" };
  const back = new Workbook();
  await back.xlsx.load(await (await import("../src/index.js")).write(core));
  assert.equal(back.title, "only");
  assert.equal(back.revision, undefined);
  assert.equal(back.created, undefined);
  assert.equal(back.company, undefined);
});

test("adding rows one by one takes time in proportion to the rows", () => {
  const time = (n: number) => {
    const ws = new Workbook().addWorksheet("A");
    const t = performance.now();
    for (let i = 0; i < n; i++) ws.addRow([i, `x${i}`, i * 2, true]).getCell(2).font = { bold: i % 2 === 0 };
    assert.equal(ws.rowCount, n);
    return performance.now() - t;
  };
  time(2000);
  // when each row looked through all cells, 40000 rows took over 50 times as long as 5000
  const small = time(5000), big = time(40000);
  assert.ok(big < small * 25 + 200, `5000 rows ${small.toFixed(0)} ms, 40000 rows ${big.toFixed(0)} ms`);
});

// ---------------------------------------------------------------- stream.xlsx.WorkbookWriter

function sink() {
  const s = new PassThrough();
  const parts: Buffer[] = [];
  s.on("data", (c: Buffer) => parts.push(c));
  return { stream: s, bytes: () => new Uint8Array(Buffer.concat(parts)) };
}

test("streaming writer: committed rows are written out and leave memory", async () => {
  const out = sink();
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: out.stream, useStyles: true });
  const ws = wb.addWorksheet("Data");
  ws.columns = [{ header: "N", key: "n", width: 6 }, { header: "Text", key: "t" }];
  for (let i = 1; i <= 5000; i++) {
    const row = ws.addRow({ n: i, t: `row ${i}` });
    if (i === 10) row.getCell(2).font = { bold: true };
    row.commit();
    // the sheet holds only rows not yet turned into XML
    assert.ok(ws.sheetcraft.cells().length <= 2 * 100, `${ws.sheetcraft.cells().length} cells held at row ${i}`);
  }
  assert.throws(() => ws.getRow(20), /committed/);
  assert.throws(() => ws.getCell("A20"), /committed/);
  assert.equal(ws.findRow(20), undefined);
  assert.equal(ws.lastRow, undefined);
  assert.equal(ws.rowCount, 5001);
  ws.addRow([1, "after"]);
  assert.equal(ws.lastRow!.number, 5002);
  await wb.commit();
  const back = await read(out.bytes());
  const s = back.sheet("Data")!;
  assert.equal(s.lastRow, 5002);
  assert.equal(s.get("B11"), "row 10");
  assert.equal(s.cell("B11").style?.font?.bold, true);
  assert.equal(s.columns.get(1)?.width, 6);
  assert.equal(back.properties.creator, "ExcelJS");
});

test("streaming writer: sheets can be filled in any order and come out in the order added", async () => {
  const out = sink();
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: out.stream });
  const a = wb.addWorksheet("A");
  const b = wb.addWorksheet("B");
  for (let i = 1; i <= 300; i++) {
    a.addRow([`a${i}`]).commit();
    b.addRow([`b${i}`]).commit();
    if (i % 100 === 0) await new Promise((r) => setImmediate(r));
  }
  // B's rows wait for A; B can still change its columns until its rows are written
  b.getColumn(1).width = 30;
  a.commit();
  b.addRow(["last"]);
  await wb.commit();
  assert.equal(b.committed, true);
  const back = await read(out.bytes());
  assert.deepEqual(back.sheets.map((s) => s.name), ["A", "B"]);
  assert.equal(back.sheet("A")!.get("A300"), "a300");
  assert.equal(back.sheet("B")!.get("A300"), "b300");
  assert.equal(back.sheet("B")!.get("A301"), "last");
  assert.equal(back.sheet("B")!.columns.get(1)?.width, 30);
});

test("streaming writer: without useStyles, cells are unstyled and dates mm-dd-yy, as exceljs", async () => {
  const out = sink();
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: out.stream, creator: "me", useSharedStrings: true });
  const ws = wb.addWorksheet();
  const row = ws.addRow([new Date(Date.UTC(2024, 1, 3)), 1.5, "x", "x"]);
  row.getCell(2).numFmt = "0.00";
  row.getCell(3).font = { bold: true };
  assert.equal(ws.getCell("C1").font?.bold, true);
  await wb.commit();
  const back = await read(out.bytes());
  const s = back.sheet("sheet1")!;
  assert.equal(s.cell("A1").numFmt, "mm-dd-yy");
  assert.deepEqual(s.get("A1"), new Date(Date.UTC(2024, 1, 3)));
  assert.equal(s.cell("B1").numFmt, undefined);
  assert.equal(s.cell("C1").style, undefined);
  assert.equal(back.properties.creator, "me");
  const files = await readZip(out.bytes());
  assert.ok(files.has("xl/sharedStrings.xml"));
});

test("streaming writer: what it cannot do is refused", () => {
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: sink().stream });
  const ws = wb.addWorksheet("S");
  ws.addRow([1]);
  assert.throws(() => ws.spliceRows(1, 1), /streaming/);
  assert.throws(() => ws.insertRow(1, [2]), /streaming/);
  assert.throws(() => ws.insertRows(1, [[2]]), /streaming/);
  assert.throws(() => ws.duplicateRow(1, 1), /streaming/);
  assert.throws(() => ws.addTable({ name: "T", ref: "A1", columns: [{ name: "x" }], rows: [] }), /streaming/);
  assert.throws(() => wb.removeWorksheet("S"), /cannot remove/);
  // committing an earlier row after a later one changes nothing
  const early = ws.getRow(5);
  ws.getRow(10).commit();
  early.commit();
  assert.throws(() => ws.getRow(7), /committed/);
  assert.equal(ws.addRow([1]).number, 11);
  ws.commit();
  assert.throws(() => ws.getCell("A5"), /committed/);
});

test("streaming writer: a failing stream fails commit()", async () => {
  const { Writable } = await import("node:stream");
  const bad = new Writable({ write: (_c, _e, cb) => cb(new Error("disk full")) });
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: bad });
  const ws = wb.addWorksheet("S");
  // more than the stream buffers hold, so the writer waits on a stream that has failed
  const { randomBytes } = await import("node:crypto");
  for (let i = 0; i < 20000; i++) {
    ws.addRow([i, randomBytes(32).toString("hex")]).commit();
    if (i % 1000 === 0) await new Promise((r) => setImmediate(r));
  }
  await assert.rejects(wb.commit(), /disk full/);
});

test("streaming writer: to a file, or to `readable` when given neither", async () => {
  const dir = mkdtempSync(join(tmpdir(), "sheetcraft-stream-"));
  const file = join(dir, "s.xlsx");
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: file });
  wb.addWorksheet("F").addRow(["file"]).commit();
  await wb.commit();
  const { readFileSync } = await import("node:fs");
  assert.equal((await read(readFileSync(file))).sheet("F")!.get("A1"), "file");

  const wb2 = new ExcelJS.stream.xlsx.WorkbookWriter();
  const bytes = new Response(wb2.readable).arrayBuffer();
  const ws = wb2.addWorksheet("R");
  ws.addRow(["readable"]);
  ws.getCell("B1").value = { text: "link", hyperlink: "https://example.com/" };
  ws.getCell("A1").note = "hi";
  ws.mergeCells("C1:D2");
  await wb2.commit();
  const s = (await read(await bytes)).sheet("R")!;
  assert.equal(s.get("A1"), "readable");
  assert.equal(s.cell("B1").hyperlink, "https://example.com/");
  assert.equal(s.cell("A1").note?.text, "hi");
  assert.deepEqual(s.merges, ["C1:D2"]);
});

test("streaming writer: pictures, as with a workbook in memory", async () => {
  const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAIAAAABCAYAAAD0In+KAAAAEUlEQVR42mP8z8DwnwEIGAEOBQIA/5bX4QAAAABJRU5ErkJggg==", "base64");
  const out = sink();
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: out.stream });
  const id = wb.addImage({ buffer: PNG, extension: "png" });
  const ws = wb.addWorksheet("P");
  ws.addRow(["x"]).commit();
  ws.addImage(id, "B2:C4");
  await wb.commit();
  const s = (await read(out.bytes())).sheet("P")!;
  assert.equal(s.pictures.length, 1);
  assert.deepEqual([...s.pictures[0].data], [...PNG]);
});

test("streaming writer: a sheet's columns can be set once the sheets before it are written", async () => {
  const out = sink();
  const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: out.stream });
  const a = wb.addWorksheet("A");
  const b = wb.addWorksheet("B");
  for (let i = 1; i <= 250; i++) a.addRow([i]).commit();
  a.commit();
  for (let i = 0; i < 20; i++) await new Promise((r) => setImmediate(r));
  b.columns = [{ header: "Wide", width: 40 }];
  b.addRow(["x"]).commit();
  await wb.commit();
  const back = await read(out.bytes());
  assert.equal(back.sheet("B")!.columns.get(1)?.width, 40);
  assert.equal(back.sheet("A")!.get("A250"), 250);
});

test("a style given in columns goes to the cells made in the column later", () => {
  const ws = new Workbook().addWorksheet("S");
  ws.columns = [{ key: "a" }, { key: "b", style: { numFmt: "0.00", font: { italic: true } } }];
  const row = ws.addRow({ a: 1, b: 2 });
  assert.equal(row.getCell(2).numFmt, "0.00");
  assert.equal(row.getCell(2).font?.italic, true);
  assert.equal(row.getCell(1).numFmt, undefined);
});

// ---------------------------------------------------------------- streaming reader

async function streamFile(): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addWorksheet("Data");
  ws.addRow(["head", "when"]);
  for (let i = 2; i <= 300; i++) ws.addRow([i, new Date(Date.UTC(2024, 0, i))]);
  ws.getRow(5).hidden = true;
  ws.getRow(6).height = 30;
  ws.getCell("E7").value = { formula: "B7+1", result: new Date(Date.UTC(2024, 0, 8)) };
  ws.getCell("C9").note = "a note";
  ws.getCell("B10").numFmt = "yyyy-mm-dd";
  wb.addWorksheet("Second", { state: "hidden" }).addRow(["x"]);
  return wb.xlsx.writeBuffer();
}

test("streaming reader: rows, row settings and dates with and without styles", async () => {
  const bytes = await streamFile();
  const seen: unknown[][] = [];
  const kept: InstanceType<typeof Row>[] = [];
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(bytes, {});
  for await (const ws of reader) {
    for await (const row of ws) {
      seen.push([ws.name, row.number]);
      kept.push(row);
    }
    if (ws.name === "Data") assert.deepEqual(ws.dimensions, { top: 1, left: 1, bottom: 300, right: 5 });
    if (ws.name === "Second") assert.equal(ws.state, "hidden");
  }
  assert.equal(seen.length, 301);
  // rows kept stay readable after the reader has moved on
  assert.deepEqual(kept[0].values, [, "head", "when"]);
  assert.equal(kept[4].hidden, true);
  assert.equal(kept[5].height, 30);
  // styles ignored (the default): dates are serial numbers, as in exceljs
  assert.equal(kept[2].getCell(2).value, 45294);
  assert.equal(kept[9].getCell(2).value, 45301);
  assert.equal(kept[9].getCell(2).numFmt, undefined);
  assert.deepEqual(kept[6].getCell(5).value, { formula: "B7+1", result: 45299 });
  assert.equal(kept[8].getCell(3).note, "a note");
  // styles cached: dates are Dates, but a formula's result stays a number, as in exceljs
  const styled = new ExcelJS.stream.xlsx.WorkbookReader(bytes, { styles: "cache" });
  for await (const ws of styled) {
    for await (const row of ws) {
      if (row.number === 3) assert.deepEqual(row.getCell(2).value, new Date(Date.UTC(2024, 0, 3)));
      if (row.number === 10) assert.equal(row.getCell(2).numFmt, "yyyy-mm-dd");
      if (row.number === 7) assert.deepEqual(row.getCell(5).value, { formula: "B7+1", result: 45299 });
    }
    break;
  }
});

test("streaming reader: events, inputs, and options it does not support", async () => {
  const bytes = await streamFile();
  const dir = mkdtempSync(join(tmpdir(), "sheetcraft-sr-"));
  const file = join(dir, "in.xlsx");
  writeFileSync(file, bytes);
  const order: string[] = [];
  const reader = new ExcelJS.stream.xlsx.WorkbookReader(file);
  reader.on("worksheet", (ws) => {
    order.push(`sheet ${ws.name}`);
    let rows = 0;
    ws.on("row", () => rows++);
    ws.on("finished", () => order.push(`${rows} rows`));
  });
  reader.on("end", () => order.push("end"));
  reader.on("finished", () => order.push("finished"));
  await reader.read();
  assert.deepEqual(order, ["sheet Data", "300 rows", "sheet Second", "1 rows", "end", "finished"]);

  const count = async (input: unknown, options = {}) => {
    let n = 0;
    for await (const ws of new ExcelJS.stream.xlsx.WorkbookReader(input as Uint8Array, options)) for await (const _ of ws) n++;
    return n;
  };
  const stream = new PassThrough();
  stream.end(Buffer.from(bytes));
  assert.equal(await count(stream), 301);
  assert.equal(await count(new Blob([bytes as BlobPart])), 301);
  assert.equal(await count(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)), 301);
  assert.equal(await count(bytes, { worksheets: "ignore" }), 0);
  assert.throws(() => new ExcelJS.stream.xlsx.WorkbookReader(bytes, { sharedStrings: "emit" } as never), /sharedStrings: "emit" is not supported/);
  assert.throws(() => new ExcelJS.stream.xlsx.WorkbookReader(bytes, { hyperlinks: "cache" } as never), /hyperlinks/);

  // a bad file: an "error" event when listened for, else read() rejects
  const bad = new Uint8Array([1, 2, 3]);
  let error: unknown;
  await new ExcelJS.stream.xlsx.WorkbookReader(bad).on("error", (e) => (error = e)).read();
  assert.ok(error instanceof Error);
  await assert.rejects(new ExcelJS.stream.xlsx.WorkbookReader(bad).read());
});

test("streaming reader: a 1904 workbook's dates, and chartsheets left out", { skip: process.env.SHEETCRAFT_PYTHON ? false : "SHEETCRAFT_PYTHON not set" }, async () => {
  const wb = new Workbook();
  wb.sheetcraft.date1904 = true;
  wb.addWorksheet("S").getCell("A1").value = new Date(Date.UTC(2024, 0, 1));
  const values: unknown[] = [];
  for await (const ws of new ExcelJS.stream.xlsx.WorkbookReader(await wb.xlsx.writeBuffer())) for await (const row of ws) values.push(row.getCell(1).value);
  assert.deepEqual(values, [core.dateToSerial(new Date(Date.UTC(2024, 0, 1)), true)]);

  const dir = mkdtempSync(join(tmpdir(), "sheetcraft-sr-"));
  const rich = join(dir, "rich.xlsx");
  const r = spawnSync(process.env.SHEETCRAFT_PYTHON!, ["-I", join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py"), "rich", rich], { encoding: "utf8" });
  assert.equal(r.status, 0, r.stderr);
  const names: string[] = [];
  for await (const ws of new ExcelJS.stream.xlsx.WorkbookReader(rich)) names.push(ws.name);
  assert.deepEqual(names, ["Data", "Other", "Hidden"]);
});

test("row and column styles are the file's row and column formats", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  ws.getColumn(2).numFmt = "0.00";
  ws.getColumn(2).font = { bold: true };
  ws.getRow(3).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDDEEFF" } };
  ws.getRow(5).font = { italic: true };
  ws.getRow(5).font = undefined; // nothing left: no row format
  ws.getCell("A1").value = 1;
  const core0 = ws.sheetcraft;
  assert.deepEqual(core0.column(2), { numFmt: "0.00", style: { font: { bold: true } } });
  assert.equal(core0.rows.has(5), false);

  // A cell written without a style of its own takes its row's and column's when loaded, as in exceljs.
  core0.cell("B1").value = 2; // straight on the core sheet: no style
  core0.cell("B3").value = 3;
  Object.assign(core0.cell("B4"), { value: 4, numFmt: "0%" }); // has its own: keeps it alone
  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  const s = back.getWorksheet("S")!;
  assert.equal(s.getColumn(2).font?.bold, true); // filled in from the default font, as cells' are
  assert.equal(s.getColumn(2).numFmt, "0.00");
  assert.deepEqual(s.getRow(3).fill, { type: "pattern", pattern: "solid", fgColor: { argb: "FFDDEEFF" } });
  assert.deepEqual(s.getCell("B1").font, s.getColumn(2).font);
  assert.equal(s.getCell("B1").numFmt, "0.00");
  // part by part, the row's first (exceljs's _mergeStyle)
  assert.deepEqual(s.getCell("B3").fill, s.getRow(3).fill);
  assert.deepEqual(s.getCell("B3").font, s.getColumn(2).font);
  assert.equal(s.getCell("A1").font, undefined);
  assert.equal(s.getCell("B4").numFmt, "0%");
  assert.equal(s.getCell("B4").font, undefined);
  // New cells take them too; rows moved by spliceRows keep their styles.
  assert.deepEqual(s.getCell("B9").font, s.getColumn(2).font);
  s.spliceRows(2, 0, [], []);
  assert.deepEqual(s.getRow(5).fill, { type: "pattern", pattern: "solid", fgColor: { argb: "FFDDEEFF" } });
  assert.equal(s.getRow(3).fill, undefined);
});

test("spliceColumns: insert, delete and replace columns; widths, keys, headers and references follow", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  const other = wb.addWorksheet("T");
  ws.columns = [
    { header: "A", key: "a", width: 11 },
    { header: "B", key: "b", width: 12 },
    { header: "C", key: "c", width: 13 },
    { header: "D", key: "d", width: 14 },
  ];
  ws.addRow({ a: 1, b: 2, c: 3, d: 4 });
  ws.addRow({ a: 5, b: 6, c: 7, d: 8 });
  ws.getCell("E2").value = { formula: "SUM(A2:D2)", result: 26 };
  other.getCell("A1").value = { formula: "S!D2", result: 8 };
  ws.mergeCells("C3:D3");
  wb.definedNames.add("S!$D$2", "dee");

  ws.spliceColumns(2, 0, ["x", 0], ["y", ""]); // insert two columns before B
  assert.deepEqual(ws.getRow(2).values, [, 1, 0, "", 2, 3, 4, { formula: "SUM(A2:F2)", result: 26 }]);
  assert.deepEqual(ws.getRow(1).values.slice(1, 4), ["A", "x", "y"]);
  assert.deepEqual(ws.getRow(3).values.slice(1, 5), [5, , , 6]);
  assert.equal(other.getCell("A1").formula, "S!F2");
  assert.deepEqual(ws.sheetcraft.merges, ["E3:F3"]);
  assert.deepEqual(wb.definedNames.getRanges("dee").ranges, ["S!$F$2"]);
  assert.deepEqual(ws.columns.slice(0, 6).map((c) => c.width), [11, undefined, undefined, 12, 13, 14]);
  assert.deepEqual(ws.columns.slice(0, 6).map((c) => c.key), ["a", undefined, undefined, "b", "c", "d"]);
  assert.equal(ws.getColumn("d").number, 6);
  
  ws.spliceColumns(2, 2); // delete them again
  assert.deepEqual(ws.getRow(2).values, [, 1, 2, 3, 4, { formula: "SUM(A2:D2)", result: 26 }]);
  assert.deepEqual(ws.columns.slice(0, 4).map((c) => c.width), [11, 12, 13, 14]);
  assert.equal(ws.getColumn("b").number, 2);
  assert.equal(ws.getColumn(2).header, "B");

  ws.spliceColumns(2, 1, ["new1", "n"], ["new2"]); // replace B, insert one more
  assert.deepEqual(ws.getRow(1).values.slice(1, 6), ["A", "new1", "new2", "C", "D"]);
  assert.deepEqual(ws.getRow(2).values.slice(1, 6), [1, "n", , 3, 4]);
  assert.equal(ws.getColumn(2).width, undefined);
  assert.equal(ws.getColumn("c").number, 4);
  ws.spliceColumns(2, 3, ["only"]); // replace one, delete two: the formula's range shrinks
  assert.deepEqual(ws.getRow(1).values.slice(1, 4), ["A", "only", "D"]);
  assert.deepEqual(ws.getRow(2).getCell(4).formula, "SUM(A2:C2)");
  assert.equal(ws.getColumn("d").number, 3);
  ws.spliceColumns(3, 1); // the last deleted column takes its key with it
  assert.equal(ws.getColumn(2).key, undefined);
  assert.equal(ws.getColumn("d").number, 4);
  ws.spliceColumns(3, 0, ["back"]);

  const back = new Workbook();
  await back.xlsx.load(await wb.xlsx.writeBuffer());
  assert.deepEqual(back.getWorksheet("S")!.getRow(1).values.slice(1, 4), ["A", "only", "back"]);
  assert.equal(back.getWorksheet("T")!.getCell("A1").formula, "S!#REF!");
  assert.throws(() => ws.spliceColumns(0, 1), /out of range/);
});
