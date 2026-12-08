// Inserting and deleting rows: cells, formulas and everything that points at cells follow.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { deflateSync } from "node:zlib";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { EMU_PER_PIXEL, Workbook, read, write } from "../src/index.js";
import { shiftFormulaRows } from "../src/formula.js";
import { crc32, readZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-rows-"));
const dec = new TextDecoder();
const enc = new TextEncoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const plain = (v: unknown) => JSON.parse(JSON.stringify(v));

/** A real PNG of the given size and color. */
function png(w: number, h: number, rgb: [number, number, number]): Uint8Array {
  const chunk = (type: string, data: Uint8Array) => {
    const out = new Uint8Array(12 + data.length);
    const v = new DataView(out.buffer);
    v.setUint32(0, data.length);
    out.set(enc.encode(type), 4);
    out.set(data, 8);
    v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
    return out;
  };
  const ihdr = new Uint8Array(13);
  const v = new DataView(ihdr.buffer);
  v.setUint32(0, w);
  v.setUint32(4, h);
  ihdr.set([8, 2, 0, 0, 0], 8);
  const raw = new Uint8Array(h * (1 + 3 * w));
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(rgb, y * (1 + 3 * w) + 1 + 3 * x);
  const parts = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(raw)), chunk("IEND", new Uint8Array())];
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) (out.set(p, at), (at += p.length));
  return out;
}

const RED = png(10, 6, [200, 30, 30]);

const ins = (at: number, count: number) => ({ at, count });
const del = (at: number, count: number) => ({ at, count: -count });

test("formula references follow inserted and deleted rows", () => {
  const cases: [string, string, { at: number; count: number }, string][] = [
    ["A1+A5", "S", ins(3, 2), "A1+A7"],
    ["SUM(A2:A5)", "S", ins(3, 2), "SUM(A2:A7)"],
    ["SUM(A2:A5)", "S", ins(2, 2), "SUM(A4:A7)"],
    ["SUM(A2:A5)", "S", ins(6, 2), "SUM(A2:A5)"],
    ["$A$5+A$5+$A5", "S", ins(1, 1), "$A$6+A$6+$A6"],
    ["SUM(A:A)+SUM($B:C)", "S", ins(1, 5), "SUM(A:A)+SUM($B:C)"],
    ["SUM(3:5)+SUM($4:$4)", "S", ins(4, 2), "SUM(3:7)+SUM($6:$6)"],
    ["Other!A5+A5", "S", ins(1, 1), "Other!A5+A6"],
    ["S!A5+'S'!A5+s!A5", "Other", ins(1, 1), "S!A6+'S'!A6+s!A6"],
    ["A5", "Other", ins(1, 1), "A5"],
    ['"A5"&A5&T("x""A5")', "S", ins(1, 1), '"A5"&A6&T("x""A5")'],
    ["Table1[Qty]*A5+Table1[[#This Row],[A5]]", "S", ins(1, 1), "Table1[Qty]*A6+Table1[[#This Row],[A5]]"],
    ["[1]S!A5+Jan:S!A5+SUM(S:Mar!A5)", "S", ins(1, 1), "[1]S!A5+Jan:S!A5+SUM(S:Mar!A5)"],
    ["'[1]S'!A5+'S1:S3'!A5", "S", ins(1, 1), "'[1]S'!A5+'S1:S3'!A5"],
    ["A1048576+A1:A1048576+A1048575:A1048576", "S", ins(1, 1), "#REF!+A2:A1048576+A1048576:A1048576"],
    ["SUM(A5:A2)", "S", ins(3, 2), "SUM(A7:A2)"],
    ["LOG10(A5)+ATAN2(A5,1)", "S", ins(1, 1), "LOG10(A6)+ATAN2(A6,1)"],
    ["A3+A5", "S", del(3, 2), "#REF!+A3"],
    ["SUM(A2:A5)+SUM(A3:A4)+SUM(A3:A6)+SUM(A1:A3)", "S", del(3, 2), "SUM(A2:A3)+SUM(#REF!)+SUM(A3:A4)+SUM(A1:A2)"],
    ["SUM(3:4)+SUM(2:9)", "S", del(3, 2), "SUM(#REF!)+SUM(2:7)"],
    ["S!A4+Other!A4", "Other", del(4, 1), "S!#REF!+Other!A4"],
    ["A1:A1048576", "S", del(1, 1), "A1:A1048575"],
  ];
  for (const [f, own, s, want] of cases) assert.equal(shiftFormulaRows(f, own, "S", s), want, `${f} ${JSON.stringify(s)}`);
  assert.equal(shiftFormulaRows("시트!A5+'It''s'!A5+시트2!A5", "Other", "시트", ins(5, 1)), "시트!A6+'It''s'!A5+시트2!A5");
  assert.equal(shiftFormulaRows("시트!A5+'It''s'!A5", "Other", "It's", ins(5, 1)), "시트!A5+'It''s'!A6");
});

/** A sheet with something of every kind that points at cells, and a second sheet pointing at it. */
function sample(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet("Data");
  ws.set("A1", "h");
  [1, 2, 3].forEach((v, i) => ws.set(`A${i + 2}`, v));
  ws.cell("A5").formula = "SUM(A2:A4)";
  ws.cell("B5").formula = "A4*2";
  ws.cell("C1").formula = "$A$4";
  ws.cell("A4").hyperlink = "#Data!A4";
  ws.cell("A3").note = { text: "two" };
  ws.row(4).height = 30;
  ws.merge("D1:E2");
  ws.merge("D3:E4");
  ws.merge("F2:F3");
  ws.validations.push({ ref: "A2:A4", type: "whole", operator: "between", formula1: "0", formula2: "$A$4" });
  ws.conditionalFormats.push({ ref: "A2:A4 C3", rules: [{ type: "expression", formulas: ["A2>$A$4"], style: { font: { bold: true } } }] });
  ws.autoFilter = { ref: "A1:C4" };
  ws.set("H1", "x");
  ws.set("I1", "y");
  for (let r = 2; r <= 4; r++) (ws.set(`H${r}`, r), ws.set(`I${r}`, r * 10));
  ws.addTable({ name: "Tb", ref: "H1:I4" });
  ws.addPicture(RED, "J1");
  ws.addPicture(RED, "J3:K4");
  ws.pictures.push({ data: RED, type: "png", anchor: { type: "twoCell", from: { row: 2, col: 13 }, to: { row: 4, col: 14, rowOffset: 9525 } } });
  ws.pictures.push({ data: RED, type: "png", anchor: { type: "absolute", x: 0, y: 0, width: 9525, height: 9525 } });
  const sum = wb.addSheet("Sum");
  sum.cell("A1").formula = "Data!A4+'Data'!A2+SUM(Data!A:A)";
  sum.cell("A2").formula = "A4";
  sum.validations.push({ ref: "B1", type: "list", formula1: "Data!$A$2:$A$4" });
  wb.names.push({ name: "Total", ref: "Data!$A$2:$A$4" }, { name: "Here", ref: "Sum!$A$4", sheet: "Sum" }, { name: "Local", ref: "$A$4", sheet: "Data" });
  return wb;
}

test("inserting rows moves cells and everything that points at them", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.insertRows(3, 2);
  assert.deepEqual(ws.toArray().map((r) => r[0]), ["h", 1, null, null, 2, 3, null]);
  assert.equal(ws.getCell("A7")!.formula, "SUM(A2:A6)");
  assert.equal(ws.getCell("B7")!.formula, "A6*2");
  assert.equal(ws.getCell("C1")!.formula, "$A$6");
  assert.equal(ws.getCell("A6")!.hyperlink, "#Data!A4", "link targets are left as written, as in Excel");
  assert.equal(ws.getCell("A5")!.note!.text, "two");
  assert.equal(ws.getCell("A3"), undefined);
  assert.deepEqual([...ws.rows.keys()], [6]);
  assert.deepEqual(ws.merges, ["D1:E2", "D5:E6", "F2:F5"]);
  assert.equal(ws.validations[0].ref, "A2:A6");
  assert.equal(ws.validations[0].formula2, "$A$6");
  assert.equal(ws.conditionalFormats[0].ref, "A2:A6 C5");
  assert.deepEqual(ws.conditionalFormats[0].rules[0].formulas, ["A2>$A$6"]);
  assert.equal(ws.autoFilter!.ref, "A1:C6");
  assert.equal(ws.tables[0].ref, "H1:I6");
  assert.deepEqual(plain(ws.pictures.map((p) => p.anchor)), [
    { type: "oneCell", from: { row: 1, col: 10 }, width: 10 * EMU_PER_PIXEL, height: 6 * EMU_PER_PIXEL },
    { type: "twoCell", from: { row: 5, col: 10 }, to: { row: 7, col: 12 }, editAs: "oneCell" },
    { type: "twoCell", from: { row: 2, col: 13 }, to: { row: 6, col: 14, rowOffset: 9525 } },
    { type: "absolute", x: 0, y: 0, width: 9525, height: 9525 },
  ]);
  const sum = wb.sheet("Sum")!;
  assert.equal(sum.getCell("A1")!.formula, "Data!A6+'Data'!A2+SUM(Data!A:A)");
  assert.equal(sum.getCell("A2")!.formula, "A4");
  assert.equal(sum.validations[0].formula1, "Data!$A$2:$A$6");
  assert.deepEqual(wb.names.map((n) => n.ref), ["Data!$A$2:$A$6", "Sum!$A$4", "$A$6"]);

  // the file is sound: read back the same, openpyxl opens it
  const bytes = await write(wb);
  const back = await read(bytes);
  assert.deepEqual(back.sheet("Data")!.toArray(), ws.toArray());
  assert.deepEqual(back.sheet("Data")!.merges, ws.merges);
  assert.equal(back.sheet("Data")!.tables[0].ref, "H1:I6");
  if (PY) {
    const path = join(dir, "inserted.xlsx");
    writeFileSync(path, bytes);
    const t = JSON.parse(py("tables", path));
    assert.equal(t.Data[0].ref, "H1:I6");
  }
});

test("deleting the inserted rows gives back the same file", async () => {
  const before = await write(sample());
  for (const [at, n] of [[3, 2], [1, 1], [5, 3], [2, 10], [20, 4]]) {
    const wb = sample();
    wb.sheet("Data")!.insertRows(at, n);
    wb.sheet("Data")!.deleteRows(at, n);
    assert.deepEqual(await write(wb), before, `insert and delete ${n} at ${at}`);
  }
});

test("deleting rows drops what was in them and shrinks ranges", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.deleteRows(3, 2);
  assert.deepEqual(ws.toArray().map((r) => r[0]), ["h", 1, null]);
  assert.equal(ws.getCell("A3")!.formula, "SUM(A2:A2)");
  assert.equal(ws.getCell("B3")!.formula, "#REF!*2");
  assert.equal(ws.getCell("C1")!.formula, "#REF!");
  assert.equal(ws.cells().some((c) => c.note || c.hyperlink), false);
  assert.deepEqual([...ws.rows.keys()], []);
  assert.deepEqual(ws.merges, ["D1:E2"], "a merge left on one cell goes");
  assert.equal(ws.validations[0].ref, "A2");
  assert.equal(ws.validations[0].formula2, "#REF!");
  assert.equal(ws.conditionalFormats[0].ref, "A2", "C3 went with its row");
  assert.equal(ws.autoFilter!.ref, "A1:C2");
  assert.equal(ws.tables[0].ref, "H1:I2");
  assert.deepEqual(plain(ws.pictures.map((p) => p.anchor)).slice(1, 3), [
    { type: "twoCell", from: { row: 3, col: 10 }, to: { row: 5, col: 12 }, editAs: "oneCell" },
    { type: "twoCell", from: { row: 2, col: 13 }, to: { row: 3, col: 14, rowOffset: 0 } },
  ]);
  assert.equal(wb.sheet("Sum")!.getCell("A1")!.formula, "Data!#REF!+'Data'!A2+SUM(Data!A:A)");
  assert.deepEqual(wb.names.map((n) => n.ref), ["Data!$A$2:$A$2", "Sum!$A$4", "#REF!"]);

  // a picture that moves and sizes with cells and lies in deleted rows goes; rules with no cells left go
  ws.removeTable("Tb");
  ws.deleteRows(2, 1);
  assert.equal(ws.validations.length, 0);
  assert.equal(ws.conditionalFormats.length, 0);
  assert.equal(ws.pictures.filter((p) => p.anchor.type === "twoCell" && !p.anchor.editAs).length, 0);
  const back = await read(await write(wb));
  assert.deepEqual(back.sheet("Data")!.toArray(), ws.toArray());
});

test("edits Excel refuses throw and change nothing", async () => {
  const wb = sample();
  const ws = wb.sheet("Data")!;
  ws.cell("K10").formula = "A1:A3*2";
  ws.cell("K10").arrayRange = "K10:K12";
  const before = await write(wb);
  assert.throws(() => ws.deleteRows(1), /header row of table Tb/);
  assert.throws(() => ws.deleteRows(2, 3), /no data rows/);
  assert.throws(() => ws.deleteRows(11), /array formula/);
  assert.throws(() => ws.deleteRows(9, 2), /array formula/);
  assert.throws(() => ws.insertRows(11), /array formula/);
  assert.throws(() => ws.insertRows(1, -1), /whole number/);
  assert.throws(() => ws.deleteRows(0), /out of range/);
  ws.set("A1048576", 1);
  assert.throws(() => ws.insertRows(1), /pushed off the sheet/);
  ws.deleteCell("A1048576");
  assert.deepEqual(await write(wb), before);

  ws.insertRows(10, 3); // above the array: it moves whole
  assert.equal(ws.getCell("K13")!.arrayRange, "K13:K15");
  ws.deleteRows(13, 3); // all of it
  assert.equal(ws.cells().some((c) => c.arrayRange), false);
  ws.deleteRows(1, 4); // the whole table goes with its rows
  assert.equal(ws.tables.length, 0);
});

test("charts and pictures read from a file move with their rows", { skip }, async () => {
  const path = join(dir, "pics.xlsx");
  py("makepics", path);
  const wb = await read(readFileSync(path));
  wb.sheet("Pics")!.insertRows(1, 3);
  const out = join(dir, "pics-moved.xlsx");
  const bytes = await write(wb);
  writeFileSync(out, bytes);
  const p = JSON.parse(py("pics", out));
  const order = ["oneCell", "twoCell", "absolute"];
  const anchors = p.Pics.pictures.map((x: { anchor: { type: string } }) => x.anchor).sort((a: { type: string }, b: { type: string }) => order.indexOf(a.type) - order.indexOf(b.type));
  assert.deepEqual(anchors, [
    { type: "oneCell", from: { row: 5, col: 2, rowOffset: 19050, colOffset: 9525 }, width: 95250, height: 57150 },
    { type: "twoCell", from: { row: 13, col: 3 }, to: { row: 23, col: 6, rowOffset: 25400, colOffset: 12700 }, editAs: "oneCell" },
    { type: "absolute", x: 914400, y: 457200, width: 476250, height: 476250 },
  ]);
  assert.equal(p.Pics.charts, 1);
  const drawing = dec.decode((await readZip(bytes)).get("xl/drawings/drawing1.xml")!);
  const chart = drawing.split(/<\/(?:xdr:)?(?:oneCell|twoCell|absolute)Anchor>/).find((a) => a.includes("graphicFrame"))!;
  assert.deepEqual([...chart.matchAll(/<(?:xdr:)?row>(\d+)</g)].map((m) => Number(m[1])), [1 + 3], "the chart (one-cell anchor at H2) moved");
});

test("range links, absolute pictures and sheets taken out of the workbook", () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A2").hyperlink = "https://example.com/";
  ws.cell("A2").hyperlinkRange = "A2:A4";
  ws.cell("B1").hyperlink = "https://example.com/";
  ws.cell("B1").hyperlinkRange = "B1:B3";
  ws.pictures.push({ data: RED, type: "png", anchor: { type: "twoCell", from: { row: 5, col: 1 }, to: { row: 8, col: 2 }, editAs: "absolute" } });
  ws.insertRows(3, 2);
  assert.equal(ws.getCell("A2")!.hyperlinkRange, "A2:A6");
  assert.equal(ws.getCell("B1")!.hyperlinkRange, "B1:B5");
  assert.deepEqual(plain(ws.pictures[0].anchor.type === "twoCell" && ws.pictures[0].anchor.from), { row: 5, col: 1 }, "absolute pictures stay");
  ws.deleteRows(2, 4);
  assert.equal(ws.getCell("B1")!.hyperlinkRange, undefined, "a link left on one cell is an ordinary link");
  assert.equal(ws.getCell("B1")!.hyperlink, "https://example.com/");

  // a sheet removed from its workbook still fixes its own formulas
  const other = wb.addSheet("T");
  other.set("A1", 1);
  other.cell("A3").formula = "A1*2";
  wb.removeSheet("T");
  other.insertRows(1);
  assert.equal(other.getCell("A4")!.formula, "A2*2");
});
