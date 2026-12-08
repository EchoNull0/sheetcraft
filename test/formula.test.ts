// Shared formulas (Excel's fill-down) and array formulas.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookReader, read, write } from "../src/index.js";
import { translateFormula } from "../src/formula.js";
import { readZip, writeZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-formula-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const CASES: [string, number, number][] = [
  ["A1+B2", 1, 1],
  ["$A$1+A$1+$A1", 2, 3],
  ["SUM(A1:B5)", 3, 0],
  ["C5-B4", -2, -1],
  ["SUM(A:A)", 0, 2],
  ["SUM($A:B)", 0, 1],
  ["SUM(1:1)", 2, 0],
  ["SUM($1:2)", 4, 0],
  ["Sheet2!A1*'My Sheet'!B2", 1, 1],
  ["'It''s'!A1+1", 1, 0],
  ['"A1"&A1', 1, 0],
  ['"say ""B2"""&B2', 0, 1],
  ["LOG10(A1)+ATAN2(B1,C1)", 1, 0],
  ['IF(A1>0,TRUE,"x")', 5, 5],
  ["Table1[Qty]*A2", 1, 0],
  ["Table1[[#This Row],[Qty]]+B2", 1, 1],
  ["1.5E3+A1*2.5", 1, 0],
  ["_xlfn.XLOOKUP(A2,B:B,C:C)", 1, 1],
  ["SUM(A1 B1)", 1, 1],
  ["$A1:A$1", 3, 3],
  ["#REF!+A1", 1, 0],
  ["SUM(Sales!$B$2:B2)/COUNT(B$2:B2)", 10, 0],
  ["MyName*A1", 1, 1],
  ["'A1'!B2+A1", 1, 1],
  ["Table1[A1]+A1", 1, 0],
];

test("formulas move as Excel moves them", () => {
  assert.equal(translateFormula("A1+$B$2", 0, 0), "A1+$B$2");
  assert.equal(translateFormula("A1*2", 1, 0), "A2*2");
  assert.equal(translateFormula("SUM($A1:A1)", 4, 2), "SUM($A5:C5)");
  assert.equal(translateFormula("A1#", 1, 1), "B2#");
  assert.equal(translateFormula("XFD1+A1", 0, 1), "#REF!+B1");
  assert.equal(translateFormula("A1:B2", -1, 0), "#REF!");
  assert.equal(translateFormula("$A$1", -5, -5), "$A$1");
  assert.equal(translateFormula("A:A", 0, -1), "#REF!");
  assert.equal(translateFormula("[1]Sheet1!A1", 1, 0), "[1]Sheet1!A2");
  assert.equal(translateFormula("ABC1!A1", 1, 0), "ABC1!A2");
});

test("translation matches openpyxl's Translator", { skip }, () => {
  const theirs = JSON.parse(py("translate", JSON.stringify(CASES)));
  CASES.forEach(([f, r, c], i) => assert.equal(translateFormula(f, r, c), theirs[i], f));
});

/** A file whose B column is one formula filled down, and C5:E5 one filled right, as Excel stores them. */
async function sharedFile(): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  for (let r = 1; r <= 4; r++) ws.set(`A${r}`, r);
  const files = await readZip(await write(wb));
  const path = "xl/worksheets/sheet1.xml";
  const row = (r: number, cells: string) => `<row r="${r}">${cells}</row>`;
  const sheetData =
    "<sheetData>" +
    row(1, `<c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B4" si="0">A1*2+$A$1</f><v>3</v></c>`) +
    row(2, `<c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/><v>5</v></c>`) +
    row(3, `<c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/><v>7</v></c>`) +
    row(4, `<c r="A4"><v>4</v></c><c r="B4"><f t="shared" si="0"/></c>`) +
    row(5, `<c r="C5"><f t="shared" ref="C5:E5" si="1">SUM(A$1:A1)</f><v>1</v></c><c r="D5"><f t="shared" si="1"/><v>0</v></c><c r="E5"><f t="shared" si="1"/><v>0</v></c>`) +
    "</sheetData>";
  const xml = new TextDecoder().decode(files.get(path)!).replace(/<sheetData>.*<\/sheetData>/s, sheetData).replace(/<dimension[^>]*\/>/, "");
  files.set(path, new TextEncoder().encode(xml));
  return writeZip([...files].map(([name, data]) => ({ name, data })));
}

const EXPECTED: Record<string, string> = {
  B1: "A1*2+$A$1", B2: "A2*2+$A$1", B3: "A3*2+$A$1", B4: "A4*2+$A$1",
  C5: "SUM(A$1:A1)", D5: "SUM(B$1:B1)", E5: "SUM(C$1:C1)",
};

test("shared formulas are read into every cell of their block, and written back as plain formulas", async () => {
  const bytes = await sharedFile();
  const ws = (await read(bytes)).sheet("S")!;
  for (const [ref, f] of Object.entries(EXPECTED)) assert.equal(ws.getCell(ref)?.formula, f, ref);
  assert.equal(ws.get("B3"), 7); // the cached result stays
  assert.equal(ws.get("B4"), null);
  const again = (await read(await write(await read(bytes)))).sheet("S")!;
  for (const [ref, f] of Object.entries(EXPECTED)) assert.equal(again.getCell(ref)?.formula, f, ref);

  const book = await WorkbookReader.open(bytes);
  const streamed: Record<string, string> = {};
  for await (const row of book.rows("S")) for (const c of row.cells) if (c.formula) streamed[c.address] = c.formula;
  assert.deepEqual(streamed, EXPECTED);
});

test("openpyxl expands shared formulas the same way, and reads ours", { skip }, async () => {
  const file = join(dir, "shared.xlsx");
  writeFileSync(file, await sharedFile());
  const formulas = (path: string) =>
    Object.fromEntries(JSON.parse(py("dump", path)).sheets[0].cells.filter((c: { formula?: string }) => c.formula).map((c: { ref: string; formula: string }) => [c.ref, c.formula]));
  assert.deepEqual(formulas(file), EXPECTED);
  const ours = join(dir, "shared-ours.xlsx");
  writeFileSync(ours, await write(await read(await sharedFile())));
  assert.deepEqual(formulas(ours), EXPECTED);
});

test("array formulas keep their range", { skip }, async () => {
  const file = join(dir, "array.xlsx");
  py("makearray", file);
  const ws = (await read(new Uint8Array(await (await import("node:fs/promises")).readFile(file)))).sheet("Arr")!;
  assert.equal(ws.getCell("C1")!.formula, "A1:A3*2");
  assert.equal(ws.getCell("C1")!.arrayRange, "C1:C3");
  assert.equal(ws.getCell("E1")!.arrayRange, "E1");
  assert.equal(ws.getCell("A1")!.arrayRange, undefined);

  const ours = join(dir, "array-ours.xlsx");
  const wb = await read(new Uint8Array((await import("node:fs")).readFileSync(file)));
  wb.sheet("Arr")!.cell("G2").formula = "TRANSPOSE(A1:A3)";
  wb.sheet("Arr")!.cell("G2").arrayRange = "G2:I2";
  writeFileSync(ours, await write(wb));
  const cells = JSON.parse(py("dump", ours)).sheets[0].cells;
  const arrays = cells.filter((c: { arrayRange?: string }) => c.arrayRange).map((c: { ref: string; formula: string; arrayRange: string }) => [c.ref, c.formula, c.arrayRange]);
  assert.deepEqual(arrays, [["C1", "A1:A3*2", "C1:C3"], ["E1", "SUM(A1:A3*A1:A3)", "E1"], ["G2", "TRANSPOSE(A1:A3)", "G2:I2"]]);
});

test("array formulas are checked when written", async () => {
  const bad = async (set: (wb: Workbook) => void, msg: RegExp) => {
    const wb = new Workbook();
    set(wb);
    await assert.rejects(write(wb), msg);
  };
  await bad((wb) => {
    const c = wb.addSheet("S").cell("B2");
    c.formula = "A1:A2";
    c.arrayRange = "A1:A2";
  }, /must start at the formula's cell/);
  await bad((wb) => {
    wb.addSheet("S").cell("B2").arrayRange = "B2:B3";
  }, /needs a formula/);
  await bad((wb) => {
    const c = wb.addSheet("S").cell("B2");
    c.formula = "1";
    c.arrayRange = "nope";
  }, /bad arrayRange/);
  const wb = new Workbook();
  const c = wb.addSheet("S").cell("B2");
  c.formula = "A1:A2*2";
  c.arrayRange = "b2:B3";
  const back = (await read(await write(wb))).sheet("S")!.getCell("B2")!;
  assert.equal(back.arrayRange, "B2:B3");
  assert.equal(back.formula, "A1:A2*2");
});
