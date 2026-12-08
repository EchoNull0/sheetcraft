// Rich text in cells (runs in shared and inline strings): our round trip, the Cell API, and openpyxl both ways.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write, type TextRun } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

const unzipText = async (data: Uint8Array, name: string) => new TextDecoder().decode((await readZip(data)).get(name)!);

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-rich-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const FULL = { name: "Calibri", size: 11, family: 2, scheme: "minor" } as const;

const MIXED: TextRun[] = [
  { text: "Total: " },
  { text: "42", font: { bold: true, color: { rgb: "FFFF0000" } } },
  { text: " (est.) ", font: { italic: true, underline: "double" } },
  { text: "x", font: { vertAlign: "superscript", size: 8 } },
];

test("rich text survives our round trip, with fonts filled in from the cell's", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A1").richText = MIXED;
  const b1 = ws.cell("B1");
  b1.style = { font: { name: "Arial", size: 14 } };
  b1.richText = [{ text: "big " }, { text: "and bold", font: { bold: true } }];
  ws.cell("C1").richText = [{ text: "<&> _x0041_ \u0001" , font: { strike: true } }, { text: "\n" }];
  ws.cell("A2").richText = MIXED; // shared with A1
  ws.set("A3", "Total: 42 (est.) x"); // same text, plain: its own item
  ws.cell("A4").richText = MIXED.map((r) => ({ text: r.text })); // same text, no fonts: its own item
  const data = await write(wb);

  const sst = await unzipText(data, "xl/sharedStrings.xml");
  assert.match(sst, /count="6" uniqueCount="5"/);
  assert.match(sst, /<r><t xml:space="preserve">Total: <\/t><\/r>/);
  assert.match(sst, /<rPr><b\/><sz val="11"\/><color rgb="FFFF0000"\/><rFont val="Calibri"\/><family val="2"\/><scheme val="minor"\/><\/rPr><t>42<\/t>/);
  assert.match(sst, /<rPr><b\/><sz val="14"\/><rFont val="Arial"\/>/);

  const back = (await read(data)).sheet("S")!;
  assert.equal(back.get("A1"), "Total: 42 (est.) x");
  assert.deepEqual(back.getCell("A1")!.richText, MIXED.map((r) => (r.font ? { ...r, font: { ...FULL, ...r.font } } : r)));
  assert.deepEqual(back.getCell("A2")!.richText, back.getCell("A1")!.richText);
  assert.equal(back.getCell("A3")!.richText, undefined);
  assert.deepEqual(back.getCell("A4")!.richText, MIXED.map((r) => ({ text: r.text })));
  assert.deepEqual(back.getCell("B1")!.richText, [
    { text: "big " },
    { text: "and bold", font: { ...FULL, name: "Arial", size: 14, bold: true } },
  ]);
  assert.equal(back.get("C1"), "<&> _x0041_ \u0001\n");
  assert.equal(back.getCell("C1")!.richText![0].font!.strike, true);
  // Twice through gives the same bytes.
  const again = await write(await read(data));
  assert.deepEqual(await write(await read(again)), again);
});

test("the Cell API keeps value and runs in step", () => {
  const ws = new Workbook().addSheet("S");
  const c = ws.cell("A1");
  const runs: TextRun[] = [{ text: "a", font: { bold: true, color: { rgb: "FF0000FF" } } }, { text: "b" }];
  c.richText = runs;
  assert.equal(c.value, "ab");
  // copied and frozen: later changes to the caller's objects do not leak in
  runs[0].text = "z";
  runs[0].font!.color!.rgb = "FF00FF00";
  assert.equal(c.richText![0].text, "a");
  assert.equal(c.richText![0].font!.color!.rgb, "FF0000FF");
  assert.ok(Object.isFrozen(c.richText) && Object.isFrozen(c.richText![0]) && Object.isFrozen(c.richText![0].font!.color));
  // setting the value drops the formatting
  c.value = "plain";
  assert.equal(c.richText, undefined);
  c.richText = runs;
  c.richText = undefined;
  assert.equal(c.value, "zb"); // clearing the runs keeps the text
  assert.throws(() => (c.richText = [{ text: 1 as unknown as string }]), /text string/);
  ws.set("A2", 5).richText = [{ text: "five" }];
  assert.equal(ws.get("A2"), "five");
});

test("empty runs, formula results and all-empty rich text are written plain", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A1").richText = [{ text: "", font: { bold: true } }, { text: "only" }];
  ws.cell("A2").richText = [{ text: "", font: { bold: true } }];
  const f = ws.cell("A3");
  f.richText = [{ text: "res", font: { bold: true } }];
  f.formula = 'UPPER("res")';
  const data = await write(wb);
  const sst = await unzipText(data, "xl/sharedStrings.xml");
  assert.doesNotMatch(sst, /<t\/>|<t><\/t>.*<rPr>/);
  assert.match(sst, /<si><r><t>only<\/t><\/r><\/si>/);
  assert.match(sst, /<si><t><\/t><\/si>/);
  const sheet = await unzipText(data, "xl/worksheets/sheet1.xml");
  assert.match(sheet, /<c r="A3" t="str"><f>UPPER\("res"\)<\/f><v>res<\/v><\/c>/);
  const back = (await read(data)).sheet("S")!;
  assert.deepEqual(back.getCell("A1")!.richText, [{ text: "only" }]);
  assert.equal(back.getCell("A2")!.richText, undefined);
  assert.equal(back.get("A2"), "");
  assert.equal(back.getCell("A3")!.richText, undefined);
});

test("we read rich inline strings and a plain <t> before the runs", async () => {
  const wb = new Workbook();
  wb.addSheet("S").set("A1", "placeholder");
  const files = await readZip(await write(wb));
  const path = "xl/worksheets/sheet1.xml";
  const xml = new TextDecoder().decode(files.get(path)!).replace(
    /<c r="A1" t="s"><v>0<\/v><\/c>/,
    `<c r="A1" t="inlineStr"><is><t>lead </t><r><rPr><b val="1"/><i val="0"/><rFont val="Arial"/></rPr><t>bold</t></r>` +
      `<rPh sb="0" eb="1"><t>ignored</t></rPh></is></c>`,
  );
  files.set(path, new TextEncoder().encode(xml));
  const back = (await read(await writeZip([...files].map(([name, data]) => ({ name, data }))))).sheet("S")!;
  assert.equal(back.get("A1"), "lead bold");
  assert.deepEqual(back.getCell("A1")!.richText, [{ text: "lead " }, { text: "bold", font: { bold: true, name: "Arial" } }]);
});

test("openpyxl reads the rich text we write", { skip }, async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A1").richText = MIXED;
  ws.cell("B2").richText = [{ text: "한글 ", font: { name: "Malgun Gothic", strike: true } }, { text: "뒤" }];
  ws.set("C1", "plain");
  const file = join(dir, "ours.xlsx");
  writeFileSync(file, await write(wb));
  const got = JSON.parse(py("runs", file));
  const fill = (r: TextRun) => (r.font ? { text: r.text, font: { name: "Calibri", size: 11, ...r.font } } : r);
  assert.deepEqual(got["S!A1"], MIXED.map(fill));
  assert.deepEqual(got["S!B2"], [{ text: "한글 ", font: { name: "Malgun Gothic", size: 11, strike: true } }, { text: "뒤" }]);
  assert.equal(got["S!C1"], "plain");
});

test("we read the rich text openpyxl writes", { skip }, async () => {
  const spec = {
    "S!A1": [
      { text: "plain " },
      { text: "red bold", font: { name: "Calibri", size: 12, bold: true, color: { rgb: "FFFF0000" } } },
      { text: " sub", font: { vertAlign: "subscript" } },
    ],
    "T!C3": [{ text: "one run", font: { italic: true, underline: "single" } }],
  };
  const specFile = join(dir, "spec.json");
  writeFileSync(specFile, JSON.stringify(spec));
  const file = join(dir, "theirs.xlsx");
  py("makeruns", specFile, file);
  const wb = await read(readFileSync(file));
  assert.deepEqual(wb.sheet("S")!.getCell("A1")!.richText, spec["S!A1"]);
  assert.equal(wb.sheet("S")!.get("A1"), "plain red bold sub");
  assert.deepEqual(wb.sheet("T")!.getCell("C3")!.richText, spec["T!C3"]);
});
