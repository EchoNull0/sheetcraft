// Named cell styles (cellStyleXfs + cellStyles): our round trip, errors, and openpyxl both ways.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write, type NamedStyle } from "../src/index.js";
import { readZip } from "../src/zip.js";

const unzipText = async (data: Uint8Array, name: string) => new TextDecoder().decode((await readZip(data)).get(name)!);

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-named-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const GOOD: NamedStyle = {
  name: "Good",
  builtinId: 26,
  customBuiltin: true,
  style: { font: { color: { rgb: "FF006100" } }, fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFC6EFCE" } } },
};
const MONEY: NamedStyle = { name: "Money & Co", numFmt: "#,##0.00 \"원\"", style: { font: { bold: true } } };
const HIDDEN: NamedStyle = { name: "Secret", hidden: true, style: { alignment: { horizontal: "center" } } };
const LEVEL: NamedStyle = { name: "RowLevel_2", builtinId: 1, level: 1, style: { font: { italic: true } } };

function build(): Workbook {
  const wb = new Workbook();
  wb.cellStyles.push(GOOD, MONEY, HIDDEN, LEVEL);
  const ws = wb.addSheet("S");
  wb.applyCellStyle(ws.set("A1", "ok"), "good");
  wb.applyCellStyle(ws.set("A2", 1234.5), "Money & Co");
  const a3 = ws.set("A3", "own font on top");
  wb.applyCellStyle(a3, "Good");
  a3.style = { ...a3.style, font: { ...a3.style?.font, size: 20 } };
  wb.applyCellStyle(ws.set("A4", "x"), "Secret");
  wb.applyCellStyle(ws.set("A5", "lvl"), "RowLevel_2");
  ws.set("A6", "plain");
  return wb;
}

test("named styles and cell style names survive our round trip", async () => {
  const data = await write(build());
  const wb = await read(data);
  assert.deepEqual(wb.cellStyles.map((s) => s.name), ["Good", "Money & Co", "Secret", "RowLevel_2"]);
  // Fonts come back filled in from the default font, as cell styles do.
  const full = (ns: NamedStyle): NamedStyle =>
    ns.style?.font ? { ...ns, style: { ...ns.style, font: { name: "Calibri", size: 11, family: 2, scheme: "minor", ...ns.style.font } } } : ns;
  assert.deepEqual(wb.cellStyle("good"), full(GOOD));
  assert.deepEqual(wb.cellStyle("MONEY & CO"), full(MONEY));
  assert.deepEqual(wb.cellStyle("Secret"), full(HIDDEN));
  assert.deepEqual(wb.cellStyle("RowLevel_2"), full(LEVEL));
  const ws = wb.sheet(0)!;
  assert.equal(ws.getCell("A1")!.styleName, "Good");
  assert.deepEqual(ws.getCell("A1")!.style, full(GOOD).style);
  assert.equal(ws.getCell("A2")!.styleName, "Money & Co");
  assert.equal(ws.getCell("A2")!.numFmt, MONEY.numFmt);
  assert.equal(ws.getCell("A3")!.styleName, "Good");
  assert.equal(ws.getCell("A3")!.style!.font!.size, 20);
  assert.equal(ws.getCell("A4")!.styleName, "Secret");
  assert.equal(ws.getCell("A5")!.styleName, "RowLevel_2");
  assert.equal(ws.getCell("A6")!.styleName, undefined);

  const xml = await unzipText(data, "xl/styles.xml");
  assert.match(xml, /<cellStyleXfs count="5">/);
  assert.match(xml, /<cellStyles count="5"><cellStyle name="Normal" xfId="0" builtinId="0"\/><cellStyle name="Good" xfId="1" builtinId="26" customBuiltin="1"\/>/);
  assert.match(xml, /<cellStyle name="Money &amp; Co" xfId="2"\/>/);
  assert.match(xml, /<cellStyle name="Secret" xfId="3" hidden="1"\/>/);
  assert.match(xml, /<cellStyle name="RowLevel_2" xfId="4" builtinId="1" iLevel="1"\/>/);
  // A cell based on Good says so, and that its own formatting wins.
  assert.match(xml, /<xf numFmtId="0" fontId="\d+" fillId="2" borderId="0" xfId="1" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"\/>/);

  // Writing what we read gives the same bytes.
  assert.deepEqual(await write(wb), await write(await read(await write(wb))));
});

test("a style name alone does not change the formatting", async () => {
  const wb = new Workbook();
  wb.cellStyles.push(GOOD);
  const ws = wb.addSheet();
  ws.set("A1", 1).styleName = "gOOD"; // names are case-insensitive
  ws.cell(2, 1).styleName = "Good"; // empty cell with only a style name is kept
  const back = (await read(await write(wb))).sheet(0)!;
  assert.equal(back.getCell("A1")!.styleName, "Good");
  assert.equal(back.getCell("A1")!.style, undefined);
  assert.equal(back.getCell("A2")!.styleName, "Good");
});

test("applyCellStyle Normal clears; unknown names and bad lists are rejected", async () => {
  const wb = new Workbook();
  wb.cellStyles.push(MONEY);
  const ws = wb.addSheet();
  const c = ws.set("A1", 1);
  wb.applyCellStyle(c, "Money & Co");
  assert.equal(c.numFmt, MONEY.numFmt);
  wb.applyCellStyle(c, "NORMAL");
  assert.equal(c.styleName, undefined);
  assert.equal(c.style, undefined);
  assert.equal(c.numFmt, undefined);
  assert.throws(() => wb.applyCellStyle(c, "Nope"), /no cell style named "Nope"/);

  c.styleName = "Normal"; // same as undefined
  await write(wb);
  c.styleName = "Nope";
  await assert.rejects(write(wb), /no cell style named "Nope"/);
  c.styleName = undefined;

  wb.cellStyles.push({ name: "money & CO" });
  await assert.rejects(write(wb), /duplicate cell style name/);
  wb.cellStyles.pop();
  wb.cellStyles.push({ name: "Normal" });
  await assert.rejects(write(wb), /duplicate cell style name/);
  wb.cellStyles.pop();
  wb.cellStyles.push({ name: "" });
  await assert.rejects(write(wb), /bad cell style name/);
  wb.cellStyles.pop();
  wb.cellStyles.push({ name: "X", builtinId: -1 });
  await assert.rejects(write(wb), /bad cell style builtinId/);
});

test("openpyxl reads the named styles we write", { skip }, async () => {
  const file = join(dir, "ours.xlsx");
  writeFileSync(file, await write(build()));
  const dump = JSON.parse(py("dump", file));
  const cells = new Map<string, any>(dump.sheets[0].cells.map((c: any) => [c.ref, c]));
  assert.equal(cells.get("A1").styleName, "Good");
  assert.equal(cells.get("A2").styleName, "Money & Co");
  assert.equal(cells.get("A2").fmt, MONEY.numFmt);
  assert.equal(cells.get("A3").styleName, "Good");
  assert.equal(cells.get("A3").style.font.size, 20);
  assert.equal(cells.get("A6").styleName, undefined);
  const named = new Map<string, any>(dump.namedStyles.map((n: any) => [n.name, n]));
  assert.deepEqual(named.get("Good"), { name: "Good", builtinId: 26, fmt: "General", fill: "FFC6EFCE" });
  assert.deepEqual(named.get("Money & Co"), { name: "Money & Co", fmt: MONEY.numFmt, bold: true });
  assert.equal(named.get("Secret").hidden, true);
});

test("we read the named styles openpyxl writes", { skip }, async () => {
  const spec = {
    namedStyles: [
      { name: "Mine", fmt: "0.0%", style: { font: { bold: true, color: { rgb: "FF0000FF" } } } },
    ],
    sheets: [
      {
        name: "S",
        cells: [
          { ref: "A1", value: 0.5, styleName: "Mine" },
          { ref: "A2", value: "good", styleName: "Good" }, // openpyxl's built-in Good
          { ref: "A3", value: "plain" },
        ],
      },
    ],
  };
  const specFile = join(dir, "spec.json");
  const file = join(dir, "theirs.xlsx");
  writeFileSync(specFile, JSON.stringify(spec));
  py("make", specFile, file);
  const wb = await read(readFileSync(file));
  const ws = wb.sheet("S")!;
  assert.equal(ws.getCell("A1")!.styleName, "Mine");
  assert.equal(ws.getCell("A1")!.numFmt, "0.0%");
  assert.equal(ws.getCell("A1")!.style!.font!.bold, true);
  assert.equal(ws.getCell("A2")!.styleName, "Good");
  assert.equal(ws.getCell("A3")!.styleName, undefined);
  const mine = wb.cellStyle("Mine")!;
  assert.equal(mine.numFmt, "0.0%");
  assert.equal(mine.style!.font!.bold, true);
  assert.equal(mine.style!.font!.color!.rgb, "FF0000FF");
  assert.equal(wb.cellStyle("Good")!.builtinId, 26);
  assert.equal(wb.cellStyle("Good")!.style!.fill!.type, "pattern");

  // And back through openpyxl after our write.
  const again = join(dir, "again.xlsx");
  writeFileSync(again, await write(wb));
  const dump = JSON.parse(py("dump", again));
  const cells = new Map<string, any>(dump.sheets[0].cells.map((c: any) => [c.ref, c]));
  assert.equal(cells.get("A1").styleName, "Mine");
  assert.equal(cells.get("A2").styleName, "Good");
});
