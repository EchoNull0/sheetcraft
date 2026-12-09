// Row and column formats (<col style>, <row s customFormat>): our round trip, errors, row moves, openpyxl both ways.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write, type Style } from "../src/index.js";
import { readZip } from "../src/zip.js";

const unzipText = async (data: Uint8Array, name: string) => new TextDecoder().decode((await readZip(data)).get(name)!);

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-line-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const BOLD: Style = { font: { bold: true } };
const BLUE: Style = { fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFDDEEFF" } } };
const CENTER: Style = { alignment: { horizontal: "center" }, border: { bottom: { style: "thin" } } };

function build(): Workbook {
  const wb = new Workbook();
  wb.cellStyles.push({ name: "Good", builtinId: 26, style: { font: { color: { rgb: "FF006100" } } } });
  const ws = wb.addSheet("S");
  Object.assign(ws.column("B"), { style: BOLD, numFmt: "0.00", width: 12 });
  // C and D alike share one <col>; E differs only in its format.
  for (const c of ["C", "D"]) ws.column(c).style = BLUE;
  ws.column("E").style = CENTER;
  ws.column("F").styleName = "Good";
  ws.row(3).style = BLUE;
  Object.assign(ws.row(4), { numFmt: "yyyy-mm-dd", height: 20 });
  ws.row(6).style = CENTER; // no cells: still written
  ws.set("A3", "own format wins");
  ws.set("B1", 1.5); // no style of its own: shows General, as in Excel's file format
  return wb;
}

test("row and column formats survive our round trip", async () => {
  const data = await write(build());
  const xml = await unzipText(data, "xl/worksheets/sheet1.xml");
  assert.match(xml, /<col min="2" max="2" width="12" style="\d+" customWidth="1"\/>/);
  assert.match(xml, /<col min="3" max="4" width="8.43" style="\d+"\/>/);
  assert.match(xml, /<row r="6" s="\d+" customFormat="1"><\/row>/);
  assert.match(xml, /<c r="B1"><v>1.5<\/v><\/c>/);

  const wb = await read(data);
  const ws = wb.sheet("S")!;
  const font = { name: "Calibri", size: 11, family: 2, scheme: "minor" };
  assert.deepEqual(ws.column("B"), { width: 12, numFmt: "0.00", style: { font: { ...font, bold: true } } });
  assert.deepEqual(ws.column("C"), { style: BLUE });
  assert.deepEqual(ws.column("D"), { style: BLUE });
  assert.deepEqual(ws.column("E"), { style: CENTER });
  assert.deepEqual(ws.column("F"), { styleName: "Good" });
  assert.deepEqual(ws.row(3), { style: BLUE });
  assert.deepEqual(ws.row(4), { height: 20, numFmt: "yyyy-mm-dd" });
  assert.deepEqual(ws.row(6), { style: CENTER });
  assert.equal(ws.cell("A3").style, undefined);
  assert.equal(ws.cell("B1").numFmt, undefined);
  // Read styles are frozen, like cells'.
  assert.ok(Object.isFrozen(ws.column("C").style));
  // Writing what we read gives the same bytes.
  assert.deepEqual(await write(wb), await write(await read(await write(wb))));
});

test("a row or column with an unknown style name fails to write", async () => {
  for (const set of [(wb: Workbook) => (wb.sheets[0].column(1).styleName = "Nope"), (wb: Workbook) => (wb.sheets[0].row(2).styleName = "Nope")]) {
    const wb = new Workbook();
    wb.addSheet("S");
    set(wb);
    await assert.rejects(write(wb), /no cell style named "Nope"/);
  }
  // Normal is no format at all.
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.column(1).styleName = "Normal";
  ws.row(2).styleName = "normal";
  const xml = await unzipText(await write(wb), "xl/worksheets/sheet1.xml");
  assert.doesNotMatch(xml, /<cols>|<row /);
});

test("inserting and deleting rows moves row formats", async () => {
  const wb = build();
  const ws = wb.sheet("S")!;
  ws.insertRows(2, 2);
  assert.deepEqual(ws.row(5), { style: BLUE });
  assert.deepEqual(ws.row(8), { style: CENTER });
  ws.deleteRows(2, 2);
  assert.deepEqual(await write(wb), await write(build()));
});

test("ignores customFormat-less row s and the default xf", async () => {
  const wb = new Workbook();
  wb.addSheet("S").set("A1", 1).style = BOLD; // so xf 1 exists and has a format
  const data = await readZip(await write(wb));
  const path = "xl/worksheets/sheet1.xml";
  const xml = new TextDecoder().decode(data.get(path)!);
  // s without customFormat is not the row's format (Excel ignores it too); a style="0" column has none.
  assert.match(xml, /<c r="A1" s="1">/);
  const edited = xml.replace('<row r="1">', '<row r="2" s="1"><c r="Z2"/></row><row r="1" s="0" customFormat="1">').replace("<sheetData>", '<cols><col min="1" max="3" width="9" style="0"/></cols><sheetData>');
  const { writeZip } = await import("../src/zip.js");
  data.set(path, new TextEncoder().encode(edited));
  const back = await read(await writeZip([...data].map(([name, data]) => ({ name, data }))));
  assert.equal(back.sheets[0].rows.size, 0);
  assert.equal(back.sheets[0].cell("A1").style?.font?.bold, true);
  assert.equal(back.sheets[0].columns.size, 0);
});

const SPEC = {
  S: {
    columns: { B: { numFmt: "0.00", style: { font: { name: "Calibri", size: 11, bold: true, color: { theme: 1 } } } }, C: { style: BLUE }, E: { style: { alignment: { horizontal: "center" } } } },
    rows: { "3": { style: BLUE }, "5": { numFmt: "0%" } },
    cells: { A1: "x" },
  },
};

test("openpyxl reads our row and column formats", { skip }, async () => {
  const p = join(dir, "ours.xlsx");
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.set("A1", "x");
  Object.assign(ws.column("B"), { numFmt: "0.00", style: { font: { bold: true, color: { theme: 1 } } } });
  ws.column("C").style = BLUE;
  ws.column("E").style = { alignment: { horizontal: "center" } };
  ws.row(3).style = BLUE;
  ws.row(5).numFmt = "0%";
  writeFileSync(p, await write(wb));
  const got = JSON.parse(py("linestyles", p));
  assert.deepEqual(got.S.columns, SPEC.S.columns);
  assert.deepEqual(got.S.rows, SPEC.S.rows);
});

test("we read openpyxl's row and column formats, and write them back the same", { skip }, async () => {
  const spec = join(dir, "spec.json"), p = join(dir, "openpyxl.xlsx"), again = join(dir, "again.xlsx");
  writeFileSync(spec, JSON.stringify(SPEC));
  py("makelinestyles", spec, p);
  const want = JSON.parse(py("linestyles", p));
  const wb = await read(new Uint8Array((await import("node:fs")).readFileSync(p)));
  const ws = wb.sheet("S")!;
  assert.equal(ws.column("B").numFmt, "0.00");
  assert.equal(ws.column("B").style?.font?.bold, true);
  assert.deepEqual(ws.column("C").style, BLUE);
  assert.deepEqual(ws.row(3).style, BLUE);
  assert.equal(ws.row(5).numFmt, "0%");
  writeFileSync(again, await write(wb));
  assert.deepEqual(JSON.parse(py("linestyles", again)), want);
});
