// Lossless round trip: what we do not model survives read → write.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";
import { kids, parseXml } from "../src/xml.js";
import { relsFor } from "../src/carry.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-rt-"));
const dec = new TextDecoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

/** Every relationship points at a part that exists, and every part has a content type. */
async function checkPackage(buf: Uint8Array) {
  const files = await readZip(buf);
  const ct = parseXml(dec.decode(files.get("[Content_Types].xml")!));
  const defaults = new Set(kids(ct, "Default").map((d) => d.attrs.Extension.toLowerCase()));
  const overrides = new Set(kids(ct, "Override").map((o) => o.attrs.PartName.slice(1)));
  for (const o of overrides) assert.ok(files.has(o), `override for missing part ${o}`);
  for (const name of files.keys()) {
    if (name === "[Content_Types].xml") continue;
    const ext = name.slice(name.lastIndexOf(".") + 1).toLowerCase();
    assert.ok(overrides.has(name) || defaults.has(ext), `no content type for ${name}`);
    if (name.endsWith(".rels")) {
      const owner = name.replace(/_rels\/([^/]*)\.rels$/, "$1");
      assert.ok(owner === "" || files.has(owner), `rels for missing part ${owner}`);
      const ids = new Set<string>();
      for (const [id, r] of relsFor(files, owner)) {
        assert.ok(!ids.has(id), `duplicate id ${id} in ${name}`);
        ids.add(id);
        if (!r.external) assert.ok(files.has(r.target), `${name} ${id} → missing ${r.target}`);
      }
    }
  }
  // Every r:id in a worksheet is in its .rels.
  for (const [name, data] of files) {
    if (!/^xl\/(worksheets|chartsheets)\/[^/]+\.xml$/.test(name)) continue;
    const rels = relsFor(files, name);
    for (const m of dec.decode(data).matchAll(/\sr:id="([^"]*)"/g)) assert.ok(rels.has(m[1]), `${name}: r:id ${m[1]} not in its .rels`);
  }
}

test("charts, pictures, tables, conditional formats and print settings survive a round trip", { skip }, async () => {
  const src = join(dir, "rich.xlsx");
  py("rich", src);
  const before = JSON.parse(py("inspect", src));
  const wb = await read(readFileSync(src));
  assert.deepEqual(wb.sheets.map((s) => s.name), ["Data", "Other", "Hidden", "ChartSheet"]);
  assert.equal(wb.sheet("Hidden")!.state, "hidden");
  // Edit a little: values, a new sheet, a note.
  const ws = wb.sheet("Data")!;
  ws.set("B2", 999);
  ws.cell("E1").note = { text: "added by sheetcraft", author: "t" };
  wb.addSheet("New").set("A1", "fresh");
  const out = await write(wb);
  await checkPackage(out);
  const path = join(dir, "rich-out.xlsx");
  writeFileSync(path, out);
  const after = JSON.parse(py("inspect", path));
  assert.deepEqual(after.sheets, [...before.sheets, "New"]);
  assert.equal(after.theme, true);
  assert.deepEqual(after.chartsheets, before.chartsheets);
  for (const name of ["Data", "Other", "Hidden"]) assert.deepEqual(after.worksheets[name], before.worksheets[name], name);
  const dump = JSON.parse(py("dump", path));
  assert.equal(dump.sheets[0].cells.find((c: { ref: string }) => c.ref === "B2").value, 999);

  // Reading our own output and writing again gives the same bytes: nothing drifts.
  const again = await write(await read(out));
  assert.deepEqual(Buffer.from(again), Buffer.from(await write(await read(again))));
});

test("removing a sheet that holds a chart drops its parts and keeps the workbook valid", { skip }, async () => {
  const src = join(dir, "rich2.xlsx");
  py("rich", src);
  const wb = await read(readFileSync(src));
  wb.removeSheet("Data");
  const out = await write(wb);
  await checkPackage(out);
  const files = await readZip(out);
  // The table lived on Data only.
  assert.ok(![...files.keys()].some((k) => k.startsWith("xl/tables/")));
  writeFileSync(join(dir, "rich2-out.xlsx"), out);
  const after = JSON.parse(py("inspect", join(dir, "rich2-out.xlsx")));
  assert.deepEqual(after.sheets, ["Other", "Hidden", "ChartSheet"]);
  assert.equal(after.worksheets.Other.charts.length, 1);
});

test("the default font is read and written", async () => {
  const wb = new Workbook();
  wb.defaultFont = { name: "Arial", size: 10, family: 2 };
  const ws = wb.addSheet("S");
  ws.set("A1", "plain");
  ws.cell("A2").value = "bold";
  ws.cell("A2").style = { font: { bold: true } };
  const back = await read(await write(wb));
  assert.deepEqual(back.defaultFont, { name: "Arial", size: 10, family: 2 });
  // A style's font is filled in from the default.
  assert.equal(back.sheet("S")!.getCell("A2")!.style!.font!.name, "Arial");
  assert.equal(back.sheet("S")!.getCell("A2")!.style!.font!.bold, true);
});

test("hidden sheets", async () => {
  const wb = new Workbook();
  wb.addSheet("A");
  wb.addSheet("B").state = "veryHidden";
  const back = await read(await write(wb));
  assert.equal(back.sheet("A")!.state, undefined);
  assert.equal(back.sheet("B")!.state, "veryHidden");
  back.sheet("A")!.state = "hidden";
  await assert.rejects(write(back), /visible sheet/);
});

test("a sheet view's settings stay while the frozen pane changes", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.freeze = { rows: 1, cols: 0 };
  const first = await read(await write(wb));
  // Unfreezing keeps the view (and drops its frozen pane).
  first.sheet("S")!.freeze = undefined;
  const files = await readZip(await write(first));
  const xml = dec.decode(files.get("xl/worksheets/sheet1.xml")!);
  assert.ok(xml.includes('<sheetViews><sheetView workbookViewId="0"/></sheetViews>'), xml);
  assert.ok(!xml.includes("<pane"));
});

/** Rewrite some parts of a package (rename with `to`, drop with null). */
async function patch(buf: Uint8Array, edits: Record<string, ((s: string) => string) | { to: string; edit?: (s: string) => string } | null>): Promise<Uint8Array> {
  const files = await readZip(buf);
  const out: { name: string; data: Uint8Array }[] = [];
  for (const [name, data] of files) {
    const e = edits[name];
    if (e === null) continue;
    if (e === undefined) out.push({ name, data });
    else if (typeof e === "function") out.push({ name, data: new TextEncoder().encode(e(dec.decode(data))) });
    else out.push({ name: e.to, data: e.edit ? new TextEncoder().encode(e.edit(dec.decode(data))) : data });
  }
  return writeZip(out);
}

test("a kept part whose name we need for something else is renamed", { skip }, async () => {
  const src = join(dir, "rich3.xlsx");
  py("rich", src);
  // Move Data's drawing to xl/comments1.xml, the name we give the notes of sheet 1.
  const moved = await patch(readFileSync(src), {
    "xl/drawings/drawing1.xml": { to: "xl/comments1.xml" },
    "xl/drawings/_rels/drawing1.xml.rels": { to: "xl/_rels/comments1.xml.rels", edit: (s) => s.replace(/Target="\.\.\//g, 'Target="') },
    "[Content_Types].xml": (s) => s.replace("/xl/drawings/drawing1.xml", "/xl/comments1.xml"),
    "xl/worksheets/_rels/sheet1.xml.rels": (s) => s.replace(/Target="[^"]*drawing1\.xml"/, 'Target="/xl/comments1.xml"'),
  });
  const pathIn = join(dir, "rich3-moved.xlsx");
  writeFileSync(pathIn, moved);
  const before = JSON.parse(py("inspect", pathIn));
  assert.equal(before.worksheets.Data.charts.length, 1);
  const wb = await read(moved);
  wb.sheet("Data")!.cell("A1").note = { text: "n" };
  const out = await write(wb);
  await checkPackage(out);
  writeFileSync(join(dir, "rich3-out.xlsx"), out);
  const after = JSON.parse(py("inspect", join(dir, "rich3-out.xlsx")));
  assert.deepEqual(after.worksheets.Data, before.worksheets.Data);
  const files = await readZip(out);
  assert.match(dec.decode(files.get("xl/comments1.xml")!), /<comments /);
});

test("a split (not frozen) pane is kept; the workbook view never points past the last sheet", async () => {
  const wb = new Workbook();
  wb.addSheet("A");
  wb.addSheet("B");
  const split = await patch(await write(wb), {
    "xl/worksheets/sheet1.xml": (s) =>
      s.replace(
        "<sheetData>",
        `<sheetViews><sheetView workbookViewId="0" zoomScale="120"><pane xSplit="2000" ySplit="1000" topLeftCell="C3" activePane="bottomRight"/><selection pane="bottomRight" activeCell="C3" sqref="C3"/></sheetView></sheetViews><sheetData>`,
      ),
    "xl/workbook.xml": (s) => s.replace("<sheets>", `<bookViews><workbookView activeTab="1" firstSheet="1"/></bookViews><sheets>`),
  });
  const back = await read(split);
  back.removeSheet("B");
  const files = await readZip(await write(back));
  const sheet = dec.decode(files.get("xl/worksheets/sheet1.xml")!);
  assert.ok(sheet.includes(`<sheetView zoomScale="120" workbookViewId="0"><pane xSplit="2000" ySplit="1000"`), sheet);
  assert.ok(sheet.includes(`<selection pane="bottomRight"`));
  const book = dec.decode(files.get("xl/workbook.xml")!);
  assert.ok(book.includes("<bookViews><workbookView/></bookViews>"), book);
});

test("modelled parts of kept elements are not written twice", async () => {
  const wb = new Workbook();
  wb.addSheet("A").set("A1", 1);
  const x14 =
    `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
    `<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1">` +
    `<x14:formula1><xm:f>Other!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B1:B5</xm:sqref></x14:dataValidation></x14:dataValidations></ext>` +
    `<ext uri="{KEEP-ME}"><keep/></ext></extLst>`;
  const src = await patch(await write(wb), {
    "xl/worksheets/sheet1.xml": (s) => s.replace("</worksheet>", x14 + "</worksheet>"),
    "xl/workbook.xml": (s) => s.replace("<sheets>", `<workbookPr date1904="1" defaultThemeVersion="164011"/><sheets>`),
  });
  const back = await read(src);
  assert.equal(back.sheet("A")!.validations.length, 1);
  assert.equal(back.date1904, true);
  const out = await write(back);
  const again = await read(out);
  assert.equal(again.sheet("A")!.validations.length, 1);
  const files = await readZip(out);
  const sheet = dec.decode(files.get("xl/worksheets/sheet1.xml")!);
  assert.ok(!sheet.includes("x14:dataValidation"), sheet);
  assert.ok(sheet.includes(`<extLst><ext uri="{KEEP-ME}"><keep/></ext></extLst>`), sheet);
  const book = dec.decode(files.get("xl/workbook.xml")!);
  assert.equal(book.match(/date1904/g)?.length, 1, book);
  assert.ok(book.includes(`defaultThemeVersion="164011"`));
});
