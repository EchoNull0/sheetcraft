// Sheet settings: tab color, view, margins, page setup, header and footer, page breaks.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookReader, WorkbookWriter, read, write } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-page-"));
const dec = new TextDecoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

async function sheetXml(bytes: Uint8Array): Promise<string> {
  return dec.decode((await readZip(bytes)).get("xl/worksheets/sheet1.xml")!);
}

function full(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet("Page");
  ws.cell("A1").value = "x";
  ws.tabColor = { rgb: "FF3366FF" };
  ws.outlineSummary = { below: false };
  ws.view = { showGridLines: false, zoomScale: 150, rightToLeft: true };
  ws.margins = { left: 0.5, top: 1.25 };
  ws.printOptions = { horizontalCentered: true, gridLines: true };
  ws.pageSetup = { orientation: "landscape", paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
  ws.headerFooter = { oddHeader: "&LReport & more&C&P of &N", oddFooter: "&R&D", evenHeader: "&Ceven", firstFooter: "&Lfirst", differentOddEven: true, differentFirst: true };
  ws.rowBreaks = [20, 10, 20];
  ws.colBreaks = [3];
  return wb;
}

test("settings survive a round trip and land in schema order", async () => {
  const bytes = await write(full());
  const xml = await sheetXml(bytes);
  const order = ["sheetPr", "sheetViews", "sheetData", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks"];
  const at = order.map((n) => xml.indexOf(`<${n}`));
  assert.ok(at.every((n, i) => n >= 0 && (i === 0 || n > at[i - 1])), `order: ${at}`);
  assert.match(xml, /<sheetPr><tabColor rgb="FF3366FF"\/><outlinePr summaryBelow="0"\/><pageSetUpPr fitToPage="1"\/><\/sheetPr>/);
  assert.match(xml, /<sheetView showGridLines="0" rightToLeft="1" zoomScale="150" workbookViewId="0"\/>/);
  assert.match(xml, /<pageMargins left="0.5" right="0.7" top="1.25" bottom="0.75" header="0.3" footer="0.3"\/>/);
  assert.match(xml, /<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"\/>/);
  assert.match(xml, /<headerFooter differentOddEven="1" differentFirst="1"><oddHeader>&amp;LReport &amp; more/);
  assert.match(xml, /<rowBreaks count="2" manualBreakCount="2"><brk id="10" max="16383" man="1"\/><brk id="20"/);
  const back = (await read(bytes)).sheet("Page")!;
  const ws = full().sheet("Page")!;
  assert.deepEqual(back.tabColor, { rgb: "FF3366FF" });
  assert.deepEqual(back.outlineSummary, { below: false });
  assert.deepEqual(back.view, { showGridLines: false, rightToLeft: true, zoomScale: 150 });
  assert.deepEqual(back.margins, { left: 0.5, right: 0.7, top: 1.25, bottom: 0.75, header: 0.3, footer: 0.3 });
  assert.deepEqual(back.printOptions, ws.printOptions);
  assert.deepEqual(back.pageSetup, ws.pageSetup);
  assert.deepEqual(back.headerFooter, ws.headerFooter);
  assert.deepEqual(back.rowBreaks, [10, 20]);
  assert.deepEqual(back.colBreaks, [3]);
  assert.deepEqual(await write(await read(bytes)), bytes);
});

test("a sheet with no settings writes none", async () => {
  const wb = new Workbook();
  wb.addSheet("S").cell("A1").value = 1;
  const xml = await sheetXml(await write(wb));
  for (const n of ["sheetPr", "sheetViews", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks"]) assert.ok(!xml.includes(`<${n}`), n);
});

test("clearing a setting removes it from a file read", async () => {
  const back = await read(await write(full()));
  const ws = back.sheet("Page")!;
  ws.tabColor = undefined;
  ws.view = { zoomScale: 80 };
  ws.margins = undefined;
  ws.headerFooter = undefined;
  ws.pageSetup = { orientation: "portrait" };
  ws.rowBreaks = [];
  const xml = await sheetXml(await write(back));
  assert.ok(!xml.includes("tabColor") && !xml.includes("pageMargins") && !xml.includes("headerFooter") && !xml.includes("rowBreaks"));
  assert.ok(!xml.includes("fitToPage"));
  assert.match(xml, /<sheetView zoomScale="80" workbookViewId="0"\/>/);
  assert.match(xml, /<pageSetup orientation="portrait"\/>/);
  assert.match(xml, /<outlinePr summaryBelow="0"\/>/);
});

test("settings we do not model stay, printer settings go", async () => {
  const files = await readZip(await write(full()));
  let xml = dec.decode(files.get("xl/worksheets/sheet1.xml")!);
  xml = xml
    .replace("<sheetPr>", '<sheetPr codeName="Sheet1" filterMode="1">')
    .replace(/<pageSetup /, '<pageSetup r:id="rId9" usePrinterDefaults="0" ')
    .replace('<sheetView ', '<sheetView colorId="22" topLeftCell="B2" ')
    .replace(/<headerFooter /, '<headerFooter someFutureFlag="1" ');
  files.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml));
  const back = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
  assert.equal(back.sheet("Page")!.view!.topLeftCell, "B2");
  const out = await sheetXml(await write(back));
  assert.match(out, /<sheetPr codeName="Sheet1" filterMode="1">/);
  assert.match(out, /colorId="22"/);
  assert.match(out, /<pageSetup usePrinterDefaults="0" paperSize="9"/);
  assert.ok(!out.includes("rId9"));
  assert.match(out, /<headerFooter someFutureFlag="1"/);
});

test("bad settings are refused when writing", async () => {
  const bad: [(ws: ReturnType<Workbook["addSheet"]>) => void, RegExp][] = [
    [(ws) => (ws.view = { zoomScale: 5 }), /zoomScale must be a whole number from 10 to 400/],
    [(ws) => (ws.view = { zoomScaleSheetLayoutView: 401 }), /zoomScaleSheetLayoutView must be a whole number/],
    [(ws) => (ws.view = { view: "wide" as "normal" }), /view must be one of/],
    [(ws) => (ws.view = { zoom: 100 } as never), /unknown setting zoom/],
    [(ws) => (ws.margins = { left: -1 }), /cannot be negative/],
    [(ws) => (ws.margins = { top: "1" as never }), /top must be a number/],
    [(ws) => (ws.pageSetup = { orientation: "sideways" as "portrait" }), /orientation must be one of/],
    [(ws) => (ws.pageSetup = { scale: 1000 }), /scale must be a whole number/],
    [(ws) => (ws.pageSetup = { fitToPage: 1 as never }), /fitToPage must be true or false/],
    [(ws) => (ws.headerFooter = { oddHeader: "x".repeat(256) }), /longer than Excel's 255/],
    [(ws) => (ws.rowBreaks = [0]), /rowBreaks must hold whole numbers/],
    [(ws) => (ws.colBreaks = [16384]), /colBreaks must hold whole numbers/],
    [(ws) => (ws.tabColor = { rgb: "zz" }), /bad color/],
  ];
  for (const [set, re] of bad) {
    const wb = new Workbook();
    const ws = wb.addSheet("S");
    ws.cell("A1").value = 1;
    set(ws);
    await assert.rejects(write(wb), re);
  }
});

test("streaming: written with the sheet, read by WorkbookReader", async () => {
  const w = new WorkbookWriter();
  const done = new Response(w.readable).arrayBuffer();
  const s = await w.addSheet("Big");
  const ws = full().sheet("Page")!;
  Object.assign(s.sheet, { tabColor: ws.tabColor, view: ws.view, margins: ws.margins, pageSetup: ws.pageSetup, headerFooter: ws.headerFooter, rowBreaks: ws.rowBreaks, colBreaks: ws.colBreaks });
  for (let i = 1; i <= 50; i++) await s.addRow([i]);
  await w.close();
  const bytes = new Uint8Array(await done);
  const back = (await read(bytes)).sheet("Big")!;
  assert.deepEqual(back.pageSetup, ws.pageSetup);
  assert.deepEqual(back.headerFooter, ws.headerFooter);
  assert.deepEqual(back.rowBreaks, [10, 20]);
  const book = await WorkbookReader.open(bytes);
  for await (const _ of book.rows("Big")) void _;
  const sh = book.workbook.sheet("Big")!;
  assert.deepEqual(sh.view, back.view);
  assert.deepEqual(sh.pageSetup, ws.pageSetup);
  assert.deepEqual(sh.tabColor, { rgb: "FF3366FF" });
  assert.deepEqual(sh.colBreaks, [3]);
});

test("openpyxl reads the settings we write", { skip }, async () => {
  const path = join(dir, "ours.xlsx");
  writeFileSync(path, await write(full()));
  const d = JSON.parse(py("page", path)).Page;
  assert.equal(d.tab, "FF3366FF");
  assert.equal(d.summaryBelow, false);
  assert.equal(d.fit, true);
  assert.equal(d.grid, false);
  assert.equal(d.zoom, 150);
  assert.equal(d.rtl, true);
  assert.deepEqual(d.margins, { left: 0.5, right: 0.7, top: 1.25, bottom: 0.75, header: 0.3, footer: 0.3 });
  assert.equal(d.print.horizontalCentered, true);
  assert.equal(d.print.gridLines, true);
  assert.deepEqual([d.setup.orientation, d.setup.paperSize, d.setup.fitToWidth, d.setup.fitToHeight], ["landscape", 9, 1, 0]);
  assert.deepEqual(d.hf.oddHeader, ["Report & more", "&P of &N", null]);
  assert.deepEqual(d.hf.oddFooter, [null, null, "&D"]);
  assert.deepEqual(d.hf.evenHeader, [null, "even", null]);
  assert.deepEqual(d.hf.firstFooter, ["first", null, null]);
  assert.equal(d.hf.differentOddEven, true);
  assert.deepEqual(d.rowBreaks, [10, 20]);
  assert.deepEqual(d.colBreaks, [3]);
});

test("we read the settings openpyxl writes, and write them back unchanged", { skip }, async () => {
  const path = join(dir, "theirs.xlsx");
  py("makepage", path);
  const want = JSON.parse(py("page", path));
  const wb = await read(readFileSync(path));
  const ws = wb.sheet("Page")!;
  assert.deepEqual(ws.tabColor, { rgb: "00FF3366" });
  assert.deepEqual(ws.outlineSummary, { below: false, right: true });
  assert.equal(ws.view!.zoomScale, 150);
  assert.equal(ws.pageSetup!.fitToPage, true);
  assert.equal(ws.margins!.top, 1.25);
  assert.equal(ws.headerFooter!.oddHeader, "&LReport & more&C&P of &N");
  assert.deepEqual(ws.rowBreaks, [10, 20]);
  const again = join(dir, "again.xlsx");
  writeFileSync(again, await write(wb));
  assert.deepEqual(JSON.parse(py("page", again)), want);
});

test("breaks read from a file are sorted, without duplicates or ids out of range", async () => {
  const files = await readZip(await write(full()));
  const xml = dec.decode(files.get("xl/worksheets/sheet1.xml")!).replace(
    /<rowBreaks.*?<\/rowBreaks>/,
    '<rowBreaks count="5"><brk id="30"/><brk id="5"/><brk id="30"/><brk id="0"/><brk id="1048576"/></rowBreaks>',
  );
  files.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(xml));
  const back = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
  assert.deepEqual(back.sheet("Page")!.rowBreaks, [5, 30]);
});
