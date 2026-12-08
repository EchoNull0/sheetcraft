// Conditional formatting: reading, writing, and openpyxl as a cross-check.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookReader, WorkbookWriter, cfFill, read, write, type ConditionalFormat } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-cf-"));
const dec = new TextDecoder();
const enc = new TextEncoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

/** Plain JSON, so frozen objects and missing keys compare like openpyxl's dump. */
const plain = (v: unknown) => JSON.parse(JSON.stringify(v));

const red = { font: { bold: true, color: { rgb: "FF9C0006" } }, fill: cfFill("FFC7CE") };

/** One format of each kind, with priorities as they will be written. */
function formats(): ConditionalFormat[] {
  return [
    {
      ref: "A1:A10",
      rules: [
        { type: "cellIs", priority: 1, operator: "between", formulas: ["2", "4"], style: { font: { italic: true }, fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFFEB9C" }, bgColor: { rgb: "FFFFEB9C" } } } },
        { type: "dataBar", priority: 5, dataBar: { values: [{ type: "num", value: "1" }, { type: "max" }], color: { rgb: "FF638EC6" }, minLength: 0, maxLength: 100, showValue: false } },
      ],
    },
    {
      ref: "B1:B10",
      rules: [
        { type: "expression", priority: 2, stopIfTrue: true, formulas: ["$B1>$A1*1.5"], style: { border: { bottom: { style: "thin", color: { rgb: "FF0000FF" } } } } },
        { type: "iconSet", priority: 6, iconSet: { iconSet: "3Arrows", reverse: true, values: [{ type: "percent", value: "0" }, { type: "percent", value: "33" }, { type: "percent", value: "67" }] } },
      ],
    },
    {
      ref: "C1:C10",
      rules: [
        { type: "containsText", priority: 3, operator: "containsText", text: "item 1", formulas: ['NOT(ISERROR(SEARCH("item 1",C1)))'], style: red },
        { type: "duplicateValues", priority: 9, style: red },
      ],
    },
    {
      ref: "D1:D10",
      rules: [
        {
          type: "colorScale", priority: 4,
          colorScale: { values: [{ type: "min" }, { type: "percentile", value: "50" }, { type: "max" }], colors: [{ rgb: "FFF8696B" }, { rgb: "FFFFEB84" }, { rgb: "FF63BE7B" }] },
        },
        { type: "aboveAverage", priority: 8, aboveAverage: false, equalAverage: true, stdDev: 1, style: red },
      ],
    },
    { ref: "A1:B10 D1:D3", rules: [{ type: "top10", priority: 7, rank: 3, percent: true, bottom: true, style: { font: { color: { rgb: "FF006100" } }, numFmt: '0.0" up"' } }] },
  ];
}

/** Sort keys so two dumps compare regardless of key order. */
function norm(fmts: unknown): unknown {
  return JSON.parse(JSON.stringify(fmts, (_, x) => (x && typeof x === "object" && !Array.isArray(x) ? Object.fromEntries(Object.entries(x).sort(([a], [b]) => (a < b ? -1 : 1))) : x)));
}

function sheetWithData(wb: Workbook, name = "CF") {
  const ws = wb.addSheet(name);
  for (let r = 1; r <= 10; r++) ws.addRow([r, r * 2, `item ${r}`, r % 3]);
  return ws;
}

test("conditional formats survive our own round trip", async () => {
  const wb = new Workbook();
  const ws = sheetWithData(wb);
  ws.conditionalFormats.push(...formats());
  const back = await read(await write(wb));
  assert.deepEqual(norm(back.sheet("CF")!.conditionalFormats), norm(formats()));
  // Rules sharing a style share one dxf.
  const styles = dec.decode((await readZip(await write(wb))).get("xl/styles.xml")!);
  assert.equal(styles.match(/<dxf>/g)!.length, 4);
});

test("openpyxl reads the conditional formats we write", { skip }, async () => {
  const wb = new Workbook();
  const ws = sheetWithData(wb);
  ws.conditionalFormats.push(...formats());
  const path = join(dir, "ours.xlsx");
  writeFileSync(path, await write(wb));
  assert.deepEqual(norm(JSON.parse(py("cf", path)).CF), norm(formats()));
});

test("we read the conditional formats openpyxl writes, and write them back unchanged", { skip }, async () => {
  const src = join(dir, "openpyxl-cf.xlsx");
  py("makecf", src);
  const theirs = JSON.parse(py("cf", src)).CF;
  const wb = await read(readFileSync(src));
  const ours = wb.sheet("CF")!.conditionalFormats;
  assert.deepEqual(norm(plain(ours)), norm(theirs));
  assert.deepEqual(norm(theirs), norm(formats()));
  const out = join(dir, "openpyxl-cf-out.xlsx");
  writeFileSync(out, await write(wb));
  assert.deepEqual(JSON.parse(py("cf", out)).CF, theirs);
});

test("rules without a priority are numbered after the given ones; missing formulas are filled in", async () => {
  const wb = new Workbook();
  const ws = sheetWithData(wb);
  ws.conditionalFormats.push(
    { ref: "C2:C10", rules: [{ type: "beginsWith", text: 'say "hi"', style: red }, { type: "containsBlanks", style: red }] },
    { ref: "A1:A10", rules: [{ type: "cellIs", operator: "equal", formulas: ["=3"], priority: 4, style: red }, { type: "containsErrors", style: red }] },
    { ref: "D1:D10", rules: [{ type: "notContainsText", text: "x", style: red }, { type: "top10", style: red }] },
  );
  const back = (await read(await write(wb))).sheet("CF")!.conditionalFormats;
  const rules = back.flatMap((f) => f.rules);
  assert.deepEqual(rules.map((r) => r.priority), [5, 6, 4, 7, 8, 9]);
  assert.deepEqual(rules[0].formulas, ['LEFT(C2,LEN("say ""hi"""))="say ""hi"""']);
  assert.equal(rules[0].operator, "beginsWith");
  assert.deepEqual(rules[1].formulas, ["LEN(TRIM(C2))=0"]);
  assert.deepEqual(rules[2].formulas, ["3"]);
  assert.deepEqual(rules[3].formulas, ["ISERROR(A1)"]);
  assert.equal(rules[4].operator, "notContains");
  assert.deepEqual(rules[4].formulas, ['ISERROR(SEARCH("x",D1))']);
  assert.equal(rules[5].rank, 10);
});

test("bad conditional formats are refused when writing", async () => {
  const bad: [ConditionalFormat, RegExp][] = [
    [{ ref: "A1", rules: [{ type: "cellIs", formulas: ["1"] }] }, /needs an operator/],
    [{ ref: "A1", rules: [{ type: "cellIs", operator: "between", formulas: ["1"] }] }, /needs 2 formulas/],
    [{ ref: "A1", rules: [{ type: "expression" }] }, /needs 1 formula/],
    [{ ref: "A1:", rules: [{ type: "duplicateValues" }] }, /bad conditional format range/],
    [{ ref: "A1", rules: [] }, /at least one rule/],
    [{ ref: "A1", rules: [{ type: "colorScale", colorScale: { values: [{ type: "min" }, { type: "max" }], colors: [{ rgb: "FF000000" }] } }] }, /color scale/],
    [{ ref: "A1", rules: [{ type: "colorScale", colorScale: { values: [{ type: "min" }, { type: "num" }], colors: [{ rgb: "FF000000" }, { rgb: "FF000000" }] } }] }, /needs a value/],
    [{ ref: "A1", rules: [{ type: "dataBar", dataBar: { values: [{ type: "min" }, { type: "max" }], color: { rgb: "FF000000" }, maxLength: 120 } }] }, /0-100/],
    [{ ref: "A1", rules: [{ type: "containsText" }] }, /needs text/],
    [{ ref: "A1", rules: [{ type: "timePeriod", timePeriod: "someday" as never, formulas: ["1"] }] }, /timePeriod/],
    [{ ref: "A1", rules: [{ type: "nope" as never }] }, /unknown rule type/],
    [{ ref: "A1", rules: [{ type: "duplicateValues", priority: 0 }] }, /bad priority/],
  ];
  for (const [f, re] of bad) {
    const wb = new Workbook();
    wb.addSheet("S").conditionalFormats.push(f);
    await assert.rejects(write(wb), re, JSON.stringify(f));
  }
});

test("dxfs of a file keep their places; new styles are added after them", { skip }, async () => {
  const src = join(dir, "openpyxl-cf2.xlsx");
  py("makecf", src);
  const wb = await read(readFileSync(src));
  const once = await write(wb);
  // The dxf's number format id is renumbered with the cell formats, so the two lists agree.
  const st = dec.decode((await readZip(once)).get("xl/styles.xml")!);
  const id = st.match(/<dxf><font>.*?<\/font><numFmt numFmtId="(\d+)" formatCode="0.0&quot; up&quot;"\/>/)![1];
  assert.ok(st.includes(`<numFmt numFmtId="${id}" formatCode="0.0&quot; up&quot;"/></numFmts>`) || st.includes(`<numFmt numFmtId="${id}" formatCode="0.0&quot; up&quot;"/><numFmt`), st);
  assert.ok(!new RegExp(`<numFmt numFmtId="${id}" formatCode="0.000"`).test(st));
  assert.deepEqual(Buffer.from(once), Buffer.from(await write(await read(once))));
  const ws = wb.sheet("CF")!;
  ws.conditionalFormats[0].rules[0].style = { font: { bold: false, strike: true } };
  const styles = dec.decode((await readZip(await write(wb))).get("xl/styles.xml")!);
  const dxfs = styles.match(/<dxf>.*?<\/dxf>/g)!;
  assert.equal(dxfs.length, 5);
  assert.equal(dxfs[4], `<dxf><font><b val="0"/><strike/></font></dxf>`);
  const back = await read(await write(wb));
  assert.deepEqual(back.sheet("CF")!.conditionalFormats[0].rules[0].style, { font: { bold: false, strike: true } });
});

test("a dxf number format gets an id that does not clash with cell formats", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.set("A1", 1, "0.000");
  ws.conditionalFormats.push({ ref: "A1", rules: [{ type: "expression", formulas: ["TRUE"], style: { numFmt: '0.0" kg"' } }, { type: "expression", formulas: ["TRUE"], style: { numFmt: "0.00%" } }] });
  const files = await readZip(await write(wb));
  const styles = dec.decode(files.get("xl/styles.xml")!);
  // The dxf's custom format is listed in numFmts under the same id; a built-in one keeps its id.
  assert.match(styles, /<numFmts count="2"><numFmt numFmtId="164" formatCode="0.0&quot; kg&quot;"\/><numFmt numFmtId="165" formatCode="0.000"\/><\/numFmts>/);
  assert.match(styles, /<xf numFmtId="165" [^>]*\/><\/cellXfs>/);
  assert.match(styles, /<dxf><numFmt numFmtId="164" formatCode="0.0&quot; kg&quot;"\/><\/dxf><dxf><numFmt numFmtId="10" formatCode="0.00%"\/><\/dxf>/);
  const back = await read(await write(wb));
  assert.deepEqual(back.sheet("S")!.conditionalFormats[0].rules.map((r) => r.style?.numFmt), ['0.0" kg"', "0.00%"]);
});

test("a rule's extension list (Excel 2010 data bars) is kept", async () => {
  const wb = new Workbook();
  const ws = sheetWithData(wb, "S");
  ws.conditionalFormats.push({ ref: "A1:A10", rules: [{ type: "dataBar", dataBar: { values: [{ type: "min" }, { type: "max" }], color: { rgb: "FF638EC6" } } }] });
  const files = await readZip(await write(wb));
  const ext =
    `<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">` +
    `<x14:id>{00000000-0000-0000-0000-000000000001}</x14:id></ext></extLst>`;
  const sheet = dec.decode(files.get("xl/worksheets/sheet1.xml")!).replace("</dataBar>", `</dataBar>${ext}`);
  files.set("xl/worksheets/sheet1.xml", enc.encode(sheet));
  const patched = await writeZip([...files].map(([name, data]) => ({ name, data })));
  const back = await read(patched);
  back.sheet("S")!.set("A1", 100);
  const again = dec.decode((await readZip(await write(back))).get("xl/worksheets/sheet1.xml")!);
  assert.ok(again.includes(`</dataBar>${ext}</cfRule>`), again);
});

test("streaming: written with the sheet and read back by WorkbookReader", async () => {
  const w = new WorkbookWriter();
  const bytes = new Response(w.readable).arrayBuffer();
  const s = await w.addSheet("CF");
  for (let r = 1; r <= 10; r++) await s.addRow([r, r * 2, `item ${r}`, r % 3]);
  s.sheet.conditionalFormats.push(...formats());
  await w.close();
  const book = await WorkbookReader.open(new Uint8Array(await bytes));
  for await (const _ of book.rows("CF"));
  assert.deepEqual(norm(book.workbook.sheet("CF")!.conditionalFormats), norm(formats()));
});

test("icon thresholds with gte=false, pivot formats and other flags are kept", async () => {
  const wb = new Workbook();
  const ws = sheetWithData(wb);
  const fmts: ConditionalFormat[] = [
    { ref: "A1:A10", pivot: true, rules: [{ type: "iconSet", priority: 1, iconSet: { iconSet: "4Rating", showValue: false, percent: false, values: [{ type: "num", value: "0" }, { type: "num", value: "3", gte: false }, { type: "formula", value: "$B$1" }, { type: "percentile", value: "90" }] } }] },
    { ref: "B1:B10", rules: [{ type: "timePeriod", priority: 2, timePeriod: "last7Days", formulas: ["AND(TODAY()-FLOOR(B1,1)<=6,FLOOR(B1,1)<=TODAY())"], style: { fill: { type: "gradient", gradient: "linear", degree: 90, stops: [{ position: 0, color: { rgb: "FFFFFFFF" } }, { position: 1, color: { theme: 4 } }] } } }] },
    { ref: "C1:C10", rules: [{ type: "uniqueValues", priority: 3, stopIfTrue: true, style: { alignment: { horizontal: "center" }, protection: { hidden: true }, border: { diagonal: { style: "dashed" }, diagonalUp: true } } }] },
  ];
  ws.conditionalFormats.push(...fmts);
  const back = await read(await write(wb));
  assert.deepEqual(norm(back.sheet("CF")!.conditionalFormats), norm(fmts));
});
