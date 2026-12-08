// Tables: building, reading, writing, and openpyxl as a cross-check.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookReader, WorkbookWriter, read, structuredRef, write, type Table } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-table-"));
const dec = new TextDecoder();
const enc = new TextEncoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const plain = (v: unknown) => JSON.parse(JSON.stringify(v));

/** A sheet of orders with a totals row, and a second sheet with a table without a header row. */
function sample(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet("Sales");
  ws.addRow([null, null, null, null]);
  [["pen", 1, 1.5], ["ink", 2, 3], ["pad", 3, 4.5]].forEach(([item, qty, price], i) => {
    const r = i + 2;
    ws.cell(r, 1).value = item;
    ws.cell(r, 2).value = qty;
    ws.cell(r, 3).value = price;
    ws.cell(r, 4).formula = "Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]";
  });
  ws.addTable({
    name: "Orders",
    ref: "A1:D5",
    totalsRow: true,
    comment: "three orders",
    columns: [
      { name: "Item", totalsRowLabel: "Total" },
      { name: "Qty", totalsRowFunction: "sum" },
      { name: "Price", hiddenButton: true },
      { name: "Amount", formula: "Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]", totalsRowFunction: "custom", totalsRowFormula: "SUM(Orders[Amount])" },
    ],
    style: { name: "TableStyleLight9", showFirstColumn: true, showLastColumn: false, showRowStripes: false, showColumnStripes: true },
  });
  const p = wb.addSheet("Plain");
  for (let r = 1; r <= 3; r++) p.addRow([r, r * r]);
  p.addTable({ name: "NoHeader", ref: "A1:B3", headerRow: false, style: null });
  p.set("D1", "Unit Price");
  p.set("E1", "a#b");
  p.set("D2", 1);
  p.set("E2", 2);
  p.addTable({ name: "Odd_names", ref: "D1:E2", autoFilter: false, style: null });
  return wb;
}

const expected = {
  Sales: [
    {
      name: "Orders", ref: "A1:D5", totalsRow: true, comment: "three orders",
      columns: [
        { name: "Item", totalsRowLabel: "Total" },
        { name: "Qty", totalsRowFunction: "sum" },
        { name: "Price", hiddenButton: true },
        { name: "Amount", formula: "Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]", totalsRowFunction: "custom", totalsRowFormula: "SUM(Orders[Amount])" },
      ],
      style: { name: "TableStyleLight9", showFirstColumn: true, showLastColumn: false, showRowStripes: false, showColumnStripes: true },
    },
  ],
  Plain: [
    { name: "NoHeader", ref: "A1:B3", headerRow: false, columns: [{ name: "Column1" }, { name: "Column2" }] },
    { name: "Odd_names", ref: "D1:E2", autoFilter: false, columns: [{ name: "Unit Price" }, { name: "a#b" }] },
  ],
};

/** Tables by sheet, keys sorted, so two shapes compare regardless of key order. */
function byKeys(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(byKeys);
  if (v && typeof v === "object") return Object.fromEntries(Object.entries(v).sort(([a], [b]) => a.localeCompare(b)).map(([k, x]) => [k, byKeys(x)]));
  return v;
}
const tablesOf = (wb: Workbook) => byKeys(plain(Object.fromEntries(wb.sheets.map((ws) => [ws.name, ws.tables]))));

test("addTable fills header and totals cells; tables survive our own round trip", async () => {
  const wb = sample();
  const ws = wb.sheet("Sales")!;
  assert.deepEqual(ws.toArray()[0], ["Item", "Qty", "Price", "Amount"]);
  assert.equal(ws.get("A5"), "Total");
  assert.equal(ws.getCell("B5")!.formula, "SUBTOTAL(109,Orders[Qty])");
  assert.equal(ws.getCell("D5")!.formula, "SUM(Orders[Amount])");
  assert.equal(ws.getCell("C5"), undefined);
  // No header row: names are made up, the cells are left alone.
  assert.equal(wb.sheet("Plain")!.get("A1"), 1);
  assert.deepEqual(tablesOf(wb), byKeys(expected));

  const bytes = await write(wb);
  const back = await read(bytes);
  assert.deepEqual(tablesOf(back), byKeys(expected));
  // From a file read, core.xml is the source's copy: compare a second round trip with the first.
  const once = await write(back);
  assert.deepEqual(await write(await read(once)), once);

  const files = await readZip(bytes);
  const ct = dec.decode(files.get("[Content_Types].xml")!);
  for (const k of [1, 2, 3]) assert.match(ct, new RegExp(`/xl/tables/table${k}\\.xml" ContentType="[^"]*table\\+xml"`));
  const sheet2 = dec.decode(files.get("xl/worksheets/sheet2.xml")!);
  assert.match(sheet2, /<tableParts count="2"><tablePart r:id="rId1"\/><tablePart r:id="rId2"\/><\/tableParts><\/worksheet>$/);
  const t1 = dec.decode(files.get("xl/tables/table1.xml")!);
  assert.match(t1, /<autoFilter ref="A1:D4"><filterColumn colId="0" hiddenButton="0"\/><filterColumn colId="1" hiddenButton="0"\/><filterColumn colId="2" hiddenButton="1"\/><filterColumn colId="3" hiddenButton="0"\/><\/autoFilter>/);
  assert.doesNotMatch(dec.decode(files.get("xl/tables/table3.xml")!), /autoFilter/);
  assert.match(dec.decode(files.get("xl/tables/table2.xml")!), /headerRowCount="0" totalsRowShown="0"/);
});

test("openpyxl reads the tables we write", { skip }, async () => {
  const f = join(dir, "ours.xlsx");
  writeFileSync(f, await write(sample()));
  const got = JSON.parse(py("tables", f));
  assert.equal(got.Sales[0].filterRef, "A1:D4");
  for (const ts of Object.values(got) as Record<string, unknown>[][]) for (const t of ts) delete t.filterRef;
  assert.deepEqual(byKeys(got), byKeys(expected));
  const cells = JSON.parse(py("dump", f));
  assert.ok(JSON.stringify(cells).includes("SUBTOTAL(109,Orders[Qty])"));
});

test("we read the tables openpyxl writes, and write them back unchanged", { skip }, async () => {
  const f = join(dir, "theirs.xlsx");
  py("maketables", f);
  const wb = await read(readFileSync(f));
  assert.deepEqual(tablesOf(wb), byKeys(expected));
  const bytes = await write(wb);
  assert.deepEqual(await write(await read(bytes)), bytes);
  const g = join(dir, "theirs-back.xlsx");
  writeFileSync(g, bytes);
  assert.deepEqual(JSON.parse(py("tables", g)), JSON.parse(py("tables", f)));
});

test("header cells name the columns; renaming one renames the column", async () => {
  const wb = sample();
  wb.sheet("Sales")!.set("C1", "Unit price");
  const back = await read(await write(wb));
  assert.equal(back.sheet("Sales")!.tables[0].columns[2].name, "Unit price");
  // Names from header cells, with Excel's ColumnN for empty ones and numbers as text.
  const w2 = new Workbook();
  const s = w2.addSheet("S");
  s.addRow(["a", null, 2026]);
  s.addRow([1, 2, 3]);
  const t = s.addTable({ name: "T", ref: "A1:C2" });
  assert.deepEqual(t.columns.map((c) => c.name), ["a", "Column2", "2026"]);
  assert.deepEqual(s.toArray()[0], ["a", "Column2", "2026"]);
  // A line break in a name is written as Excel writes it, and read back.
  s.set("B1", "two\nlines");
  const nl = await write(w2);
  assert.match(dec.decode((await readZip(nl)).get("xl/tables/table1.xml")!), /name="two_x000a_lines"/);
  assert.equal((await read(nl)).sheet("S")!.tables[0].columns[1].name, "two\nlines");
  assert.deepEqual(t.style, { name: "TableStyleMedium2", showFirstColumn: false, showLastColumn: false, showRowStripes: true, showColumnStripes: false });
});

test("bad tables are refused", async () => {
  const fails = async (f: (wb: Workbook) => void, re: RegExp) => {
    const wb = sample();
    f(wb);
    await assert.rejects(write(wb), re);
  };
  await fails((wb) => wb.sheet("Plain")!.tables.push({ name: "orders", ref: "H1:H2", columns: [{ name: "x" }], headerRow: false }), /duplicate table name/);
  await fails((wb) => wb.names.push({ name: "Orders", ref: "Sales!$A$1" }), /also a defined name/);
  await fails((wb) => wb.sheet("Plain")!.tables.push({ name: "Over", ref: "B3:C4", columns: [{ name: "x" }, { name: "y" }], headerRow: false }), /overlap/);
  await fails((wb) => wb.sheet("Sales")!.merge("C2:D2"), /overlaps merged cells/);
  await fails((wb) => wb.sheet("Sales")!.set("B1", 7), /Sales!B1: header cell of table Orders must hold the column name as text, not 7/);
  await fails((wb) => wb.sheet("Sales")!.deleteCell("B1"), /Sales!B1: header cell/);
  await fails((wb) => wb.sheet("Sales")!.set("B1", "item"), /duplicate column name "item"/);
  await fails((wb) => (wb.sheet("Sales")!.tables[0].ref = "A1:E5"), /5 columns in A1:E5, 4 in columns/);
  await fails((wb) => (wb.sheet("Sales")!.tables[0].ref = "A1:D2"), /leaves no data row/);
  await fails((wb) => (wb.sheet("Sales")!.tables[0].name = "A1"), /bad table name/);
  await fails((wb) => (wb.sheet("Sales")!.tables[0].name = "R1C1"), /bad table name/);
  await fails((wb) => delete wb.sheet("Sales")!.tables[0].columns[3].totalsRowFormula, /custom totals for "Amount" need totalsRowFormula/);
  await fails((wb) => (wb.sheet("Sales")!.tables[0].columns[1].totalsRowFunction = "median" as never), /bad totals function/);
  // addTable checks before it touches a cell.
  const wb = sample();
  const ws = wb.sheet("Sales")!;
  assert.throws(() => ws.addTable({ name: "X", ref: "C1:F3", columns: ["a", "b", "c", "d"] }), /overlap/);
  assert.throws(() => ws.addTable({ name: "orders", ref: "H1:H3" }), /duplicate table name/);
  assert.throws(() => ws.addTable({ name: "Y", ref: "H1:I3", columns: ["a"] }), /2 columns in H1:I3, 1 given/);
  assert.throws(() => ws.addTable({ name: "Z", ref: "H1:I2", columns: ["a", "A"] }), /duplicate column name/);
  assert.equal(ws.getCell("H1"), undefined);
  assert.equal(ws.get("F1"), null);
  assert.ok(ws.removeTable("ORDERS"));
  assert.equal(ws.tables.length, 0);
  assert.equal(ws.removeTable("Orders"), false);
});

test("structured references escape special characters", () => {
  assert.equal(structuredRef("T", "Qty"), "T[Qty]");
  assert.equal(structuredRef("T", "Unit Price"), "T[Unit Price]");
  assert.equal(structuredRef("T", "a#b"), "T[[a'#b]]");
  assert.equal(structuredRef("T", "[x]'s"), "T[['[x']''s]]");
  assert.equal(structuredRef("T", "a-b"), "T[[a-b]]");
  const wb = new Workbook();
  const ws = wb.addSheet();
  ws.addRow(["a", "b", "c", "d", "e", "f", "g", "h"]);
  const fns = ["sum", "min", "max", "average", "count", "countNums", "stdDev", "var"] as const;
  ws.addTable({ name: "F", ref: "A1:H3", totalsRow: true, columns: fns.map((f, i) => ({ name: "abcdefgh"[i], totalsRowFunction: f })) });
  assert.deepEqual(
    ws.cells().filter((c) => c.row === 3).map((c) => c.formula),
    ["SUBTOTAL(109,F[a])", "SUBTOTAL(105,F[b])", "SUBTOTAL(104,F[c])", "SUBTOTAL(101,F[d])", "SUBTOTAL(103,F[e])", "SUBTOTAL(102,F[f])", "SUBTOTAL(107,F[g])", "SUBTOTAL(110,F[h])"],
  );
});

/** Swap a part of a package for other XML. */
async function patch(bytes: Uint8Array, name: string, f: (xml: string) => string): Promise<Uint8Array> {
  const files = await readZip(bytes);
  return writeZip([...files].map(([n, d]) => ({ name: n, data: n === name ? enc.encode(f(dec.decode(d))) : d })));
}

test("what we do not model is kept: filters, sorting, area styles, extensions", async () => {
  const wb = new Workbook();
  wb.addSheet("S").addTable({ name: "T", ref: "A1:B4", columns: ["k", "v"] });
  for (let r = 2; r <= 4; r++) wb.sheet("S")!.cell(r, 1).value = r;
  const XR3 = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3";
  const src = await patch(await write(wb), "xl/tables/table1.xml", (x) =>
    x
      .replace("<table ", `<table xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr3" xmlns:xr3="${XR3}" headerRowDxfId="0" insertRow="1" `)
      .replace('<autoFilter ref="A1:B4"/>', '<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="2"/></filters></filterColumn></autoFilter><sortState ref="A2:B4"><sortCondition ref="A2:A4" descending="1"/></sortState>')
      .replace('<tableColumn id="1" name="k"/>', '<tableColumn id="1" xr3:uid="{AAAA}" name="k" dataDxfId="0"><extLst><ext uri="{X}"><y/></ext></extLst></tableColumn>')
      .replace("</table>", '<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}"><x14:table xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" altText="Kept"/></ext></extLst></table>'),
  );
  const back = await read(src);
  const once = await write(back);
  const t1 = dec.decode((await readZip(once)).get("xl/tables/table1.xml")!);
  for (const s of ['headerRowDxfId="0"', 'insertRow="1"', '<filterColumn colId="0">', '<sortState ref="A2:B4">', 'xr3:uid="{AAAA}"', 'dataDxfId="0"', '<ext uri="{X}"><y/></ext>', 'altText="Kept"', 'mc:Ignorable="xr3"'])
    assert.ok(t1.includes(s), s);
  assert.deepEqual(await write(await read(once)), once);

  // A new range: filter and sort settings point at old positions, so they go; the rest stays.
  const moved = await read(once);
  const t = moved.sheet("S")!.tables[0];
  t.ref = "A1:B3";
  const t2 = dec.decode((await readZip(await write(moved))).get("xl/tables/table1.xml")!);
  assert.match(t2, /<autoFilter ref="A1:B3"\/>/);
  assert.doesNotMatch(t2, /sortState/);
  assert.match(t2, /altText="Kept"/);

  // Hidden filter buttons: set on a kept filter column, added for a new one, gone when cleared.
  const hb = await read(once);
  const ht = hb.sheet("S")!.tables[0];
  assert.equal(ht.columns[0].hiddenButton, undefined);
  ht.columns[0].hiddenButton = true;
  ht.columns[1].hiddenButton = true;
  const t3h = dec.decode((await readZip(await write(hb))).get("xl/tables/table1.xml")!);
  assert.match(t3h, /<autoFilter ref="A1:B4"><filterColumn colId="0" hiddenButton="1"><filters><filter val="2"\/><\/filters><\/filterColumn><filterColumn colId="1" hiddenButton="1"\/><\/autoFilter>/);
  const hb2 = await read(await write(hb));
  assert.deepEqual(hb2.sheet("S")!.tables[0].columns.map((c) => c.hiddenButton), [true, true]);
  for (const c of hb2.sheet("S")!.tables[0].columns) delete c.hiddenButton;
  const t4 = dec.decode((await readZip(await write(hb2))).get("xl/tables/table1.xml")!);
  assert.match(t4, /<autoFilter ref="A1:B4"><filterColumn colId="0"><filters><filter val="2"\/><\/filters><\/filterColumn><\/autoFilter>/);

  // Into another workbook: style ids would point at that workbook's styles, so they go.
  const other = new Workbook();
  const os = other.addSheet("O");
  os.set("A1", "k");
  os.set("B1", "v");
  os.set("A2", 1);
  os.tables.push(back.sheet("S")!.tables[0]);
  const t3 = dec.decode((await readZip(await write(other))).get("xl/tables/table1.xml")!);
  assert.doesNotMatch(t3, /DxfId/);
  assert.match(t3, /insertRow="1"/);
});

test("a table and its parts stay together when sheets are dropped or reordered", async () => {
  const wb = sample();
  wb.removeSheet("Sales");
  const files = await readZip(await write(wb));
  assert.deepEqual([...files.keys()].filter((k) => k.startsWith("xl/tables/")).sort(), ["xl/tables/table1.xml", "xl/tables/table2.xml"]);
  const back = await read(await write(wb));
  assert.deepEqual(back.sheet("Plain")!.tables.map((t: Table) => t.name), ["NoHeader", "Odd_names"]);
});

test("streaming: tables written with the sheet, read back by both readers", async () => {
  const w = new WorkbookWriter();
  const done = new Response(w.readable).arrayBuffer();
  const s = await w.addSheet("Big");
  await s.addRow(["n", "sq"]);
  s.sheet.addTable({ name: "Data", ref: "A1:B2001" });
  for (let i = 1; i <= 2000; i++) await s.addRow([i, i * i]);
  s.sheet.tables[0].totalsRow = true;
  s.sheet.tables[0].ref = "A1:B2002";
  s.sheet.tables[0].columns[1].totalsRowFunction = "sum";
  await s.addRow([null, null]);
  s.sheet.cell(2002, 2).formula = "SUBTOTAL(109,Data[sq])";
  const s2 = await w.addSheet("Small");
  await s2.addRow(["a"]);
  await s2.addRow([1]);
  s2.sheet.addTable({ name: "Data2", ref: "A1:A2" });
  await w.close();
  const bytes = new Uint8Array(await done);
  const wb = await read(bytes);
  assert.deepEqual(plain(wb.sheet("Big")!.tables), [
    { name: "Data", ref: "A1:B2002", columns: [{ name: "n" }, { name: "sq", totalsRowFunction: "sum" }], totalsRow: true, style: { name: "TableStyleMedium2", showFirstColumn: false, showLastColumn: false, showRowStripes: true, showColumnStripes: false } },
  ]);
  assert.equal(wb.sheet("Small")!.tables[0].name, "Data2");
  const book = await WorkbookReader.open(bytes);
  for await (const _ of book.rows("Big"));
  assert.deepEqual(plain(book.workbook.sheet("Big")!.tables), plain(wb.sheet("Big")!.tables));

  // A table name used on an earlier sheet, and a table whose header row went out without it.
  const w2 = new WorkbookWriter();
  new Response(w2.readable).arrayBuffer().catch(() => {});
  const a = await w2.addSheet("A");
  await a.addRow(["x"]);
  await a.addRow([1]);
  a.sheet.addTable({ name: "Same", ref: "A1:A2", columns: ["x"] });
  const b = await w2.addSheet("B");
  await b.addRow(["x"]);
  await b.addRow([1]);
  b.sheet.tables.push({ name: "same", ref: "A1:A2", columns: [{ name: "x" }] });
  await assert.rejects(w2.close(), /duplicate table name/);
});

test("a sheet with a table and kept parts (chart, picture) gets distinct relationship ids", { skip }, async () => {
  const f = join(dir, "rich.xlsx");
  py("rich", f);
  const wb = await read(readFileSync(f));
  assert.deepEqual(plain(wb.sheet("Data")!.tables.map((t) => [t.name, t.ref, t.style?.name])), [["Sales", "A1:C5", "TableStyleMedium9"]]);
  wb.sheet("Data")!.cell("A1").note = { text: "a note too" };
  wb.sheet("Data")!.cell("E2").hyperlink = "https://example.com/";
  const files = await readZip(await write(wb));
  const rels = dec.decode(files.get("xl/worksheets/_rels/sheet1.xml.rels")!);
  const ids = [...rels.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length, rels);
  const typeOf = (id: string) => new RegExp(`Id="${id}" Type="[^"]*/(\\w+)"`).exec(rels)![1];
  const sheet = dec.decode(files.get("xl/worksheets/sheet1.xml")!);
  assert.equal(typeOf(/<tablePart [^>]*r:id="([^"]+)"/.exec(sheet)![1]), "table");
  assert.equal(typeOf(/<drawing [^>]*r:id="([^"]+)"/.exec(sheet)![1]), "drawing");
  assert.equal(typeOf(/<legacyDrawing [^>]*r:id="([^"]+)"/.exec(sheet)![1]), "vmlDrawing");
  assert.equal(typeOf(/<hyperlink [^>]*r:id="([^"]+)"/.exec(sheet)![1]), "hyperlink");
});

test("a query table's part travels with its table", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.addRow(["k"]);
  ws.addRow([1]);
  ws.addTable({ name: "Q", ref: "A1:A2" });
  const files = await readZip(await write(wb));
  const QT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable";
  files.set("xl/tables/_rels/table1.xml.rels", enc.encode(`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="${QT}" Target="../queryTables/queryTable1.xml"/></Relationships>`));
  files.set("xl/queryTables/queryTable1.xml", enc.encode(`<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="q" connectionId="1"/>`));
  const ct = dec.decode(files.get("[Content_Types].xml")!).replace("</Types>", `<Override PartName="/xl/queryTables/queryTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/></Types>`);
  files.set("[Content_Types].xml", enc.encode(ct));
  files.set("xl/tables/table1.xml", enc.encode(dec.decode(files.get("xl/tables/table1.xml")!).replace(' ref=', ' tableType="queryTable" ref=')));
  const src = await writeZip([...files].map(([name, data]) => ({ name, data })));

  const back = await read(src);
  back.sheet("S")!.set("A1", "key");
  const out = await readZip(await write(back));
  assert.match(dec.decode(out.get("xl/tables/_rels/table1.xml.rels")!), /Type="[^"]*queryTable" Target="\.\.\/queryTables\/queryTable1\.xml"/);
  assert.ok(out.has("xl/queryTables/queryTable1.xml"));
  assert.match(dec.decode(out.get("[Content_Types].xml")!), /queryTable1\.xml" ContentType="[^"]*queryTable\+xml"/);
  assert.match(dec.decode(out.get("xl/tables/table1.xml")!), /tableType="queryTable"[^>]*><autoFilter/);
  assert.match(dec.decode(out.get("xl/tables/table1.xml")!), /name="key"/);

  // Elsewhere the link would be broken: the query table settings go too.
  const other = new Workbook();
  const os = other.addSheet("O");
  os.set("A1", "key");
  os.set("A2", 1);
  os.tables.push(back.sheet("S")!.tables[0]);
  const o2 = await readZip(await write(other));
  assert.ok(!o2.has("xl/tables/_rels/table1.xml.rels"));
  assert.doesNotMatch(dec.decode(o2.get("xl/tables/table1.xml")!), /tableType/);
});

