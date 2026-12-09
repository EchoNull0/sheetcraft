import { test } from "node:test";
import assert from "node:assert/strict";
import { colToName, nameToCol, decodeAddress, encodeAddress } from "../src/address.js";
import { dateToSerial, serialToDate, isDateFormat } from "../src/numfmt.js";
import { escapeText, parseXml, text, unescapeOoxml, kids } from "../src/xml.js";
import { crc32, readZip, writeZip } from "../src/zip.js";
import { Workbook, CellError, read, write } from "../src/index.js";

test("column names", () => {
  for (const [n, s] of [[1, "A"], [26, "Z"], [27, "AA"], [52, "AZ"], [53, "BA"], [702, "ZZ"], [703, "AAA"], [16384, "XFD"]] as const) {
    assert.equal(colToName(n), s);
    assert.equal(nameToCol(s), n);
  }
  for (let i = 1; i <= 16384; i++) assert.equal(nameToCol(colToName(i)), i);
  assert.throws(() => colToName(16385));
  assert.throws(() => nameToCol("XFE"));
  assert.deepEqual(decodeAddress("$B$3"), { row: 3, col: 2 });
  assert.equal(encodeAddress(1048576, 16384), "XFD1048576");
  assert.throws(() => decodeAddress("A0"));
  assert.throws(() => decodeAddress("A1048577"));
});

test("serial dates match Excel, including the 1900 leap-year bug", () => {
  const d = (y: number, m: number, day: number, h = 0) => new Date(Date.UTC(y, m - 1, day, h));
  assert.equal(dateToSerial(d(1900, 1, 1)), 1);
  assert.equal(dateToSerial(d(1900, 2, 28)), 59);
  assert.equal(dateToSerial(d(1900, 3, 1)), 61);
  assert.equal(dateToSerial(d(2024, 1, 1)), 45292);
  assert.equal(dateToSerial(d(2024, 1, 1, 12)), 45292.5);
  assert.equal(dateToSerial(d(1904, 1, 1), true), 0);
  assert.equal(dateToSerial(d(2024, 1, 1), true), 45292 - 1462);
  for (const s of [1, 59, 61, 45292, 45292.25, 2958465]) assert.equal(dateToSerial(serialToDate(s)), s);
  assert.deepEqual(serialToDate(60), d(1900, 2, 28));
});

test("date format detection", () => {
  for (const f of ["yyyy-mm-dd", "m/d/yy h:mm", "[h]:mm:ss", "mmm d", "dd/mm/yyyy;@", "[$-409]d-mmm-yy"]) assert.ok(isDateFormat(f), f);
  for (const f of ["General", "0.00", "#,##0", "0.00E+00", '"Day" 0', "0%", "@", "[Red]0.00", '#,##0 "dms"']) assert.ok(!isDateFormat(f), f);
});

test("xml parse and escaping", () => {
  const x = parseXml(`<?xml version="1.0"?><!-- c --><a:root xmlns:a="u" k='v&amp;"'><b>x &lt; y</b><b><![CDATA[<raw>]]></b><c/></a:root>`);
  assert.equal(x.name, "root");
  assert.equal(x.attrs.k, 'v&"');
  assert.deepEqual(kids(x, "b").map(text), ["x < y", "<raw>"]);
  assert.throws(() => parseXml("<a><b></a>"));
  const tricky = "a\u0001b_x0041_c<&>";
  assert.equal(unescapeOoxml(text(parseXml(`<t>${escapeText(tricky)}</t>`))), tricky);
});

test("zip round trip and crc", async () => {
  assert.equal(crc32(new TextEncoder().encode("123456789")), 0xcbf43926);
  const big = new TextEncoder().encode("hello ".repeat(10000));
  const tiny = new Uint8Array([1, 2, 3]);
  const z = await writeZip([{ name: "a/b.txt", data: big }, { name: "한글.bin", data: tiny }]);
  const m = await readZip(z);
  assert.deepEqual(m.get("a/b.txt"), big);
  assert.deepEqual(m.get("한글.bin"), tiny);
  assert.ok(z.length < big.length / 10, "compressed");
  const bad = z.slice();
  bad[40] ^= 0xff;
  await assert.rejects(readZip(bad));
});

test("workbook round trip", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("데이터 1");
  ws.set("A1", "text");
  ws.set("B1", 1.5);
  ws.set("C1", true);
  ws.set("D1", new Date(Date.UTC(2024, 1, 29, 13, 5, 7, 250)));
  ws.set("E1", new CellError("#N/A"));
  ws.set("F1", 0.125, "0.00%");
  const f = ws.cell("G1");
  f.formula = "B1*2";
  f.value = 3;
  ws.addRow(["x", null, 2]);
  wb.addSheet();
  const back = await read(await write(wb));
  assert.deepEqual(back.sheets.map((s) => s.name), ["데이터 1", "Sheet2"]);
  const b = back.sheet("데이터 1")!;
  assert.equal(b.get("A1"), "text");
  assert.equal(b.get("B1"), 1.5);
  assert.equal(b.get("C1"), true);
  assert.deepEqual(b.get("D1"), new Date(Date.UTC(2024, 1, 29, 13, 5, 7, 250)));
  assert.equal(String(b.get("E1")), "#N/A");
  assert.equal(b.getCell("F1")!.numFmt, "0.00%");
  assert.equal(b.getCell("G1")!.formula, "B1*2");
  assert.equal(b.get("G1"), 3);
  assert.deepEqual(b.toArray()[1], ["x", null, 2, null, null, null, null]);
});

test("same workbook gives identical bytes", async () => {
  const mk = () => {
    const wb = new Workbook();
    wb.addSheet("S").set("A1", "x");
    return write(wb);
  };
  assert.deepEqual(await mk(), await mk());
});

test("input validation", () => {
  const wb = new Workbook();
  assert.throws(() => wb.addSheet("a/b"));
  assert.throws(() => wb.addSheet("x".repeat(32)));
  wb.addSheet("Data");
  assert.throws(() => wb.addSheet("DATA"));
  const ws = wb.sheet("data")!;
  ws.set("A1", NaN);
  return assert.rejects(write(wb));
});

test("row index stays right as cells come and go in any order", async () => {
  const { cellsByRow } = await import("../src/workbook.js");
  const ws = new Workbook().addSheet("S");
  let seed = 7;
  const rnd = (n: number) => ((seed = (seed * 1103515245 + 12345) % 2147483648), seed % n) + 1;
  const brute = () => {
    const m = new Map<number, string[]>();
    for (const c of ws.cells()) m.set(c.row, [...(m.get(c.row) ?? []), c.address]);
    return [...m];
  };
  for (let i = 0; i < 3000; i++) {
    const r = i < 1000 ? Math.ceil(i / 3) + 1 : rnd(400);
    if (i % 7 === 6) ws.deleteCell(ws.cells()[rnd(ws.cells().length) - 1]?.address ?? "A1");
    else ws.cell(r, rnd(12));
    if (i % 5 === 0 || i > 2900) {
      assert.deepEqual([...cellsByRow(ws)].map(([n, cs]) => [n, cs.map((c) => c.address)]), brute(), `after step ${i}`);
      assert.equal(ws.lastRow, Math.max(0, ...ws.cells().map((c) => c.row)));
    }
  }
});
