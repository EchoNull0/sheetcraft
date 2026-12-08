// Streaming reader: same cells as read(), any chunking of the XML, reads only what it needs.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync, openAsBlob } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookReader, WorkbookWriter, CellError, read, write, type Cell, type ByteSource, type RowData } from "../src/index.js";
import { parseXml, XmlParser, type XmlElement } from "../src/xml.js";
import { readCentral, bytesSource, writeZip, readZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-readstream-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ...args], { encoding: "utf8", maxBuffer: 1 << 28 });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

/** What a cell holds, as plain data; links are compared separately. */
function plain(c: Cell) {
  const v = c.value;
  return JSON.parse(JSON.stringify({
    at: c.address,
    value: v instanceof Date ? `date:${v.toISOString()}` : v instanceof CellError ? `err:${v.code}` : v,
    formula: c.formula, numFmt: c.numFmt, style: c.style, styleName: c.styleName, richText: c.richText, note: c.note,
  }));
}

const links = (cells: Cell[]) =>
  cells.filter((c) => c.hyperlink !== undefined).map((c) => ({ at: c.address, link: c.hyperlink, tip: c.hyperlinkTooltip, range: c.hyperlinkRange }));

async function collect(book: WorkbookReader, sheet: string | number): Promise<RowData[]> {
  const out: RowData[] = [];
  for await (const r of book.rows(sheet)) out.push(r);
  return out;
}

/** Streaming gives what read() gives: the same cells row by row, then the same sheet settings. */
async function sameAsRead(bytes: Uint8Array, open: () => Promise<WorkbookReader> = () => WorkbookReader.open(bytes)) {
  const whole = await read(bytes);
  const book = await open();
  assert.deepEqual(book.sheetNames, whole.sheets.map((s) => s.name));
  assert.equal(book.workbook.date1904, whole.date1904);
  assert.deepEqual(book.workbook.names, whole.names);
  assert.deepEqual(book.workbook.cellStyles, whole.cellStyles);
  assert.deepEqual(book.workbook.defaultFont, whole.defaultFont);
  for (const ws of whole.sheets) {
    const rows = await collect(book, ws.name);
    // Rows come out in order, once each.
    for (let i = 1; i < rows.length; i++) assert.ok(rows[i].number > rows[i - 1].number, `${ws.name}: row order`);
    const got = rows.flatMap((r) => r.cells.map((c) => {
      assert.equal(c.row, r.number);
      return plain(c);
    }));
    // read() also makes cells just to carry a link; those have nothing else in them.
    const want = ws.cells().filter((c) => !(c.hyperlink !== undefined && plain(c).value === null && Object.keys(plain(c)).length === 2)).map(plain);
    assert.deepEqual(got, want, ws.name);
    for (const r of rows) {
      assert.deepEqual(r.info, ws.rows.get(r.number), `${ws.name} row ${r.number} info`);
      assert.deepEqual(r.values, r.cells.reduce<unknown[]>((a, c) => {
        while (a.length < c.col - 1) a.push(null);
        a[c.col - 1] = c.value;
        return a;
      }, []));
    }
    for (const [n, info] of ws.rows) if (Object.keys(info).length) assert.deepEqual(rows.find((r) => r.number === n)?.info, info, `row ${n} info`);
    const after = book.workbook.sheet(ws.name)!;
    assert.equal(after.state, ws.state);
    assert.deepEqual(after.merges, ws.merges);
    assert.deepEqual(after.validations, ws.validations);
    assert.deepEqual(after.freeze, ws.freeze);
    assert.deepEqual([...after.columns], [...ws.columns]);
    assert.deepEqual(links(after.cells()), links(ws.cells()));
  }
  return book;
}

function sample(): Workbook {
  const wb = new Workbook();
  wb.cellStyles.push({ name: "Total", style: { font: { bold: true } }, numFmt: "#,##0" });
  wb.defaultFont = { name: "Arial", size: 10 };
  const ws = wb.addSheet("Data");
  ws.column("B").width = 20;
  ws.freeze = { rows: 1, cols: 0 };
  for (let r = 1; r <= 60; r++) {
    ws.cell(r, 1).value = `item ${r} <&> "q"`;
    ws.cell(r, 2).value = r * 1.5;
    ws.cell(r, 3).value = new Date(Date.UTC(2026, 0, (r % 28) + 1));
    if (r % 7 === 0) ws.cell(r, 4).value = new CellError("#N/A");
    if (r % 5 === 0) ws.cell(r, 5).value = r % 2 === 0;
  }
  ws.cell(3, 6).richText = [{ text: "red ", font: { color: { rgb: "FF0000" } } }, { text: "plain" }];
  ws.cell(4, 6).formula = "B4*2";
  ws.cell(5, 1).hyperlink = "https://example.com/?a=1&b=2";
  Object.assign(ws.cell(70, 3), { hyperlink: "#Other!A1", hyperlinkTooltip: "go", hyperlinkRange: "C70:D70" });
  ws.cell(8, 2).note = { text: "checked", author: "Ann" };
  ws.cell(8, 9).note = { text: "beside the data" };
  ws.cell(65, 1).note = { text: "on an empty row" };
  ws.cell(200, 2).note = { text: "after the last row" };
  wb.applyCellStyle(ws.cell(9, 2), "Total");
  ws.cell(10, 1).style = { fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFF00" } } };
  ws.row(10).height = 30;
  Object.assign(ws.row(11), { outlineLevel: 1, hidden: true });
  ws.row(13).collapsed = true;
  ws.merge("H1:I2");
  ws.validations.push({ ref: "E2:E100", type: "list", formula1: '"Yes,No"' });
  wb.names.push({ name: "Prices", ref: "Data!$B$2:$B$60" });
  const o = wb.addSheet("Other");
  o.addRow(["second sheet"]);
  o.cell("B2").note = { text: "another note" };
  o.state = "hidden";
  wb.addSheet("Empty");
  return wb;
}

test("streamed rows match read(): our files, from bytes and from a Blob", async () => {
  const bytes = await write(sample());
  const book = await sameAsRead(bytes);
  // Notes become rows of their own where there is no row, in order.
  const rows = await collect(book, "Data");
  assert.deepEqual(rows.filter((r) => r.cells.every((c) => c.value === null)).map((r) => r.number), [65, 200]);
  assert.deepEqual(rows.find((r) => r.number === 8)!.values.length, 9);
  assert.deepEqual(await collect(book, "Empty"), []);
  assert.deepEqual((await collect(book, 1)).map((r) => r.values), [["second sheet"], [null, null]]);
  await assert.rejects(collect(book, "Nope"), /no sheet named "Nope"/);
  await assert.rejects(collect(book, 7), /no sheet at index 7/);
  await sameAsRead(bytes, () => WorkbookReader.open(new Blob([bytes as unknown as BlobPart])));
  await sameAsRead(bytes, () => WorkbookReader.open(bytes.slice().buffer));
  const file = join(dir, "sample.xlsx");
  writeFileSync(file, bytes);
  await sameAsRead(bytes, async () => WorkbookReader.open(await openAsBlob(file)));
});

test("streamed rows match read(): streaming writer files, inline and shared strings, 1904", async () => {
  for (const opts of [{}, { sharedStrings: true }]) {
    const w = new WorkbookWriter(opts);
    const saved = new Response(w.readable).arrayBuffer();
    w.workbook.date1904 = true;
    const s = await w.addSheet("Big");
    for (let r = 1; r <= 3000; r++) await s.addRow([`row ${r}`, r, new Date(Date.UTC(2000, 0, 1 + (r % 365))), r % 3 === 0 ? null : "x"]);
    await s.commit();
    await w.close();
    const bytes = new Uint8Array(await saved);
    const book = await sameAsRead(bytes);
    assert.equal((await collect(book, "Big")).length, 3000);
  }
});

test("streamed rows match read(): a file openpyxl wrote", { skip }, async () => {
  const src = join(dir, "rich.xlsx");
  py(ORACLE, "rich", src);
  await sameAsRead(new Uint8Array(readFileSync(src)));
});

test("reading again gives the same rows and settings", async () => {
  const book = await WorkbookReader.open(await write(sample()));
  const first = (await collect(book, "Data")).map((r) => r.cells.map(plain));
  const merges = [...book.workbook.sheet("Data")!.merges];
  const second = (await collect(book, "Data")).map((r) => r.cells.map(plain));
  assert.deepEqual(second, first);
  assert.deepEqual(book.workbook.sheet("Data")!.merges, merges);
  assert.equal(merges.length, 1);
});

/** A source that counts the bytes asked for. */
function counting(bytes: Uint8Array): ByteSource & { bytes: number } {
  const inner = bytesSource(bytes);
  const s = {
    bytes: 0,
    size: inner.size,
    read: async (o: number, n: number) => {
      const b = await inner.read(o, n);
      s.bytes += b.length;
      return b;
    },
  };
  return s;
}

test("stopping early reads only the start of a big sheet", async () => {
  const w = new WorkbookWriter();
  const saved = new Response(w.readable).arrayBuffer();
  const s = await w.addSheet("Big");
  // Varied text so the sheet does not compress to nothing.
  for (let r = 1; r <= 100000; r++) await s.addRow([r, (r * 2654435761) % 4294967296, `t${(r * 40503) % 65536}`]);
  await s.commit();
  await w.close();
  const bytes = new Uint8Array(await saved);
  const sheet = (await readCentral(bytesSource(bytes))).find((e) => e.name === "xl/worksheets/sheet1.xml")!;
  assert.ok(sheet.csize > 500_000, `sheet is ${sheet.csize} bytes compressed`);
  const src = counting(bytes);
  const book = await WorkbookReader.open(src);
  const opened = src.bytes;
  assert.ok(opened < 10_000, `open read ${opened} bytes`);
  let n = 0;
  for await (const r of book.rows("Big")) {
    assert.equal(r.number, ++n);
    if (n === 10) break;
  }
  assert.ok(src.bytes - opened < 200_000, `10 rows read ${src.bytes - opened} of ${sheet.csize} bytes`);
  // Reading to the end gets every row.
  n = 0;
  for await (const r of book.rows("Big")) assert.equal(r.number, ++n);
  assert.equal(n, 100000);
});

test("a damaged sheet part is noticed while streaming", async () => {
  const bytes = await write(sample());
  const files = await readZip(bytes);
  const xml = new TextDecoder().decode(files.get("xl/worksheets/sheet1.xml"));
  // Rebuild the ZIP, then flip the stored CRC of the sheet in the central directory.
  const zipped = await writeZip([...files].map(([name, data]) => ({ name, data: name === "xl/worksheets/sheet1.xml" ? new TextEncoder().encode(xml) : data })));
  const entry = (await readCentral(bytesSource(zipped))).find((e) => e.name === "xl/worksheets/sheet1.xml")!;
  const name = new TextEncoder().encode(entry.name);
  const view = new DataView(zipped.buffer, zipped.byteOffset);
  let at = -1;
  for (let i = 0; i < zipped.length - 46; i++) {
    if (view.getUint32(i, true) === 0x02014b50 && view.getUint16(i + 28, true) === name.length && new TextDecoder().decode(zipped.subarray(i + 46, i + 46 + name.length)) === entry.name) at = i;
  }
  assert.ok(at > 0);
  view.setUint32(at + 16, entry.crc ^ 1, true);
  const book = await WorkbookReader.open(zipped);
  await assert.rejects(collect(book, "Data"), /CRC mismatch: xl\/worksheets\/sheet1.xml/);
  // Stored size one more than the data: the short end is noticed even if the CRC were right.
  view.setUint32(at + 16, entry.crc, true);
  view.setUint32(at + 24, entry.usize + 1, true);
  await assert.rejects(collect(await WorkbookReader.open(zipped), "Data"), /size mismatch: xl\/worksheets\/sheet1.xml/);
  // A cut-off sheet: the XML ends early.
  const cut = await writeZip([...files].map(([n, d]) => ({ name: n, data: n === "xl/worksheets/sheet1.xml" ? new TextEncoder().encode(xml.slice(0, xml.length / 2)) : d })));
  await assert.rejects(collect(await WorkbookReader.open(cut), "Data"), /XML: /);
  await assert.rejects(WorkbookReader.open(new Uint8Array(100)), /not a ZIP file/);
});

/** An element as plain data, to compare parses. */
const shape = (el: XmlElement): unknown => ({ q: el.qname, a: el.attrs, c: el.children.map((c) => (typeof c === "string" ? c : shape(c))) });

test("XmlParser gives the same tree however the text is split", () => {
  const src =
    `<?xml version="1.0"?>\n<!-- a > comment --><root xmlns:x="u"><x:a k="1 > 0" j='&quot;'>text &amp; more &#x41;&#66;</x:a>` +
    `<b/><e><!-- in > side --></e><![CDATA[<raw> & ]]><c d = "e"\n f="g">x<?pi data?>y</c><!DOCTYPE skipped></root>`;
  const want = shape(parseXml(src));
  for (const size of [1, 2, 3, 5, 7, 11, 64]) {
    const p = new XmlParser();
    for (let i = 0; i < src.length; i += size) p.feed(src.slice(i, i + size));
    // Text nodes may come in more pieces; join neighbours before comparing.
    assert.deepEqual(merge(shape(p.end())), merge(want), `pieces of ${size}`);
  }
  // Random splits too.
  let seed = 7;
  for (let t = 0; t < 50; t++) {
    const p = new XmlParser();
    for (let i = 0; i < src.length; ) {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      const n = 1 + (seed % 20);
      p.feed(src.slice(i, i + n));
      i += n;
    }
    assert.deepEqual(merge(shape(p.end())), merge(want));
  }
  for (const bad of ["<a>", "<a></b>", "<a", "<a>&amp", "", "<!-- x"]) {
    const p = new XmlParser();
    for (const ch of bad) p.feed(ch);
    assert.throws(() => p.end(), /XML/, bad);
  }
});

test("XmlParser onClose can drop elements as they finish", () => {
  const seen: string[] = [];
  const p = new XmlParser((el, parent) => {
    if (el.name !== "row") return false;
    seen.push(`${parent.name}:${el.attrs.r}`);
    return true;
  });
  const src = `<s><d><row r="1"><c/></row><row r="2"/></d><tail/></s>`;
  for (const ch of src) p.feed(ch);
  const doc = p.end();
  assert.deepEqual(seen, ["d:1", "d:2"]);
  assert.deepEqual(shape(doc), { q: "s", a: {}, c: [{ q: "d", a: {}, c: [] }, { q: "tail", a: {}, c: [] }] });
});

function merge(x: unknown): unknown {
  if (typeof x !== "object" || x === null) return x;
  const o = x as { q: string; a: unknown; c: unknown[] };
  const c: unknown[] = [];
  for (const k of o.c) {
    if (typeof k === "string" && typeof c[c.length - 1] === "string") c[c.length - 1] += k;
    else c.push(merge(k));
  }
  return { q: o.q, a: o.a, c };
}

test("a ZIP comment of any length before the end is skipped", async () => {
  const bytes = await write(sample());
  for (const len of [0, 990, 1010, 5000, 0xffff]) {
    const out = new Uint8Array(bytes.length + len);
    out.set(bytes);
    for (let i = 0; i < len; i++) out[bytes.length + i] = 32 + (i % 90);
    new DataView(out.buffer).setUint16(bytes.length - 2, len, true);
    const book = await WorkbookReader.open(out);
    assert.equal((await collect(book, "Data")).length, 62, `comment ${len}`);
    assert.equal((await read(out)).sheets.length, 3);
  }
});
