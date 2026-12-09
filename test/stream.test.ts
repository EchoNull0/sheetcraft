// Streaming writer: same workbook as write(), ZIP64, order rules, backpressure.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookWriter, CellError, read, write, type Worksheet } from "../src/index.js";
import { cellCount } from "../src/workbook.js";
import { ZipWriter, crc32, readZip, concat } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-stream-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ...args], { encoding: "utf8", maxBuffer: 1 << 28 });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const bytesOf = async (s: ReadableStream<Uint8Array>) => new Uint8Array(await new Response(s).arrayBuffer());

/** Workbook-level settings, the same for both writers. */
function settings(wb: Workbook) {
  wb.cellStyles.push({ name: "Total", style: { font: { bold: true } }, numFmt: "#,##0" });
  wb.defaultFont = { name: "Arial", size: 10 };
}

/** Sheet settings that live before the rows. */
function head(ws: Worksheet) {
  ws.column("B").width = 20;
  ws.column(4).hidden = true;
  Object.assign(ws.column("H"), { numFmt: "0.0%", style: { font: { italic: true } } });
  ws.freeze = { rows: 1, cols: 1 };
}

/** Row r of the sample sheet. */
function row(wb: Workbook, ws: Worksheet, r: number) {
  ws.cell(r, 1).value = r === 1 ? "Name" : `item ${r} <&> "q"`;
  ws.cell(r, 2).value = r * 1.5;
  ws.cell(r, 3).value = new Date(Date.UTC(2026, 0, r % 28 + 1));
  if (r % 7 === 0) ws.cell(r, 4).value = new CellError("#N/A");
  if (r % 5 === 0) ws.cell(r, 5).value = r % 2 === 0;
  if (r === 1) ws.cell(1, 2).style = { font: { bold: true }, fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFF00" } } };
  if (r === 3) ws.cell(3, 6).richText = [{ text: "red " , font: { color: { rgb: "FF0000" } } }, { text: "plain" }];
  if (r === 4) ws.cell(4, 6).formula = "B4*2";
  if (r === 5) ws.cell(5, 1).hyperlink = "https://example.com/?a=1&b=2";
  if (r === 6) Object.assign(ws.cell(6, 1), { hyperlink: "#Other!A1", hyperlinkTooltip: "go" });
  if (r === 8) ws.cell(8, 2).note = { text: "checked", author: "Ann" };
  if (r === 9) wb.applyCellStyle(ws.cell(9, 2), "Total");
  if (r === 10) ws.row(10).height = 30;
  if (r === 11 || r === 12) Object.assign(ws.row(r), { outlineLevel: 1, hidden: true });
  if (r === 13) ws.row(13).collapsed = true;
  if (r === 14) ws.row(14).style = { fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFDDEEFF" } } };
  if (r === 15) ws.row(15).styleName = "Total";
  ws.cell(r, 7).value = "repeated"; // shared strings dedupe this
}

const ROWS = 40;

function tail(wb: Workbook, ws: Worksheet) {
  ws.merge("H1:I2");
  ws.validations.push({ ref: "E2:E100", type: "list", formula1: '"Yes,No"' });
  wb.names.push({ name: "Prices", ref: "Data!$B$2:$B$40" });
}

async function viaWrite(): Promise<Uint8Array> {
  const wb = new Workbook();
  settings(wb);
  const ws = wb.addSheet("Data");
  head(ws);
  for (let r = 1; r <= ROWS; r++) row(wb, ws, r);
  tail(wb, ws);
  const o = wb.addSheet("Other");
  o.addRow(["second sheet"]);
  o.cell("B2").note = { text: "another note" };
  o.state = "hidden";
  return write(wb);
}

async function viaStream(opts: ConstructorParameters<typeof WorkbookWriter>[0] = {}): Promise<Uint8Array> {
  const w = new WorkbookWriter(opts);
  const out = bytesOf(w.readable);
  out.catch(() => {}); // a failure surfaces from the writer calls below
  settings(w.workbook);
  const s = await w.addSheet("Data", { rowOutlineDepth: 1 }); // groups start after the first flush
  head(s.sheet);
  for (let r = 1; r <= ROWS; r++) {
    row(w.workbook, s.sheet, r);
    if (r % 6 === 0) await s.flush(); // in pieces, as a long export would
  }
  tail(w.workbook, s.sheet);
  const o = await w.addSheet("Other"); // commits Data
  await o.addRow(["second sheet"]);
  o.sheet.cell("B2").note = { text: "another note" };
  o.sheet.state = "hidden";
  await w.close();
  return out;
}

/** What a reader sees, without the parts that legitimately differ (dimension). */
async function view(bytes: Uint8Array) {
  const wb = await read(bytes);
  return {
    names: wb.names,
    styles: wb.cellStyles,
    font: wb.defaultFont,
    sheets: wb.sheets.map((ws) => ({
      name: ws.name,
      state: ws.state,
      freeze: ws.freeze,
      merges: ws.merges,
      validations: ws.validations,
      columns: [...ws.columns],
      rows: [...ws.rows],
      cells: ws.cells().map((c) => ({
        a: c.address, v: c.value, f: c.formula, n: c.numFmt, s: c.style, sn: c.styleName, rt: c.richText,
        h: c.hyperlink, ht: c.hyperlinkTooltip, note: c.note,
      })),
    })),
  };
}

test("streamed workbook reads back the same as one written whole", async () => {
  const want = await view(await viaWrite());
  for (const opts of [{}, { sharedStrings: true }, { zip64: "always" as const }]) {
    const bytes = await viaStream(opts);
    assert.deepEqual(await view(bytes), want, JSON.stringify(opts));
  }
  // Inline strings by default, a shared table when asked.
  const inline = await readZip(await viaStream());
  assert.ok(!inline.has("xl/sharedStrings.xml"));
  assert.match(new TextDecoder().decode(inline.get("xl/worksheets/sheet1.xml")), /t="inlineStr"><is><r>/);
  const shared = await readZip(await viaStream({ sharedStrings: true }));
  const whole = await readZip(await viaWrite());
  for (const part of ["[Content_Types].xml", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/worksheets/_rels/sheet1.xml.rels", "xl/comments2.xml"])
    assert.equal(new TextDecoder().decode(shared.get(part)), new TextDecoder().decode(whole.get(part)), part);
  assert.equal((new TextDecoder().decode(shared.get("xl/sharedStrings.xml")).match(/<t>repeated<\/t>/g) ?? []).length, 1);
});

test("openpyxl reads a streamed workbook like one written whole", { skip }, async () => {
  const dump = (b: Uint8Array, name: string) => {
    const p = join(dir, name);
    writeFileSync(p, b);
    return JSON.parse(py(ORACLE, "dump", p));
  };
  const want = dump(await viaWrite(), "whole.xlsx");
  for (const sheet of want.sheets) delete sheet.dimension;
  for (const [i, opts] of [{}, { sharedStrings: true }, { zip64: "always" as const }].entries()) {
    const got = dump(await viaStream(opts), `stream${i}.xlsx`);
    for (const sheet of got.sheets) delete sheet.dimension;
    assert.deepEqual(got, want, JSON.stringify(opts));
  }
  // Rich text survives inline strings too.
  const runs = JSON.parse(py(ORACLE, "runs", join(dir, "stream0.xlsx")));
  assert.deepEqual(runs["Data!F3"].map((r: { text: string }) => r.text), ["red ", "plain"]);
});

test("Python's zipfile accepts streamed entries, ZIP64 records and data descriptors", { skip }, async () => {
  for (const force of [false, true]) {
    const chunks: Uint8Array[] = [];
    const zip = new ZipWriter({ write: (c) => void chunks.push(c) }, force);
    await zip.add("a.txt", new TextEncoder().encode("hello"));
    const e = await zip.entry("big/b.bin");
    const block = new Uint8Array(100_000).map((_, i) => (i * 7) % 251);
    for (let i = 0; i < 20; i++) await e.write(block);
    await e.close();
    await zip.add("c.txt", new Uint8Array(0));
    await zip.finish();
    const bytes = concat(chunks);
    const p = join(dir, `zip${force}.zip`);
    writeFileSync(p, bytes);
    const out = py("-c", `import zipfile,sys,json
z = zipfile.ZipFile(sys.argv[1])
assert z.testzip() is None
print(json.dumps([[i.filename, i.file_size, i.flag_bits & 8] for i in z.infolist()]))`, p);
    assert.deepEqual(JSON.parse(out), [["a.txt", 5, 0], ["big/b.bin", 2_000_000, 8], ["c.txt", 0, 0]]);
    const back = await readZip(bytes);
    assert.equal(back.get("big/b.bin")!.length, 2_000_000);
    assert.equal(crc32(back.get("big/b.bin")!), crc32(concat(Array(20).fill(block))));
  }
});

test("a ZIP whose sizes disagree with its data is refused", async () => {
  const bytes = concat(await (async () => {
    const chunks: Uint8Array[] = [];
    const zip = new ZipWriter({ write: (c) => void chunks.push(c) });
    await zip.add("a.txt", new TextEncoder().encode("hello hello hello hello"));
    await zip.finish();
    return chunks;
  })());
  const v = new DataView(bytes.buffer);
  const cen = bytes.length - 22 - 46 - 5;
  assert.equal(v.getUint32(cen, true), 0x02014b50);
  v.setUint32(cen + 24, 22, true); // uncompressed size one short
  await assert.rejects(readZip(bytes), /size mismatch: a.txt/);
});

test("crc32 continues across chunks", () => {
  const data = new TextEncoder().encode("The quick brown fox jumps over the lazy dog");
  assert.equal(crc32(data), 0x414fa339);
  assert.equal(crc32(data.subarray(10), crc32(data.subarray(0, 10))), 0x414fa339);
});

test("a long sheet is written without holding its rows", async () => {
  const w = new WorkbookWriter();
  const out = bytesOf(w.readable);
  const s = await w.addSheet();
  let most = 0;
  for (let r = 1; r <= 50_000; r++) {
    await s.addRow([r, `row ${r}`, r % 3 === 0]);
    most = Math.max(most, cellCount(s.sheet));
  }
  await w.close();
  assert.ok(most <= 3 * 1001, `held ${most} cells`);
  const wb = await read(await out);
  const ws = wb.sheets[0];
  assert.equal(ws.lastRow, 50_000);
  assert.equal(ws.get("B50000"), "row 50000");
  assert.equal(ws.get("C49998"), true);
  assert.equal(ws.get("C49997"), false);
});

test("writes wait for the reader", async () => {
  const w = new WorkbookWriter();
  const s = await w.addSheet();
  let finished = false;
  const work = (async () => {
    for (let r = 1; r <= 20_000; r++) await s.addRow(Array.from({ length: 10 }, (_, i) => `r${r}c${i} ${Math.random()}`));
    await w.close();
    finished = true;
  })();
  await new Promise((ok) => setTimeout(ok, 300));
  assert.equal(finished, false, "nobody reads, so the writer must be waiting");
  const bytes = await bytesOf(w.readable);
  await work;
  assert.equal((await read(bytes)).sheets[0].lastRow, 20_000);
});

test("rows go out in order; settings before the rows stay fixed", async () => {
  const fails = async (f: (w: WorkbookWriter) => Promise<void>, re: RegExp) => {
    const w = new WorkbookWriter();
    const out = bytesOf(w.readable);
    await assert.rejects(f(w), re);
    await assert.rejects(out); // the reader sees the failure too
  };
  await fails(async (w) => {
    const s = await w.addSheet();
    await s.addRow([1]);
    await s.addRow([2]);
    await s.flush();
    s.sheet.cell("A1").value = 3;
    await s.flush();
  }, /row 1 changed after it was written/);
  await fails(async (w) => {
    const s = await w.addSheet();
    await s.addRow([1]);
    await s.flush();
    s.sheet.column("A").width = 30;
    await w.close();
  }, /must be set before the first row is written/);
  await fails(async (w) => {
    const s = await w.addSheet();
    await s.addRow([1]);
    await s.flush();
    await s.addRow([2], { outlineLevel: 2 });
    await s.flush();
  }, /rowOutlineDepth: 2/);
  await fails(async (w) => {
    await w.addSheet();
    w.workbook.addSheet("Sneaky");
    await w.close();
  }, /use addSheet/);
  await fails(async (w) => {
    await w.addSheet();
    w.workbook.date1904 = true;
    await w.close();
  }, /before the first sheet/);
  await fails(async (w) => {
    const s = await w.addSheet();
    await s.addRow([NaN]);
    await s.flush();
  }, /cannot store NaN/);
  await fails(async (w) => w.close(), /at least one sheet/);

  // A declared depth allows groups later, and sheets in order can be added.
  const w = new WorkbookWriter();
  const out = bytesOf(w.readable);
  const s = await w.addSheet("G", { rowOutlineDepth: 2 });
  await s.addRow(["top"]);
  await s.flush();
  await s.addRow(["deep"], { outlineLevel: 2 });
  await w.close();
  await assert.rejects(s.addRow([1]), /already committed/);
  const ws = (await read(await out)).sheet("G")!;
  assert.equal(ws.rows.get(2)?.outlineLevel, 2);
});

test("ZIP64 past 4 GiB", { skip: process.env.SHEETCRAFT_BIG ? skip : "set SHEETCRAFT_BIG=1 (writes 4.3 GB through deflate)" }, async () => {
  const chunks: Uint8Array[] = [];
  const zip = new ZipWriter({ write: (c) => void chunks.push(c) });
  const e = await zip.entry("zeros.bin");
  const block = new Uint8Array(1 << 24);
  const n = 260; // 260 × 16 MiB = 4.06 GiB
  for (let i = 0; i < n; i++) await e.write(block);
  await e.close();
  await zip.add("after.txt", new TextEncoder().encode("after"));
  await zip.finish();
  const p = join(dir, "big.zip");
  writeFileSync(p, concat(chunks));
  const out = py("-c", `import zipfile,sys,json
z = zipfile.ZipFile(sys.argv[1])
info = {i.filename: i.file_size for i in z.infolist()}
with z.open("zeros.bin") as f:
    while f.read(1 << 26): pass
print(json.dumps([info, z.read("after.txt").decode()]))`, p);
  assert.deepEqual(JSON.parse(out), [{ "zeros.bin": n * (1 << 24), "after.txt": 5 }, "after"]);
});

test("openSheet leaves earlier sheets open; a later sheet writes nothing until they are committed", async () => {
  const w = new WorkbookWriter();
  const bytes = new Response(w.readable).arrayBuffer();
  const a = w.openSheet("A");
  const b = w.openSheet("B");
  await b.addRow(["b1"]);
  await assert.rejects(b.flush(), /commit sheet "A" before writing "B"/);
  await assert.rejects(b.commit(), /commit sheet "A"/);
  await a.addRow(["a1"]);
  await a.flush();
  await a.commit();
  await b.addRow(["b2"]);
  await w.close();
  const back = await read(await bytes);
  assert.deepEqual([back.sheet("A")!.get("A1"), back.sheet("B")!.get("A1"), back.sheet("B")!.get("A2")], ["a1", "b1", "b2"]);
});
