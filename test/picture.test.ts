// Pictures: placing, reading, writing, streaming, keeping charts in the same drawing, and openpyxl as a cross-check.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { deflateSync } from "node:zlib";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { EMU_PER_PIXEL, Workbook, WorkbookReader, WorkbookWriter, imageSize, read, write, type Picture } from "../src/index.js";
import { crc32, readZip, writeZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-pic-"));
const dec = new TextDecoder();
const enc = new TextEncoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const plain = (v: unknown) => JSON.parse(JSON.stringify(v));
const sha = (d: Uint8Array) => createHash("sha256").update(d).digest("hex");

/** A real PNG of the given size and color. */
function png(w: number, h: number, rgb: [number, number, number]): Uint8Array {
  const chunk = (type: string, data: Uint8Array) => {
    const out = new Uint8Array(12 + data.length);
    const v = new DataView(out.buffer);
    v.setUint32(0, data.length);
    out.set(enc.encode(type), 4);
    out.set(data, 8);
    v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
    return out;
  };
  const ihdr = new Uint8Array(13);
  const v = new DataView(ihdr.buffer);
  v.setUint32(0, w);
  v.setUint32(4, h);
  ihdr.set([8, 2, 0, 0, 0], 8);
  const raw = new Uint8Array(h * (1 + 3 * w));
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(rgb, y * (1 + 3 * w) + 1 + 3 * x);
  const parts = [new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(raw)), chunk("IEND", new Uint8Array())];
  const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) (out.set(p, at), (at += p.length));
  return out;
}

const RED = png(10, 6, [200, 30, 30]);
const BLUE = png(4, 3, [30, 30, 200]);

/** Pictures by sheet in a comparable form: the data as a hash. */
const picsOf = (wb: Workbook) =>
  Object.fromEntries(wb.sheets.map((ws) => [ws.name, ws.pictures.map((p) => ({ ...plain({ ...p, data: undefined }), sha: sha(p.data) }))]));
/** As picsOf, with the names a file gets for pictures without one. */
const namedPicsOf = (wb: Workbook) =>
  Object.fromEntries(Object.entries(picsOf(wb)).map(([k, ps]) => [k, ps.map((p, i) => ({ ...p, name: p.name ?? `Picture ${i + 1}` }))]));

function sample(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet("Pics");
  ws.set("A1", "logo");
  ws.addPicture(RED, "B2", { name: "Logo", description: "red box" });
  ws.addPicture(BLUE, "D4:F9");
  ws.addPicture(BLUE, "H2", { width: 40, height: 30 });
  ws.pictures.push({ data: RED, type: "png", anchor: { type: "absolute", x: 914400, y: 457200, width: 95250, height: 57150 } });
  const two = wb.addSheet("Two");
  two.addPicture(RED.slice(), "A1");
  return wb;
}

test("image sizes come from PNG, GIF, BMP and JPEG headers", () => {
  assert.deepEqual(imageSize(RED), { width: 10, height: 6 });
  const gif = new Uint8Array([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x0c, 0x01, 0x22, 0x00, 0, 0, 0]);
  assert.deepEqual(imageSize(gif), { width: 268, height: 34 });
  const bmp = new Uint8Array(54);
  bmp.set([0x42, 0x4d]);
  const bv = new DataView(bmp.buffer);
  bv.setUint32(14, 40, true);
  bv.setInt32(18, 300, true);
  bv.setInt32(22, -200, true); // top-down
  assert.deepEqual(imageSize(bmp), { width: 300, height: 200 });
  const core = new Uint8Array(26); // OS/2 header: 16-bit sizes
  core.set([0x42, 0x4d]);
  const cv = new DataView(core.buffer);
  cv.setUint32(14, 12, true);
  cv.setUint16(18, 7, true);
  cv.setUint16(20, 9, true);
  assert.deepEqual(imageSize(core), { width: 7, height: 9 });
  // SOI, an APP0 segment, a DHT (C4, not a frame), then SOF2.
  const jpeg = new Uint8Array([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00, 0xff, 0xc4, 0x00, 0x02, 0xff, 0xc2, 0x00, 0x11, 0x08, 0x01, 0x2c, 0x02, 0x58, 0x03, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
  assert.deepEqual(imageSize(jpeg), { width: 600, height: 300 });
  assert.equal(imageSize(new Uint8Array([1, 2, 3])), undefined);
});

test("addPicture anchors at a cell or over a range", () => {
  const wb = sample();
  const [logo, range, sized] = wb.sheet("Pics")!.pictures;
  assert.deepEqual(plain(logo.anchor), { type: "oneCell", from: { row: 2, col: 2 }, width: 10 * EMU_PER_PIXEL, height: 6 * EMU_PER_PIXEL });
  assert.equal(logo.type, "png");
  assert.equal(logo.name, "Logo");
  assert.deepEqual(plain(range.anchor), { type: "twoCell", from: { row: 4, col: 4 }, to: { row: 10, col: 7 }, editAs: "oneCell" });
  assert.deepEqual(plain(sized.anchor), { type: "oneCell", from: { row: 2, col: 8 }, width: 40 * EMU_PER_PIXEL, height: 30 * EMU_PER_PIXEL });
  const ws = wb.sheet("Two")!;
  assert.throws(() => ws.addPicture(new Uint8Array([1, 2, 3]), "A1"), /unknown image format/);
  assert.throws(() => ws.addPicture(new Uint8Array([1, 2, 3]), "A1", { type: "emf" }), /size/);
  assert.throws(() => ws.addPicture(new Uint8Array([1, 2, 3]), "A1", { type: "doc" }), /unsupported/);
  assert.throws(() => ws.addPicture(new Uint8Array(), "A1"), /Uint8Array/);
  assert.equal(ws.addPicture(new Uint8Array([1, 2, 3]), "A1", { type: "emf", width: 10, height: 10 }).type, "emf");
});

test("pictures survive our own round trip; equal images share one part", async () => {
  const wb = sample();
  const before = namedPicsOf(wb);
  const bytes = await write(wb);
  const back = await read(bytes);
  assert.deepEqual(picsOf(back), before);
  const once = await write(back);
  assert.deepEqual(await write(await read(once)), once);

  const files = await readZip(bytes);
  // RED is used three times (twice as the same array, once as a copy), BLUE twice.
  assert.deepEqual([...files.keys()].filter((k) => k.startsWith("xl/media/")).sort(), ["xl/media/image1.png", "xl/media/image2.png"]);
  const ct = dec.decode(files.get("[Content_Types].xml")!);
  assert.match(ct, /<Default Extension="png" ContentType="image\/png"\/>/);
  assert.match(ct, /\/xl\/drawings\/drawing1\.xml" ContentType="application\/vnd\.openxmlformats-officedocument\.drawing\+xml"/);
  assert.match(ct, /\/xl\/drawings\/drawing2\.xml"/);
  const sheet = dec.decode(files.get("xl/worksheets/sheet1.xml")!);
  assert.match(sheet, /<drawing r:id="rId1"\/><\/worksheet>$/);
  const d = dec.decode(files.get("xl/drawings/drawing1.xml")!);
  const ids = [...d.matchAll(/<xdr:cNvPr id="(\d+)" name="([^"]*)"/g)].map((m) => [m[1], m[2]]);
  assert.deepEqual(ids, [["1", "Logo"], ["2", "Picture 2"], ["3", "Picture 3"], ["4", "Picture 4"]]);
  assert.match(d, /descr="red box"/);
  const rels = dec.decode(files.get("xl/drawings/_rels/drawing1.xml.rels")!);
  assert.equal([...rels.matchAll(/Target="\.\.\/media\/image1\.png"/g)].length, 1, "one relationship per image");
});

test("pictures with notes, links and tables on the same sheet get their own relationship ids", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.set("A1", "h");
  ws.set("A2", 1);
  ws.cell("B1").hyperlink = "https://example.com/";
  ws.cell("C1").note = { text: "n" };
  ws.addTable({ name: "T", ref: "A1:A2" });
  ws.addPicture(RED, "E5");
  const files = await readZip(await write(wb));
  const sheet = dec.decode(files.get("xl/worksheets/sheet1.xml")!);
  assert.match(sheet, /<drawing r:id="rId5"\/><legacyDrawing r:id="rId3"\/><tableParts count="1"><tablePart r:id="rId4"\/>/);
  assert.match(dec.decode(files.get("xl/worksheets/_rels/sheet1.xml.rels")!), /Id="rId5" Type="[^"]*\/drawing" Target="\.\.\/drawings\/drawing1\.xml"/);
  const back = await read(await write(await read(await write(wb))));
  assert.equal(back.sheet("S")!.pictures.length, 1);
  assert.equal(back.sheet("S")!.getCell("C1")!.note!.text, "n");
});

test("bad pictures are refused when writing", async () => {
  const bad = async (p: Partial<Picture>, re: RegExp) => {
    const wb = new Workbook();
    wb.addSheet("S").pictures.push({ data: RED, type: "png", anchor: { type: "oneCell", from: { row: 1, col: 1 }, width: 1, height: 1 }, ...p } as Picture);
    await assert.rejects(write(wb), re);
  };
  await bad({ anchor: { type: "twoCell", from: { row: 5, col: 1 }, to: { row: 5, col: 3 } } }, /below and right/);
  await bad({ anchor: { type: "twoCell", from: { row: 1, col: 3 }, to: { row: 5, col: 2 } } }, /below and right/);
  await bad({ anchor: { type: "twoCell", from: { row: 1, col: 1, rowOffset: 10 }, to: { row: 1, col: 2, rowOffset: 10 } } }, /below and right/);
  await bad({ anchor: { type: "oneCell", from: { row: 0, col: 1 }, width: 1, height: 1 } }, /bad from row/);
  await bad({ anchor: { type: "oneCell", from: { row: 1, col: 16385 }, width: 1, height: 1 } }, /col out of range/);
  await bad({ anchor: { type: "oneCell", from: { row: 1, col: 1, colOffset: -1 }, width: 1, height: 1 } }, /colOffset/);
  await bad({ anchor: { type: "oneCell", from: { row: 1, col: 1 }, width: 0, height: 1 } }, /width/);
  await bad({ anchor: { type: "absolute", x: 0, y: 0, width: 1.5, height: 1 } }, /width/);
  await bad({ anchor: { type: "twoCell", from: { row: 1, col: 1 }, to: { row: 2, col: 2 }, editAs: "sideways" as "oneCell" } }, /editAs/);
  await bad({ anchor: { type: "round" } as unknown as Picture["anchor"] }, /anchor type/);
  await bad({ type: "doc" }, /unsupported picture type/);
  await bad({ data: new Uint8Array() }, /non-empty/);
});

test("the streaming writer writes pictures and the streaming reader reads them", async () => {
  const w = new WorkbookWriter();
  const saved = new Response(w.readable).arrayBuffer();
  const s = await w.addSheet("Pics");
  await s.addRow(["a"]);
  s.sheet.addPicture(RED, "B2", { name: "Logo" });
  await s.addRow(["b"]);
  s.sheet.addPicture(BLUE, "C3:D4");
  const t = await w.addSheet("Two");
  t.sheet.addPicture(RED, "A1");
  await w.close();
  const bytes = new Uint8Array(await saved);
  const wb = await read(bytes);
  const expected = namedPicsOf(sample());
  assert.deepEqual(picsOf(wb).Pics, [
    { ...expected.Pics[0], description: undefined },
    { ...expected.Pics[1], anchor: { type: "twoCell", from: { row: 3, col: 3 }, to: { row: 5, col: 5 }, editAs: "oneCell" } },
  ].map(plain));
  assert.equal(wb.sheet("Two")!.pictures.length, 1);
  const files = await readZip(bytes);
  assert.equal([...files.keys()].filter((k) => k.startsWith("xl/media/")).length, 2);

  const book = await WorkbookReader.open(await write(sample()));
  for await (const _ of book.rows("Pics"));
  assert.deepEqual(picsOf(book.workbook).Pics, namedPicsOf(sample()).Pics);
});

test("openpyxl reads the pictures we write", { skip }, async () => {
  const f = join(dir, "ours.xlsx");
  const wb = sample();
  writeFileSync(f, await write(wb));
  const got = JSON.parse(py("pics", f));
  const want = (ws: string) => wb.sheet(ws)!.pictures.map((p) => ({ anchor: plain(p.anchor), sha: sha(p.data), format: "png" }));
  const key = (x: { sha: string; anchor: unknown }) => x.sha + JSON.stringify(x.anchor);
  const sorted = (a: { sha: string; anchor: unknown }[]) => [...a].sort((x, y) => key(x).localeCompare(key(y)));
  assert.deepEqual(sorted(got.Pics.pictures), sorted(want("Pics")));
  assert.deepEqual(sorted(got.Two.pictures), sorted(want("Two")));
});

test("we read openpyxl's pictures, keep the chart among them, and write them back", { skip }, async () => {
  const f = join(dir, "theirs.xlsx");
  py("makepics", f);
  const theirs = JSON.parse(py("pics", f));
  const wb = await read(readFileSync(f));
  const ws = wb.sheet("Pics")!;
  // File order: the twoCell JPEG, (the chart), the PNG, the GIF.
  assert.deepEqual(ws.pictures.map((p) => p.type), ["jpeg", "png", "gif"]);
  const mine = (name: string) => wb.sheet(name)!.pictures.map((p) => ({ anchor: plain(p.anchor), sha: sha(p.data), format: p.type }));
  const key = (x: { sha: string }) => x.sha;
  const sorted = (a: { sha: string }[]) => [...a].sort((x, y) => key(x).localeCompare(key(y)));
  assert.deepEqual(sorted(mine("Pics")), sorted(theirs.Pics.pictures));
  assert.deepEqual(mine("Again"), theirs.Again.pictures);
  assert.equal(ws.pictures[0].name, "Image 3");
  assert.equal(ws.pictures[0].description, "Picture");

  const bytes = await write(wb);
  assert.deepEqual(await write(await read(bytes)), bytes);
  const g = join(dir, "theirs-back.xlsx");
  writeFileSync(g, bytes);
  assert.deepEqual(JSON.parse(py("pics", g)), theirs);
  // The chart stays second in the drawing, after the first picture.
  const d = dec.decode((await readZip(bytes)).get("xl/drawings/drawing1.xml")!);
  const order = [...d.matchAll(/<(?:xdr:)?(pic|graphicFrame)>/g)].map((m) => m[1]);
  assert.deepEqual(order, ["pic", "graphicFrame", "pic", "pic"]);
  assert.match(d, /cstate="print"/, "a picture as read keeps its own XML");
  // Each image once, in our own media parts: openpyxl's copies are not carried along.
  const media = [...(await readZip(bytes)).keys()].filter((k) => k.startsWith("xl/media/")).sort();
  assert.deepEqual(media, ["xl/media/image1.jpeg", "xl/media/image2.png", "xl/media/image3.gif"]);

  // Remove one, add one: the chart stays, shape ids stay unique. New bytes or no alt text change the picture's XML.
  ws.pictures.splice(1, 1);
  ws.pictures[0].description = undefined;
  ws.pictures[1].data = BLUE;
  ws.pictures[1].type = "png";
  ws.addPicture(BLUE, "A20");
  wb.sheet("Again")!.pictures[0].anchor = { type: "absolute", x: 0, y: 0, width: 9525, height: 9525 };
  const edited = await write(wb);
  const h = join(dir, "theirs-edited.xlsx");
  writeFileSync(h, edited);
  const after = JSON.parse(py("pics", h));
  assert.equal(after.Pics.charts, 1);
  assert.deepEqual(sorted(after.Pics.pictures), sorted(mine("Pics")));
  assert.deepEqual(after.Again.pictures[0].anchor, { type: "absolute", x: 0, y: 0, width: 9525, height: 9525 });
  const d2 = dec.decode((await readZip(edited)).get("xl/drawings/drawing1.xml")!);
  const ids = [...d2.matchAll(/<(?:xdr:)?cNvPr id="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length, `shape ids ${ids}`);
  assert.equal(ids.length, 4);
  assert.equal([...d2.matchAll(/descr=/g)].length, 1, "the first picture lost its alt text");
  assert.equal([...d2.matchAll(/cstate=/g)].length, 1, "only the untouched picture keeps its XML");
});

test("links on a picture are kept; a picture moved to another workbook is written afresh", { skip }, async () => {
  const f = join(dir, "linked.xlsx");
  py("makepics", f);
  const files = await readZip(readFileSync(f));
  const dp = "xl/drawings/drawing1.xml";
  const rp = "xl/drawings/_rels/drawing1.xml.rels";
  files.set(dp, enc.encode(dec.decode(files.get(dp)!).replace(`<cNvPr id="2" name="Image 2" descr="Picture" />`, `<cNvPr id="2" name="Image 2" descr="Picture"><a:hlinkClick r:id="rIdLink" /></cNvPr>`).replace(/(<\/pic>)<clientData \/>(<\/oneCellAnchor>)/, `$1<clientData fPrintsWithSheet="0" />$2`)));
  files.set(rp, enc.encode(dec.decode(files.get(rp)!).replace("</Relationships>", `<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/pic" TargetMode="External"/></Relationships>`)));
  const wb = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
  const out = await readZip(await write(wb));
  const d = dec.decode(out.get(dp)!);
  const link = d.match(/<a:hlinkClick r:id="(rId\d+)"\s*\/>/);
  assert.ok(link, d);
  assert.match(d, /<clientData fPrintsWithSheet="0"\/>/);
  const rels = dec.decode(out.get(rp)!);
  assert.match(rels, new RegExp(`Id="${link![1]}" Type="[^"]*/hyperlink" Target="https://example\\.com/pic" TargetMode="External"`));

  const other = new Workbook();
  const ws = other.addSheet("Moved");
  ws.pictures.push(...wb.sheet("Pics")!.pictures);
  const moved = await readZip(await write(other));
  const md = dec.decode(moved.get(dp)!);
  assert.doesNotMatch(md, /hlinkClick|cstate/);
  assert.equal([...md.matchAll(/<xdr:pic>/g)].length, 3);
  assert.deepEqual(picsOf(await read(await write(other))).Moved, picsOf(wb).Pics);
});
