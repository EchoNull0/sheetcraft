// Document properties: docProps/core.xml and the company and manager in docProps/app.xml.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookReader, WorkbookWriter, read, write, type DocumentProperties } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-props-"));
const dec = new TextDecoder();
const enc = new TextEncoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

async function part(bytes: Uint8Array, name: string): Promise<string | undefined> {
  const f = (await readZip(bytes)).get(name);
  return f && dec.decode(f);
}

const FULL: DocumentProperties = {
  title: "Quarterly <report> & notes",
  subject: "Sales",
  creator: "Ana Lima",
  keywords: "sales; q3",
  description: "Line one\r\nline two\n  indented  ",
  lastModifiedBy: "Bo",
  revision: "7",
  created: new Date("2024-02-29T13:14:15Z"),
  modified: new Date("2026-12-09T01:02:03Z"),
  lastPrinted: new Date("2025-01-02T03:04:05Z"),
  category: "Finance",
  contentStatus: "Draft",
  identifier: "doc-42",
  language: "pt-BR",
  version: "1.2",
  company: "Tiller & Sons",
  manager: "Chloé",
};

/** The openpyxl dump form: dates as ISO to the second, no company or manager (openpyxl does not read app.xml). */
function dumpForm(p: DocumentProperties) {
  const out: Record<string, string> = {};
  for (const [k, v] of Object.entries(p)) {
    if (v === undefined || k === "company" || k === "manager") continue;
    out[k] = v instanceof Date ? v.toISOString().replace(/\.\d{3}Z$/, "Z") : v;
  }
  return out;
}

function book(): Workbook {
  const wb = new Workbook();
  wb.addSheet("S").cell("A1").value = 1;
  return wb;
}

test("properties survive our own round trip and land in core.xml and app.xml", async () => {
  const wb = book();
  wb.properties = { ...FULL };
  const bytes = await write(wb);
  const back = await read(bytes);
  assert.deepEqual(back.properties, FULL);
  const core = (await part(bytes, "docProps/core.xml"))!;
  assert.match(core, /<dc:title>Quarterly &lt;report&gt; &amp; notes<\/dc:title>/);
  assert.match(core, /<dcterms:created xsi:type="dcterms:W3CDTF">2024-02-29T13:14:15Z<\/dcterms:created>/);
  assert.match(core, /<cp:lastPrinted>2025-01-02T03:04:05Z<\/cp:lastPrinted>/);
  assert.match(core, /Line one&#13;\nline two/);
  const app = (await part(bytes, "docProps/app.xml"))!;
  assert.match(app, /<Manager>Chloé<\/Manager><Company>Tiller &amp; Sons<\/Company><Application>/);
  // twice the same bytes, and writing what we read gives the same bytes again
  assert.deepEqual(await write(back), bytes);
});

test("no properties: an empty core.xml, nothing extra in app.xml", async () => {
  const bytes = await write(book());
  assert.match((await part(bytes, "docProps/core.xml"))!, /<cp:coreProperties [^>]*><\/cp:coreProperties>$/);
  assert.match((await part(bytes, "docProps/app.xml"))!, /<Properties [^>]*><Application>Microsoft Excel<\/Application><\/Properties>$/);
  assert.deepEqual((await read(bytes)).properties, {});
  const ct = (await part(bytes, "[Content_Types].xml"))!;
  assert.equal(ct.match(/docProps\/core\.xml/g)?.length, 1);
  assert.equal((await part(bytes, "_rels/.rels"))!.match(/core-properties/g)?.length, 1);
});

test("empty strings are written and read back as empty strings", async () => {
  const wb = book();
  wb.properties = { title: "", company: "" };
  const back = await read(await write(wb));
  assert.deepEqual(back.properties, { title: "", company: "" });
});

test("bad properties are refused when writing", async () => {
  const bad: [DocumentProperties, RegExp][] = [
    [{ created: new Date(NaN) }, /created must be a valid Date/],
    [{ modified: "2024-01-01" as unknown as Date }, /modified must be a valid Date/],
    [{ lastPrinted: new Date("+010000-01-01T00:00:00Z") }, /out of range/],
    [{ title: 5 as unknown as string }, /title must be a string/],
    [{ subject: "bell\u0007" }, /character XML cannot hold/],
    [{ author: "x" } as DocumentProperties, /unknown document property "author"/],
  ];
  for (const [p, re] of bad) {
    const wb = book();
    wb.properties = p;
    await assert.rejects(write(wb), re);
  }
});

test("dates in the forms W3CDTF allows are read; anything else is skipped", async () => {
  const cases: [string, string | undefined][] = [
    ["2024", "2024-01-01T00:00:00.000Z"],
    ["2024-05", "2024-05-01T00:00:00.000Z"],
    ["2024-05-06", "2024-05-06T00:00:00.000Z"],
    ["2024-05-06T07:08Z", "2024-05-06T07:08:00.000Z"],
    ["2024-05-06T07:08:09.123456+02:00", "2024-05-06T05:08:09.123Z"],
    ["2024-05-06T07:08:09", "2024-05-06T07:08:09.000Z"],
    [" 2024-05-06T07:08:09Z\n", "2024-05-06T07:08:09.000Z"],
    ["yesterday", undefined],
    ["2024-13-01", undefined],
    ["", undefined],
  ];
  const files = await readZip(await write(book()));
  for (const [s, want] of cases) {
    files.set(
      "docProps/core.xml",
      enc.encode(
        `<?xml version="1.0"?><coreProperties xmlns="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:d="http://purl.org/dc/terms/"><d:created>${s}</d:created><lastModifiedBy>x</lastModifiedBy></coreProperties>`,
      ),
    );
    const wb = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
    assert.equal(wb.properties.created?.toISOString(), want, s);
    // a default namespace and other prefixes are understood
    assert.equal(wb.properties.lastModifiedBy, "x");
  }
});

test("elements in other namespaces with a known local name are not taken", async () => {
  const files = await readZip(await write(book()));
  files.set(
    "docProps/core.xml",
    enc.encode(`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:x="urn:other"><x:title>no</x:title><cp:category>yes</cp:category></cp:coreProperties>`),
  );
  const wb = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
  assert.deepEqual(wb.properties, { category: "yes" });
});

test("a broken properties part does not stop the workbook from being read", async () => {
  const files = await readZip(await write(book()));
  files.set("docProps/core.xml", enc.encode("<cp:coreProperties"));
  files.set("docProps/app.xml", enc.encode("not xml <"));
  const wb = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
  assert.deepEqual(wb.properties, {});
  assert.equal(wb.sheet("S")!.cell("A1").value, 1);
});

test("custom properties and other package parts are kept; core.xml is replaced, not doubled", async () => {
  const wb0 = book();
  wb0.properties = { title: "old" };
  const files = await readZip(await write(wb0));
  // move core.xml to another name and add a custom properties part, as other writers do
  files.delete("docProps/core.xml");
  files.set("props/core-x.xml", enc.encode(`<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>moved</dc:title></cp:coreProperties>`));
  files.set("docProps/custom.xml", enc.encode(`<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Client"><vt:lpwstr>Acme</vt:lpwstr></property></Properties>`));
  const rels = dec.decode(files.get("_rels/.rels")!)
    .replace("Target=\"docProps/core.xml\"", "Target=\"props/core-x.xml\"")
    .replace("</Relationships>", `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>`);
  files.set("_rels/.rels", enc.encode(rels));
  const ct = dec.decode(files.get("[Content_Types].xml")!)
    .replace("/docProps/core.xml", "/props/core-x.xml")
    .replace("</Types>", `<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>`);
  files.set("[Content_Types].xml", enc.encode(ct));
  const wb = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
  assert.deepEqual(wb.properties, { title: "moved" });
  wb.properties.title = "new";
  const out = await write(wb);
  const got = await readZip(out);
  assert.ok(!got.has("props/core-x.xml"));
  assert.match(dec.decode(got.get("docProps/core.xml")!), /<dc:title>new<\/dc:title>/);
  assert.match(dec.decode(got.get("docProps/custom.xml")!), /Acme/);
  const outRels = dec.decode(got.get("_rels/.rels")!);
  assert.equal(outRels.match(/core-properties/g)?.length, 1);
  assert.match(outRels, /custom-properties" Target="docProps\/custom.xml"/);
  const ids = [...outRels.matchAll(/Id="(rId\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, ids.length);
  assert.match(dec.decode(got.get("[Content_Types].xml")!), /custom-properties\+xml/);
  assert.deepEqual((await read(out)).properties, { title: "new" });
});

test("streaming: written at close, read by WorkbookReader", async () => {
  const w = new WorkbookWriter();
  const done = new Response(w.readable).arrayBuffer();
  w.workbook.properties = { ...FULL };
  const s = await w.addSheet("Big");
  for (let i = 1; i <= 100; i++) await s.addRow([i]);
  await w.close();
  const bytes = new Uint8Array(await done);
  assert.deepEqual((await read(bytes)).properties, FULL);
  const book = await WorkbookReader.open(bytes);
  assert.deepEqual(book.workbook.properties, FULL);
});

test("streaming: bad properties fail the writer", async () => {
  const w = new WorkbookWriter();
  const done = new Response(w.readable).arrayBuffer();
  w.workbook.properties = { created: new Date(NaN) };
  const s = await w.addSheet("A");
  await s.addRow([1]);
  await assert.rejects(w.close(), /valid Date/);
  await assert.rejects(done);
});

test("openpyxl reads the properties we write", { skip }, async () => {
  const wb = book();
  wb.properties = { ...FULL, description: "Line one\nline two" };
  const path = join(dir, "ours.xlsx");
  writeFileSync(path, await write(wb));
  assert.deepEqual(JSON.parse(py("props", path)), dumpForm(wb.properties));
});

test("we read the properties openpyxl writes, and write them back unchanged", { skip }, async () => {
  const path = join(dir, "theirs.xlsx");
  py("makeprops", path);
  const want = JSON.parse(py("props", path));
  const wb = await read(readFileSync(path));
  assert.deepEqual(dumpForm(wb.properties), want);
  assert.equal(wb.properties.title, "Quarterly <report> & notes");
  const again = join(dir, "again.xlsx");
  writeFileSync(again, await write(wb));
  assert.deepEqual(JSON.parse(py("props", again)), want);
});
