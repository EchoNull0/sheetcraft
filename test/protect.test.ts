// Sheet protection: flags, passwords, round trip, keeping the file's own attributes.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { Workbook, read, write, sheetPasswordHash } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

const dec = new TextDecoder();
const PY = process.env.SHEETCRAFT_PYTHON;
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";

async function xml(bytes: Uint8Array) {
  return dec.decode((await readZip(bytes)).get("xl/worksheets/sheet1.xml")!);
}

test("password hash matches Excel's known values", () => {
  assert.equal(sheetPasswordHash("test"), "CBEB");
  assert.equal(sheetPasswordHash(""), "CE4B");
});

test("protect writes sheetProtection in schema order and reads back", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A1").value = 1;
  ws.merge("A1:B1");
  ws.protect("secret", { formatCells: false, selectLockedCells: true });
  const bytes = await write(wb);
  const x = await xml(bytes);
  assert.match(x, /<sheetProtection [^>]*sheet="1"/);
  assert.match(x, /password="[0-9A-F]{4}"/);
  assert.ok(x.indexOf("<sheetProtection") > x.indexOf("</sheetData>") && x.indexOf("<sheetProtection") < x.indexOf("<mergeCells"));
  const back = (await read(bytes)).sheet("S")!;
  assert.deepEqual(back.protection, { formatCells: false, selectLockedCells: true, sheet: true, password: sheetPasswordHash("secret") });
  ws.unprotect();
  assert.doesNotMatch(await xml(await write(wb)), /sheetProtection/);
});

test("keeps modern hash attributes and unknown ones; errors on bad input", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A1").value = 1;
  ws.protection = { sheet: true, algorithmName: "SHA-512", hashValue: "aGFzaA==", saltValue: "c2FsdA==", spinCount: 100000 };
  const b1 = await write(wb);
  const zip = await readZip(b1);
  const patched = dec.decode(zip.get("xl/worksheets/sheet1.xml")!).replace("<sheetProtection ", '<sheetProtection futureAttr="x" ');
  zip.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(patched));
  const b2 = await writeZip([...zip].map(([name, data]) => ({ name, data })));
  const wb2 = await read(b2);
  assert.equal(wb2.sheet("S")!.protection!.spinCount, 100000);
  const out = await xml(await write(wb2));
  assert.match(out, /futureAttr="x"/);
  assert.match(out, /algorithmName="SHA-512"/);
  ws.protection = { sheet: true, password: "xyz!" };
  await assert.rejects(write(wb), /password/);
  ws.protection = { sheet: true, password: "ABCDE" };
  await assert.rejects(write(wb), /password/);
  ws.protection = { sheet: true, spinCount: 20000000 };
  await assert.rejects(write(wb), /spinCount/);
  ws.protection = { sheet: 1 as unknown as boolean };
  await assert.rejects(write(wb), /sheet must be true or false/);
  ws.protection = { bogus: true } as never;
  await assert.rejects(write(wb), /unknown setting bogus/);
});

test("protected ranges stay when protection is edited", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A1").value = 1;
  ws.protect();
  const zip = await readZip(await write(wb));
  const s = dec.decode(zip.get("xl/worksheets/sheet1.xml")!).replace(/(<sheetProtection[^>]*\/>)/, '$1<protectedRanges><protectedRange sqref="A1" name="r"/></protectedRanges>');
  zip.set("xl/worksheets/sheet1.xml", new TextEncoder().encode(s));
  const wb2 = await read(await writeZip([...zip].map(([name, data]) => ({ name, data }))));
  wb2.sheet("S")!.protection!.formatRows = false;
  const x = await xml(await write(wb2));
  assert.match(x, /<sheetProtection[^>]*formatRows="0"[^>]*\/><protectedRanges>/);
});

test("openpyxl reads our protection", { skip }, async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.cell("A1").value = 1;
  ws.protect("pw", { insertRows: false });
  const { writeFileSync, mkdtempSync } = await import("node:fs");
  const { join } = await import("node:path");
  const { tmpdir } = await import("node:os");
  const f = join(mkdtempSync(join(tmpdir(), "sc-prot-")), "p.xlsx");
  writeFileSync(f, await write(wb));
  const r = spawnSync(PY!, ["-I", "-c", "import sys,openpyxl;p=openpyxl.load_workbook(sys.argv[1])['S'].protection;print(p.sheet,p.password,p.insertRows,p.formatCells)", f], { encoding: "utf8" });
  assert.equal(r.status, 0, r.stderr);
  assert.equal(r.stdout.trim(), `True ${sheetPasswordHash("pw")} False True`);
});
