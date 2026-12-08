// AutoFilter: model, reading, writing, the hidden _FilterDatabase name, and openpyxl as a cross-check.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, WorkbookReader, WorkbookWriter, read, write, type AutoFilter } from "../src/index.js";
import { readZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-filter-"));
const dec = new TextDecoder();

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const plain = (v: unknown) => JSON.parse(JSON.stringify(v));

async function part(bytes: Uint8Array, name: string): Promise<string> {
  const files = await readZip(bytes);
  return dec.decode(files.get(name)!);
}

/** Every kind of criteria we model. */
const FULL: AutoFilter = {
  ref: "A1:F9",
  columns: [
    { colId: 0, criteria: { type: "values", values: ["item1", "item3", "a&b <c>"], blank: true } },
    { colId: 1, criteria: { type: "top10", bottom: true, percent: true, val: 25, filterVal: 2 } },
    {
      colId: 2,
      criteria: {
        type: "values",
        values: [],
        calendarType: "gregorian",
        dateGroups: [
          { year: 2023, month: 3, grouping: "month" },
          { year: 2024, month: 1, day: 5, hour: 14, grouping: "hour" },
        ],
      },
    },
    { colId: 3, criteria: { type: "custom", and: true, filters: [{ operator: "greaterThanOrEqual", val: "2" }, { operator: "lessThan", val: "9" }] } },
    { colId: 4, hiddenButton: true, criteria: { type: "dynamic", dynamicType: "aboveAverage", val: 4.5 } },
    { colId: 5, showButton: false, criteria: { type: "custom", filters: [{ val: "A*" }] } },
  ],
};

function sample(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet("Data");
  ws.addRow(["Name", "Qty", "When", "Price", "Note", "Grade"]);
  for (let i = 1; i <= 8; i++) ws.addRow([`item${i}`, i, null, i * 1.5, i % 2 ? "x" : null, "ABC"[i % 3]]);
  ws.autoFilter = structuredClone(FULL);
  ws.row(3).hidden = true;
  const ws2 = wb.addSheet("Other sheet");
  ws2.addRow(["a", "b"]);
  ws2.addRow([1, 2]);
  ws2.autoFilter = { ref: "A1:B2" };
  wb.addSheet("None").cell("A1").value = 1;
  return wb;
}

test("autoFilter: written, read back the same, with a hidden _FilterDatabase name per sheet", async () => {
  const bytes = await write(sample());
  const xml = await part(bytes, "xl/workbook.xml");
  assert.match(xml, /<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!\$A\$1:\$F\$9<\/definedName>/);
  assert.match(xml, /<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">'Other sheet'!\$A\$1:\$B\$2<\/definedName>/);
  const sheet = await part(bytes, "xl/worksheets/sheet1.xml");
  // after sheetData, before mergeCells/conditionalFormatting
  assert.ok(sheet.indexOf("</sheetData><autoFilter") > 0);
  const wb = await read(bytes);
  assert.deepEqual(plain(wb.sheet("Data")!.autoFilter), plain(FULL));
  assert.deepEqual(wb.sheet("Other sheet")!.autoFilter, { ref: "A1:B2" });
  assert.equal(wb.sheet("None")!.autoFilter, undefined);
  assert.equal(wb.names.filter((n) => n.name === "_xlnm._FilterDatabase").length, 2);
  // Writing again gives the same bytes: the read names are updated in place, not added twice.
  const again = await write(wb);
  assert.equal(await part(again, "xl/workbook.xml"), xml);
  assert.equal(await part(again, "xl/worksheets/sheet1.xml"), sheet);
});

test("autoFilter: the _FilterDatabase name follows the filter", async () => {
  const wb = await read(await write(sample()));
  wb.sheet("Data")!.autoFilter!.ref = "A1:F20";
  wb.sheet("Other sheet")!.autoFilter = undefined;
  wb.sheet("None")!.autoFilter = { ref: "A1:A1" };
  // a second _FilterDatabase for a sheet (Excel keeps one) is dropped
  wb.names.push({ name: "_xlnm._FilterDatabase", sheet: "Data", hidden: true, ref: "Data!$A$1:$A$2" });
  const xml = await part(await write(wb), "xl/workbook.xml");
  const names = [...xml.matchAll(/<definedName [^>]*>[^<]*<\/definedName>/g)].map((m) => m[0]);
  assert.deepEqual(names, [
    `<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$F$20</definedName>`,
    `<definedName name="_xlnm._FilterDatabase" localSheetId="2" hidden="1">None!$A$1:$A$1</definedName>`,
  ]);
});

test("autoFilter: bad settings are refused when writing", async () => {
  const bad = async (af: AutoFilter, re: RegExp, table = false) => {
    const wb = new Workbook();
    const ws = wb.addSheet("S");
    ws.addRow(["a", "b", "c"]);
    ws.addRow([1, 2, 3]);
    if (table) ws.addTable({ name: "T", ref: "B1:C2" });
    ws.autoFilter = af;
    await assert.rejects(write(wb), re);
  };
  await bad({ ref: "A1:Z" }, /bad autoFilter range/);
  await bad({ ref: "A1:C2", columns: [{ colId: 3 }] }, /outside A1:C2/);
  await bad({ ref: "A1:C2", columns: [{ colId: -1 }] }, /outside/);
  await bad({ ref: "A1:C2", columns: [{ colId: 1 }, { colId: 1 }] }, /listed twice/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "values", values: [] } }] }, /needs values/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "values", values: [1 as unknown as string] } }] }, /must be strings/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "values", values: [], dateGroups: [{ year: 2024, grouping: "day", month: 1 }] } }] }, /day group needs day/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "top10", val: 0 } }] }, /positive/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "top10", val: 2.5 } }] }, /out of range/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "top10", val: 101, percent: true } }] }, /out of range/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "custom", filters: [] } }] }, /one or two/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "custom", filters: [{ val: "1" }, { val: "2" }, { val: "3" }] } }] }, /one or two/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "custom", filters: [{ operator: "contains" as "equal", val: "1" }] } }] }, /bad operator/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "dynamic", dynamicType: "M13" as "M12" } }] }, /bad dynamic/);
  await bad({ ref: "A1:C2", columns: [{ colId: 0, criteria: { type: "regex" } as never }] }, /bad criteria type/);
  await bad({ ref: "A1:B2" }, /overlaps table T/, true);
  // Beside a table is fine.
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.addRow(["a", "b", "c"]);
  ws.addRow([1, 2, 3]);
  ws.addTable({ name: "T", ref: "B1:C2" });
  ws.autoFilter = { ref: "A1:A2" };
  assert.deepEqual((await read(await write(wb))).sheet("S")!.autoFilter, { ref: "A1:A2" });
});

test("autoFilter: an openpyxl file reads as openpyxl sees it, and writes back the same", { skip }, async () => {
  const f = join(dir, "filters.xlsx");
  py("makefilters", f);
  const want = JSON.parse(py("filters", f));
  const wb = await read(readFileSync(f));
  // Our model is what openpyxl reports, less what we keep without modelling (colour filter, sort state).
  const expect = structuredClone(want.Data.autoFilter);
  delete expect.sortRef;
  expect.columns[5] = { colId: 5 };
  assert.deepEqual(plain(wb.sheet("Data")!.autoFilter), expect);
  assert.deepEqual(plain(wb.sheet("Other sheet")!.autoFilter), want["Other sheet"].autoFilter);
  assert.equal(wb.sheet("None")!.autoFilter, undefined);
  const out = join(dir, "filters-ours.xlsx");
  writeFileSync(out, await write(wb));
  assert.deepEqual(JSON.parse(py("filters", out)), want);

  // A new range drops the sort state (it names cells); criteria on a colour-filtered column replace it.
  wb.sheet("Data")!.autoFilter!.ref = "A1:F12";
  wb.sheet("Data")!.autoFilter!.columns![5].criteria = { type: "values", values: ["A"] };
  writeFileSync(out, await write(wb));
  const got = JSON.parse(py("filters", out));
  const changed = structuredClone(want);
  changed.Data.autoFilter.ref = "A1:F12";
  delete changed.Data.autoFilter.sortRef;
  changed.Data.autoFilter.columns[5] = { colId: 5, criteria: { type: "values", values: ["A"] } };
  changed.Data.names._FilterDatabase = "Data!$A$1:$F$12";
  assert.deepEqual(got, changed);
});

test("autoFilter: what we write, openpyxl reads as our model", { skip }, async () => {
  const f = join(dir, "ours.xlsx");
  writeFileSync(f, await write(sample()));
  const got = JSON.parse(py("filters", f));
  assert.deepEqual(got.Data.autoFilter, plain(FULL));
  assert.deepEqual(got["Other sheet"].autoFilter, { ref: "A1:B2" });
  assert.deepEqual(got.Data.hiddenRows, [3]);
  assert.equal(got.Data.names._FilterDatabase, "Data!$A$1:$F$9");
  assert.equal(got["Other sheet"].names._FilterDatabase, "'Other sheet'!$A$1:$B$2");
});

test("streaming: autoFilter written at commit, read back by both readers", async () => {
  const w = new WorkbookWriter();
  const done = new Response(w.readable).arrayBuffer();
  const s = await w.addSheet("Big");
  await s.addRow(["n", "sq"]);
  for (let i = 1; i <= 3000; i++) await s.addRow([i, i * i]);
  s.sheet.autoFilter = { ref: "A1:B3001", columns: [{ colId: 1, criteria: { type: "custom", filters: [{ operator: "greaterThan", val: "100" }] } }] };
  await w.close();
  const bytes = new Uint8Array(await done);
  const wb = await read(bytes);
  assert.deepEqual(plain(wb.sheet("Big")!.autoFilter), plain(s.sheet.autoFilter));
  assert.match(await part(bytes, "xl/workbook.xml"), /_xlnm._FilterDatabase" localSheetId="0" hidden="1">Big!\$A\$1:\$B\$3001</);
  const book = await WorkbookReader.open(bytes);
  for await (const _ of book.rows("Big"));
  assert.deepEqual(plain(book.workbook.sheet("Big")!.autoFilter), plain(wb.sheet("Big")!.autoFilter));
});
