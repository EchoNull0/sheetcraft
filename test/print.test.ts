// Print area and print titles.
import { test } from "node:test";
import assert from "node:assert/strict";
import { Workbook, read, write } from "../src/index.js";
import { readZip } from "../src/zip.js";

const dec = new TextDecoder();

async function bookXml(bytes: Uint8Array): Promise<string> {
  return dec.decode((await readZip(bytes)).get("xl/workbook.xml")!);
}

test("print area and titles round trip as sheet-local names", async () => {
  const wb = new Workbook();
  wb.addSheet("A").cell("A1").value = 1;
  const ws = wb.addSheet("My Data");
  ws.cell("A1").value = 1;
  ws.printArea = ["a1:f40", "H1:H5"];
  ws.printTitles = { rows: "1:2", columns: "a:b" };
  assert.deepEqual(ws.printArea, ["A1:F40", "H1:H5"]);
  assert.deepEqual(ws.printTitles, { rows: "1:2", columns: "A:B" });
  const bytes = await write(wb);
  const xml = await bookXml(bytes);
  assert.match(xml, /<definedName name="_xlnm.Print_Area" localSheetId="1">'My Data'!\$A\$1:\$F\$40,'My Data'!\$H\$1:\$H\$5<\/definedName>/);
  assert.match(xml, /<definedName name="_xlnm.Print_Titles" localSheetId="1">'My Data'!\$A:\$B,'My Data'!\$1:\$2<\/definedName>/);
  const back = await read(bytes);
  const b = back.sheet("My Data")!;
  assert.deepEqual(b.printArea, ["A1:F40", "H1:H5"]);
  assert.deepEqual(b.printTitles, { rows: "1:2", columns: "A:B" });
  assert.equal(back.sheet("A")!.printArea, undefined);
  assert.equal(back.sheet("A")!.printTitles, undefined);
});

test("only rows, a single string, and clearing", () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.printArea = "B2:C3";
  ws.printTitles = { rows: "$3:$3" };
  assert.deepEqual(ws.printArea, ["B2:C3"]);
  assert.deepEqual(ws.printTitles, { rows: "3:3" });
  ws.printArea = undefined;
  ws.printTitles = {};
  assert.equal(wb.names.length, 0);
  assert.equal(ws.printArea, undefined);
});

test("bad values are errors", () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  assert.throws(() => (ws.printArea = "nonsense"), /bad print area/);
  assert.throws(() => (ws.printTitles = { rows: "5:2" }), /bad print title rows/);
  assert.throws(() => (ws.printTitles = { columns: "B:A" }), /bad print title columns/);
  assert.throws(() => (ws.printTitles = { rows: "0:1" }), /bad print title rows/);
});

test("names follow row insertion and sheet removal", () => {
  const wb = new Workbook();
  const ws = wb.addSheet("S");
  ws.printArea = "A1:C10";
  ws.printTitles = { rows: "1:1" };
  ws.insertRows(1, 2);
  assert.deepEqual(ws.printArea, ["A3:C12"]);
  assert.deepEqual(ws.printTitles, { rows: "3:3" });
  wb.removeSheet("S");
  assert.equal(wb.names.length, 0);
});

test("a file's own print names are read; other sheets' references are ignored", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("Q'x");
  ws.cell("A1").value = 1;
  ws.printArea = "A1:B2";
  const back = await read(await write(wb));
  assert.deepEqual(back.sheet("Q'x")!.printArea, ["A1:B2"]);
  back.names.find((n) => n.name === "_xlnm.Print_Area")!.ref = "Other!$A$1:$B$2";
  assert.equal(back.sheet("Q'x")!.printArea, undefined);
});
