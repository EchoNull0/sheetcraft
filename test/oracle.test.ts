// Cross-check against openpyxl. Set SHEETCRAFT_PYTHON to a Python with openpyxl installed.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, CellError, read, write, type CellValue } from "../src/index.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-"));

interface SpecCell {
  ref: string;
  value?: unknown;
  date?: string;
  formula?: string;
  error?: string;
  fmt?: string;
}
interface Spec {
  date1904?: boolean;
  sheets: { name: string; cells: SpecCell[] }[];
}

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const iso = (d: Date) => d.toISOString().slice(0, 23);

// A spread of awkward values.
function sample(date1904 = false): Spec {
  const strings = ["plain", "한글 텍스트", "emoji 😀👍🏽", " leading", "trailing ", "line\nbreak", "a<b>&c\"'", "_x0041_ literal", "", "tab\there", "x".repeat(32767)];
  const numbers = [0, 1, -1, 0.1, 1 / 3, 1e-10, 1e300, -2.5e-300, 2 ** 53, 123456789.123, 5e-324];
  const dates = ["2024-02-29T13:05:07.250", "1900-01-01T00:00:00.000", "1900-03-01T00:00:00.000", "9999-12-31T00:00:00.000", "2000-01-01T23:59:59.000"];
  const cells: SpecCell[] = [];
  strings.forEach((s, i) => cells.push({ ref: `A${i + 1}`, value: s }));
  numbers.forEach((n, i) => cells.push({ ref: `B${i + 1}`, value: n }));
  dates.forEach((d, i) => cells.push({ ref: `C${i + 1}`, date: d, fmt: "yyyy-mm-dd hh:mm:ss" }));
  cells.push({ ref: "D1", value: true }, { ref: "D2", value: false });
  cells.push({ ref: "E1", value: 0.5, fmt: "0.00%" }, { ref: "E2", value: 1234.5, fmt: "#,##0.000" }, { ref: "E3", value: 7, fmt: '"Qty" 0' });
  cells.push({ ref: "F1", formula: "SUM(B1:B3)" }, { ref: "F2", formula: 'IF(D1,"yes","no")' }, { ref: "F3", formula: "Sheet2!A1&\"<&>\"" });
  cells.push({ ref: "G1", error: "#DIV/0!" }, { ref: "G2", error: "#N/A" });
  cells.push({ ref: "XFD1048576", value: "far corner" });
  return {
    date1904,
    sheets: [
      { name: "Data", cells: date1904 ? cells.filter((c) => !c.date?.startsWith("1900")) : cells },
      { name: "Sheet2", cells: [{ ref: "A1", value: "s2" }] },
      { name: "공백 있는 시트", cells: [] },
    ],
  };
}

function specToWorkbook(spec: Spec): Workbook {
  const wb = new Workbook();
  wb.date1904 = !!spec.date1904;
  for (const sh of spec.sheets) {
    const ws = wb.addSheet(sh.name);
    for (const c of sh.cells) {
      const cell = ws.cell(c.ref);
      if (c.date) cell.value = new Date(c.date + "Z");
      else if (c.formula) cell.formula = c.formula;
      else if (c.error) cell.value = new CellError(c.error);
      else cell.value = c.value as CellValue;
      if (c.fmt) cell.numFmt = c.fmt;
    }
  }
  return wb;
}

/** Compare a workbook we read against the spec. */
function checkWorkbook(wb: Workbook, spec: Spec) {
  assert.equal(wb.date1904, !!spec.date1904);
  assert.deepEqual(wb.sheets.map((s) => s.name), spec.sheets.map((s) => s.name));
  for (const sh of spec.sheets) {
    const ws = wb.sheet(sh.name)!;
    for (const c of sh.cells) {
      const cell = ws.getCell(c.ref);
      const where = `${sh.name}!${c.ref}`;
      if (c.value === "") {
        assert.ok(cell === undefined || cell.value === "" || cell.value === null, where);
        continue;
      }
      assert.ok(cell, `${where} missing`);
      if (c.date) assert.equal(iso(cell.value as Date), c.date, where);
      else if (c.formula) assert.equal(cell.formula, c.formula, where);
      else if (c.error) assert.equal(String(cell.value), c.error, where);
      else assert.deepEqual(cell.value, c.value, where);
      if (c.fmt) assert.equal(cell.numFmt, c.fmt, where);
    }
  }
}

/** Compare openpyxl's dump of our file against the spec. */
function checkDump(dump: { date1904: boolean; sheets: { name: string; cells: any[] }[] }, spec: Spec) {
  assert.equal(dump.date1904, !!spec.date1904);
  assert.deepEqual(dump.sheets.map((s) => s.name), spec.sheets.map((s) => s.name));
  for (const sh of spec.sheets) {
    const got = new Map(dump.sheets.find((s) => s.name === sh.name)!.cells.map((c) => [c.ref, c]));
    for (const c of sh.cells) {
      const g = got.get(c.ref);
      const where = `${sh.name}!${c.ref}`;
      if (c.value === "") continue; // openpyxl reads an empty shared string as None
      assert.ok(g, `${where} missing in openpyxl`);
      if (c.date) assert.equal(g.value.date, c.date, where);
      else if (c.formula) assert.equal(g.formula, c.formula, where);
      else if (c.error) assert.equal(g.error, c.error, where);
      else assert.deepEqual(g.value, c.value, where);
      if (c.fmt) assert.equal(g.fmt, c.fmt, where);
    }
  }
}

for (const date1904 of [false, true]) {
  const label = date1904 ? " (1904 dates)" : "";
  test(`openpyxl reads what we write${label}`, { skip }, async () => {
    const spec = sample(date1904);
    const file = join(dir, `ours${date1904 ? "-1904" : ""}.xlsx`);
    writeFileSync(file, await write(specToWorkbook(spec)));
    checkDump(JSON.parse(py("dump", file)), spec);
  });

  test(`we read what openpyxl writes${label}`, { skip }, async () => {
    const spec = sample(date1904);
    const specFile = join(dir, `spec${date1904 ? "-1904" : ""}.json`);
    const file = join(dir, `theirs${date1904 ? "-1904" : ""}.xlsx`);
    writeFileSync(specFile, JSON.stringify(spec));
    py("make", specFile, file);
    // openpyxl writes "_x0041_" without escaping it, so Excel (and we) read it as "A".
    for (const c of spec.sheets[0].cells) if (c.value === "_x0041_ literal") c.value = "A literal";
    checkWorkbook(await read(readFileSync(file)), spec);
  });
}
