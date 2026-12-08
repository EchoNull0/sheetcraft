// Merged cells, column widths, row heights, frozen panes, hyperlinks and defined names.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write, decodeAddress, encodeAddress, type DefinedName } from "../src/index.js";
import { readZip } from "../src/zip.js";

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-layout-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

interface SheetSpec {
  name: string;
  cells: { ref: string; value: string | number }[];
  merges: string[];
  columns: Record<string, { width?: number; hidden?: boolean }>;
  rows: Record<string, { height?: number; hidden?: boolean }>;
  freeze: string | null; // openpyxl's form: top-left unfrozen cell
  links: Record<string, { link: string; tooltip?: string }>;
}

const SPEC: { sheets: SheetSpec[]; names: DefinedName[] } = {
  sheets: [
    {
      name: "Layout",
      cells: [
        { ref: "A1", value: "Title across A-C" },
        { ref: "B2", value: 1 },
        { ref: "B3", value: "tall merge" },
        { ref: "A7", value: "query" },
        { ref: "A8", value: "mail" },
        { ref: "A9", value: "inside" },
        { ref: "A10", value: "fragment" },
      ],
      merges: ["A1:C1", "B3:B5"],
      columns: { B: { width: 20 }, C: { hidden: true }, D: { width: 12.5 }, E: { width: 12.5 }, F: { width: 12.5 }, H: { width: 12.5 } },
      rows: { "2": { height: 30 }, "4": { hidden: true }, "12": { height: 40 } },
      freeze: "B2",
      links: {
        A7: { link: "https://example.com/a?b=1&c=2", tooltip: "Example & <co>" },
        A8: { link: "mailto:someone@example.com" },
        A9: { link: "#'Other sheet'!B2" },
        A10: { link: "https://example.com/page#sec" },
      },
    },
    {
      name: "Other sheet",
      cells: [{ ref: "A1", value: "x" }],
      merges: [],
      columns: {},
      rows: {},
      freeze: "A3",
      links: {},
    },
    { name: "Cols", cells: [], merges: [], columns: {}, rows: {}, freeze: "C1", links: {} },
  ],
  names: [
    { name: "Total", ref: "Layout!$B$2:$B$5" },
    { name: "Rate", ref: "0.08", comment: "VAT" },
    { name: "Hidden_one", ref: "Layout!$A$1", hidden: true },
    { name: "Local", ref: "'Other sheet'!$A$1", sheet: "Other sheet" },
    { name: "_xlnm.Print_Area", ref: "Layout!$A$1:$F$12", sheet: "Layout" },
  ],
};

/** A hidden column's width is not meaningful and writers fill one in (openpyxl 13, us 8.43); compare without it. */
const hiddenNoWidth = (cols: Record<string, any>, spec: SheetSpec["columns"]) =>
  Object.fromEntries(Object.entries(cols).map(([k, v]) => [k, spec[k]?.hidden && spec[k]?.width === undefined ? { hidden: v.hidden } : v]));

const freezeToObj = (tl: string | null) => {
  if (!tl) return undefined;
  const { row, col } = decodeAddress(tl);
  return { rows: row - 1, cols: col - 1 };
};

function build(): Workbook {
  const wb = new Workbook();
  for (const sh of SPEC.sheets) {
    const ws = wb.addSheet(sh.name);
    for (const c of sh.cells) ws.set(c.ref, c.value);
    for (const m of sh.merges) ws.merge(m);
    for (const [letter, info] of Object.entries(sh.columns)) Object.assign(ws.column(letter), info);
    for (const [n, info] of Object.entries(sh.rows)) Object.assign(ws.row(Number(n)), info);
    ws.freeze = freezeToObj(sh.freeze);
    for (const [ref, l] of Object.entries(sh.links)) {
      const cell = ws.cell(ref);
      cell.hyperlink = l.link;
      if (l.tooltip) cell.hyperlinkTooltip = l.tooltip;
    }
  }
  wb.names.push(...SPEC.names.map((n) => ({ ...n })));
  return wb;
}

function checkWorkbook(wb: Workbook) {
  for (const sh of SPEC.sheets) {
    const ws = wb.sheet(sh.name)!;
    const where = sh.name;
    assert.deepEqual([...ws.merges].sort(), [...sh.merges].sort(), `${where} merges`);
    const cols: Record<string, unknown> = {};
    for (const [n, c] of ws.columns) cols[encodeAddress(1, n).replace(/\d+$/, "")] = c;
    assert.deepEqual(hiddenNoWidth(cols, sh.columns), sh.columns, `${where} columns`);
    assert.deepEqual(Object.fromEntries([...ws.rows].map(([n, r]) => [String(n), r])), sh.rows, `${where} rows`);
    assert.deepEqual(ws.freeze, freezeToObj(sh.freeze), `${where} freeze`);
    const links: Record<string, unknown> = {};
    for (const c of ws.cells()) if (c.hyperlink) links[c.address] = c.hyperlinkTooltip ? { link: c.hyperlink, tooltip: c.hyperlinkTooltip } : { link: c.hyperlink };
    assert.deepEqual(links, sh.links, `${where} links`);
  }
  const sortNames = (a: DefinedName[]) => [...a].sort((x, y) => (x.name + (x.sheet ?? "")).localeCompare(y.name + (y.sheet ?? "")));
  assert.deepEqual(sortNames(wb.names), sortNames(SPEC.names), "names");
}

test("layout survives our own round trip", async () => {
  checkWorkbook(await read(await write(build())));
});

test("neighbouring columns with the same width share one <col>", async () => {
  const files = await readZip(await write(build()));
  const xml = new TextDecoder().decode(files.get("xl/worksheets/sheet1.xml")!);
  assert.match(xml, /<col min="4" max="6" width="12.5" customWidth="1"\/><col min="8" max="8" width="12.5" customWidth="1"\/>/);
  assert.match(xml, /<row r="12" ht="40" customHeight="1"><\/row>/, "row with height but no cells");
  const rels = new TextDecoder().decode(files.get("xl/worksheets/_rels/sheet1.xml.rels")!);
  assert.match(rels, /Target="https:\/\/example.com\/a\?b=1&amp;c=2" TargetMode="External"/);
});

test("merge, names and sheet removal rules", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet("A");
  ws.merge("C3:A1");
  assert.deepEqual(ws.merges, ["A1:C3"], "range normalised");
  assert.throws(() => ws.merge("B2:D4"), /overlaps/);
  assert.throws(() => ws.merge("E5"), /single cell/);
  assert.equal(ws.unmerge("B2"), true);
  assert.equal(ws.unmerge("B2"), false);
  assert.throws(() => ws.column("XFE"));
  assert.throws(() => ws.row(0));

  wb.addSheet("B");
  wb.names.push({ name: "OnB", ref: "B!$A$1", sheet: "B" }, { name: "Global", ref: "1" });
  wb.removeSheet("b");
  assert.deepEqual(wb.names.map((n) => n.name), ["Global"], "local names go with their sheet");

  for (const bad of ["A1", "1abc", "has space", "R"]) {
    const w = new Workbook();
    w.addSheet();
    w.names.push({ name: bad, ref: "1" });
    await assert.rejects(write(w), /bad defined name/, bad);
  }
  const dup = new Workbook();
  dup.addSheet();
  dup.names.push({ name: "x", ref: "1" }, { name: "X", ref: "2" });
  await assert.rejects(write(dup), /duplicate/);
  const ok = new Workbook();
  ok.addSheet("S");
  ok.names.push({ name: "x", ref: "1" }, { name: "x", ref: "2", sheet: "S" });
  await write(ok); // same name in different scopes is fine

  const fr = new Workbook();
  fr.addSheet().freeze = { rows: -1, cols: 0 };
  await assert.rejects(write(fr), /bad freeze/);
});

test("openpyxl reads the layout we write", { skip }, async () => {
  const file = join(dir, "ours.xlsx");
  writeFileSync(file, await write(build()));
  const dump = JSON.parse(py("dump", file));
  for (const sh of SPEC.sheets) {
    const got = dump.sheets.find((s: any) => s.name === sh.name);
    assert.deepEqual(got.merges, [...sh.merges].sort(), `${sh.name} merges`);
    assert.deepEqual(hiddenNoWidth(got.columns, sh.columns), sh.columns, `${sh.name} columns`);
    assert.deepEqual(got.rows, sh.rows, `${sh.name} rows`);
    assert.equal(got.freeze, sh.freeze, `${sh.name} freeze`);
    assert.deepEqual(got.links, sh.links, `${sh.name} links`);
  }
  const key = (n: any) => n.name + (n.sheet ?? "");
  assert.deepEqual([...dump.names].sort((a, b) => key(a).localeCompare(key(b))), [...SPEC.names].sort((a, b) => key(a).localeCompare(key(b))));
});

test("we read the layout openpyxl writes", { skip }, async () => {
  const specFile = join(dir, "spec.json");
  const file = join(dir, "theirs.xlsx");
  writeFileSync(specFile, JSON.stringify(SPEC));
  py("make", specFile, file);
  checkWorkbook(await read(readFileSync(file)));
});
