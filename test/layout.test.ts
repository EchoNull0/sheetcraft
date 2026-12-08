// Merged cells, column widths, row heights, frozen panes, hyperlinks and defined names.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write, decodeAddress, decodeRange, encodeAddress, listFormula, type DataValidation, type Note, type DefinedName } from "../src/index.js";
import { readZip, writeZip } from "../src/zip.js";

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
  columns: Record<string, { width?: number; hidden?: boolean; outlineLevel?: number; collapsed?: boolean }>;
  rows: Record<string, { height?: number; hidden?: boolean; outlineLevel?: number; collapsed?: boolean }>;
  freeze: string | null; // openpyxl's form: top-left unfrozen cell
  links: Record<string, { link: string; tooltip?: string; range?: string }>;
  validations: DataValidation[];
  notes: Record<string, Note>;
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
        A11: { link: "#'Other sheet'!A1", range: "A11:C12" },
      },
      validations: [
        {
          ref: "D2:D20 F2", type: "list", formula1: '"Yes,No,\"Maybe\""', allowBlank: true,
          showInputMessage: true, promptTitle: "Pick", prompt: "Yes or no & <more>",
          showErrorMessage: true, errorStyle: "warning", errorTitle: "Hmm", error: "Not in the list",
        },
        { ref: "E2:E20", type: "whole", formula1: "1", formula2: "10", showErrorMessage: true },
        { ref: "G2", type: "decimal", operator: "greaterThanOrEqual", formula1: "0.5" },
        { ref: "H2:H5", type: "date", operator: "lessThan", formula1: "DATE(2027,1,1)", errorStyle: "information" },
        { ref: "I2", type: "textLength", operator: "notBetween", formula1: "3", formula2: "5" },
        { ref: "J2", type: "custom", formula1: "AND(J2>0,J2<B2)" },
        { ref: "K2", type: "any", showInputMessage: true, prompt: "Just a hint" },
        { ref: "L2", type: "list", formula1: "$A$7:$A$10", hideDropDown: true },
        { ref: "M2", type: "time", operator: "greaterThan", formula1: "0.5" },
      ],
      notes: {
        B2: { text: "Ann:\nchecked & <ok>", author: "Ann" },
        A1: { text: "  spaces kept  ", author: "Bob" },
        Z30: { text: "note on an empty cell", author: "Ann" },
        C3: { text: "no author" },
        D4: { text: "한글 메모" },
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
      validations: [{ ref: "B1:B3", type: "list", formula1: "Layout!$A$7:$A$10" }],
      notes: { A1: { text: "second sheet", author: "Cy" } },
    },
    {
      name: "Cols",
      cells: [{ ref: "A6", value: "total" }],
      merges: [],
      // Two-level groups: B:D grouped with C:D collapsed under E; rows 2-4 with 3-4 collapsed under row 5.
      columns: {
        B: { outlineLevel: 1 }, C: { outlineLevel: 2, hidden: true }, D: { outlineLevel: 2, hidden: true },
        E: { outlineLevel: 1, collapsed: true }, G: { width: 15, outlineLevel: 1 }, H: { width: 15, outlineLevel: 2 },
      },
      rows: {
        "2": { outlineLevel: 1 }, "3": { outlineLevel: 2, hidden: true }, "4": { outlineLevel: 2, hidden: true },
        "5": { outlineLevel: 1, collapsed: true }, "8": { height: 20, outlineLevel: 3 },
      },
      freeze: "C1",
      links: {},
      validations: [],
      notes: {},
    },
  ],
  names: [
    { name: "Total", ref: "Layout!$B$2:$B$5" },
    { name: "Rate", ref: "0.08", comment: "VAT" },
    { name: "Hidden_one", ref: "Layout!$A$1", hidden: true },
    { name: "Local", ref: "'Other sheet'!$A$1", sheet: "Other sheet" },
    { name: "_xlnm.Print_Area", ref: "Layout!$A$1:$F$12", sheet: "Layout" },
  ],
};

/**
 * A column without a custom width still needs one in the file, and writers fill one in (openpyxl 13,
 * us 8.43) that openpyxl then reports; compare without it where the spec set none.
 */
const specWidthOnly = (cols: Record<string, any>, spec: SheetSpec["columns"]) =>
  Object.fromEntries(
    Object.entries(cols).map(([k, v]) => {
      if (spec[k]?.width !== undefined) return [k, v];
      const { width: _, ...rest } = v;
      return [k, rest];
    }),
  );

const freezeToObj = (tl: string | null) => {
  if (!tl) return undefined;
  const { row, col } = decodeAddress(tl);
  return { rows: row - 1, cols: col - 1 };
};

/** openpyxl keeps a validation's ranges in a set, so their order is not stable. */
const sortRefs = (vs: DataValidation[]) => vs.map((v) => ({ ...v, ref: v.ref.split(" ").sort().join(" ") }));

/**
 * openpyxl has no range hyperlinks: it writes them for one cell and reads them back scattered over
 * cells. Compare everything else with it; our own round trip and LibreOffice cover ranges.
 */
function dropRangeLinks(links: Record<string, any>, spec: SheetSpec["links"]) {
  const ranges = Object.values(spec).flatMap((l) => (l.range ? [decodeRange(l.range)] : []));
  return Object.fromEntries(
    Object.entries(links).filter(([ref]) => {
      const { row, col } = decodeAddress(ref);
      return !ranges.some((r) => row >= r.top && row <= r.bottom && col >= r.left && col <= r.right);
    }),
  );
}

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
      if (l.range) cell.hyperlinkRange = l.range;
    }
    ws.validations.push(...sh.validations.map((v) => ({ ...v })));
    for (const [ref, n] of Object.entries(sh.notes)) ws.cell(ref).note = { ...n };
  }
  wb.names.push(...SPEC.names.map((n) => ({ ...n })));
  return wb;
}

function checkWorkbook(wb: Workbook, fromOpenpyxl = false) {
  for (const sh of SPEC.sheets) {
    const ws = wb.sheet(sh.name)!;
    const where = sh.name;
    assert.deepEqual([...ws.merges].sort(), [...sh.merges].sort(), `${where} merges`);
    const cols: Record<string, unknown> = {};
    for (const [n, c] of ws.columns) cols[encodeAddress(1, n).replace(/\d+$/, "")] = c;
    assert.deepEqual(specWidthOnly(cols, sh.columns), sh.columns, `${where} columns`);
    assert.deepEqual(Object.fromEntries([...ws.rows].map(([n, r]) => [String(n), r])), sh.rows, `${where} rows`);
    assert.deepEqual(ws.freeze, freezeToObj(sh.freeze), `${where} freeze`);
    const links: Record<string, unknown> = {};
    for (const c of ws.cells())
      if (c.hyperlink)
        links[c.address] = { link: c.hyperlink, ...(c.hyperlinkTooltip && { tooltip: c.hyperlinkTooltip }), ...(c.hyperlinkRange && { range: c.hyperlinkRange }) };
    if (fromOpenpyxl) assert.deepEqual(dropRangeLinks(links, sh.links), dropRangeLinks(sh.links, sh.links), `${where} links`);
    else assert.deepEqual(links, sh.links, `${where} links`);
    assert.deepEqual(sortRefs(ws.validations), sortRefs(sh.validations), `${where} validations`);
    const notes: Record<string, Note> = {};
    for (const c of ws.cells()) if (c.note) notes[c.address] = c.note;
    assert.deepEqual(notes, sh.notes, `${where} notes`);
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

  const hr = new Workbook();
  const hc = hr.addSheet().cell("B2");
  hc.hyperlink = "https://example.com";
  for (const bad of ["A1:C3", "A2:C2", "B1:B3"]) {
    hc.hyperlinkRange = bad;
    await assert.rejects(write(hr), /must start at this cell/, bad);
  }
  hc.hyperlinkRange = "B2";
  assert.equal((await read(await write(hr))).sheet(0)!.getCell("B2")!.hyperlinkRange, undefined, "one-cell range is no range");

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
    assert.deepEqual(specWidthOnly(got.columns, sh.columns), sh.columns, `${sh.name} columns`);
    assert.deepEqual(got.rows, sh.rows, `${sh.name} rows`);
    assert.equal(got.freeze, sh.freeze, `${sh.name} freeze`);
    assert.deepEqual(dropRangeLinks(got.links, sh.links), dropRangeLinks(sh.links, sh.links), `${sh.name} links`);
    assert.deepEqual(sortRefs(got.validations), sortRefs(sh.validations), `${sh.name} validations`);
    assert.deepEqual(got.notes, sh.notes, `${sh.name} notes`);
  }
  const key = (n: any) => n.name + (n.sheet ?? "");
  assert.deepEqual([...dump.names].sort((a, b) => key(a).localeCompare(key(b))), [...SPEC.names].sort((a, b) => key(a).localeCompare(key(b))));
});

test("we read the layout openpyxl writes", { skip }, async () => {
  const specFile = join(dir, "spec.json");
  const file = join(dir, "theirs.xlsx");
  writeFileSync(specFile, JSON.stringify(SPEC));
  py("make", specFile, file);
  checkWorkbook(await read(readFileSync(file)), true);
});

test("data validation checks and helpers", async () => {
  assert.equal(listFormula(["Yes", 'Say "hi"']), '"Yes,Say ""hi"""');
  assert.throws(() => listFormula(["a,b"]), /commas/);
  assert.throws(() => listFormula([]), /at least one/);
  assert.throws(() => listFormula(["x".repeat(256)]), /255/);
  listFormula(["x".repeat(255)]);

  const bad: [Partial<DataValidation>, RegExp][] = [
    [{ ref: "A0" }, /bad data validation range/],
    [{ ref: " " }, /bad data validation range/],
    [{ type: "nope" as any }, /unknown type/],
    [{ type: "whole", formula1: "1", operator: "about" as any }, /unknown operator/],
    [{ errorStyle: "loud" as any }, /unknown errorStyle/],
    [{ type: "list" }, /formula1 is required/],
    [{ type: "whole", formula1: "1" }, /formula2 is required for between/],
    [{ type: "date", formula1: "1", operator: "notBetween" }, /formula2 is required for notBetween/],
    [{ promptTitle: "x".repeat(33) }, /promptTitle longer than 32/],
    [{ error: "x".repeat(256) }, /error longer than 255/],
    [{ type: "custom", formula1: "x".repeat(256) }, /formula1 longer than 255/],
  ];
  for (const [v, re] of bad) {
    const wb = new Workbook();
    wb.addSheet().validations.push({ ref: "A1", type: "any", ...v } as DataValidation);
    await assert.rejects(write(wb), re, JSON.stringify(v));
  }

  // Fine: one-sided comparison, leading "=", ranges written loosely.
  const wb = new Workbook();
  const ws = wb.addSheet();
  ws.validations.push(
    { ref: "b2:a1  C3", type: "whole", operator: "lessThan", formula1: "=10" },
    { ref: "D1", type: "list", formula1: listFormula(["a", "b"]) },
  );
  const back = (await read(await write(wb))).sheet(0)!;
  assert.deepEqual(back.validations, [
    { ref: "A1:B2 C3", type: "whole", operator: "lessThan", formula1: "10" },
    { ref: "D1", type: "list", formula1: '"a,b"' },
  ]);
});

test("we read the Excel 2010 extLst copy of data validations", async () => {
  const wb = new Workbook();
  wb.addSheet("S").set("A1", 1);
  wb.addSheet("Lists");
  const files = await readZip(await write(wb));
  const path = "xl/worksheets/sheet1.xml";
  const ext =
    '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
    '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
    '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1">' +
    "<x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>B2:B9 D1</xm:sqref>" +
    "</x14:dataValidation></x14:dataValidations></ext></extLst>";
  const xml = new TextDecoder().decode(files.get(path)!).replace("</worksheet>", ext + "</worksheet>");
  files.set(path, new TextEncoder().encode(xml));
  const { writeZip } = await import("../src/zip.js");
  const patched = await writeZip([...files].map(([name, data]) => ({ name, data })));
  assert.deepEqual((await read(patched)).sheet("S")!.validations, [
    { ref: "B2:B9 D1", type: "list", formula1: "Lists!$A$1:$A$3", allowBlank: true, showInputMessage: true, showErrorMessage: true },
  ]);
});

test("notes: each sheet gets its own comments part, drawing and shape id block", async () => {
  const files = await readZip(await write(build()));
  const td = new TextDecoder();
  const get = (p: string) => td.decode(files.get(p)!);
  assert.match(get("[Content_Types].xml"), /<Default Extension="vml"/);
  assert.match(get("[Content_Types].xml"), /PartName="\/xl\/comments1.xml"[^>]*comments\+xml.*PartName="\/xl\/comments2.xml"/);
  assert.ok(!files.has("xl/comments3.xml"), "sheet without notes has no comments part");
  // External links take rId1-3 on sheet 1, so notes follow.
  const rels = get("xl/worksheets/_rels/sheet1.xml.rels");
  assert.match(rels, /Id="rId4" Type="[^"]*\/comments" Target="..\/comments1.xml"/);
  assert.match(rels, /Id="rId5" Type="[^"]*\/vmlDrawing" Target="..\/drawings\/vmlDrawing1.vml"/);
  assert.match(get("xl/worksheets/sheet1.xml"), /<legacyDrawing r:id="rId5"\/><\/worksheet>/);
  assert.match(get("xl/worksheets/_rels/sheet2.xml.rels"), /Id="rId1" Type="[^"]*\/comments"/);
  const vml1 = get("xl/drawings/vmlDrawing1.vml"), vml2 = get("xl/drawings/vmlDrawing2.vml");
  assert.match(vml1, /<o:idmap v:ext="edit" data="1"\/>/);
  assert.match(vml2, /<o:idmap v:ext="edit" data="2"\/>/);
  assert.match(vml2, /id="_x0000_s2049"/);
  assert.equal(vml1.match(/<v:shape /g)!.length, 5);
  // Z30 is row 29, column 25 counting from 0.
  assert.match(vml1, /<x:Row>29<\/x:Row><x:Column>25<\/x:Column>/);
  // Excel and others may trim edge spaces unless told to keep them.
  assert.match(get("xl/comments1.xml"), /<t xml:space="preserve">  spaces kept  <\/t>/);
  // Authors are listed once each, "" for a note without one.
  assert.match(get("xl/comments1.xml"), /<authors><author>Bob<\/author><author>Ann<\/author><author><\/author><\/authors>/);

  // Text that looks like Excel's _xHHHH_ escape survives (openpyxl does not handle these, so only checked here).
  const esc = new Workbook();
  esc.addSheet().cell("A1").note = { text: "_x0041_ and tab\t", author: "_x0042_" };
  assert.deepEqual((await read(await write(esc))).sheet(0)!.getCell("A1")!.note, { text: "_x0041_ and tab\t", author: "_x0042_" });

  const wb = new Workbook();
  wb.addSheet().cell("A1").note = { text: "x".repeat(32768) };
  await assert.rejects(write(wb), /note longer than 32767/);
});

test("outline depth goes in sheetFormatPr, keeping the source's other settings", async () => {
  const dec = new TextDecoder(), enc = new TextEncoder();
  const files = await readZip(await write(build()));
  const cols = dec.decode(files.get("xl/worksheets/sheet3.xml")!);
  assert.match(cols, /<sheetFormatPr defaultRowHeight="15" outlineLevelRow="3" outlineLevelCol="2"\/><cols>/);
  assert.match(cols, /<col min="3" max="4" width="8.43" hidden="1" outlineLevel="2"\/>/, "same group shares a <col>");
  assert.match(cols, /<row r="5" outlineLevel="1" collapsed="1">/);
  assert.doesNotMatch(dec.decode(files.get("xl/worksheets/sheet1.xml")!), /sheetFormatPr/, "no outline, no source: none");

  // A source sheet with its own sheetFormatPr: other attributes stay, depths follow the model.
  const patched = cols
    .replace("<worksheet ", '<worksheet xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" ')
    .replace(/<sheetFormatPr[^>]*\/>/, '<sheetFormatPr baseColWidth="10" defaultRowHeight="16" outlineLevelRow="7" x14ac:dyDescent="0.2"/>')
    .replace(/(<row r="8"[^>]*outlineLevel=")3"/, '$19"');
  assert.match(patched, /<row r="8"[^>]*outlineLevel="9"/);
  files.set("xl/worksheets/sheet3.xml", enc.encode(patched));
  const wb = await read(await writeZip([...files].map(([name, data]) => ({ name, data }))));
  assert.deepEqual(wb.sheet("Cols")!.rows.get(8), { height: 20 }, "level outside 1-7 is ignored");
  const sheet3 = async () => dec.decode((await readZip(await write(wb))).get("xl/worksheets/sheet3.xml")!);
  for (const r of wb.sheet("Cols")!.rows.values()) delete r.outlineLevel;
  const out = await sheet3();
  assert.match(out, /<sheetFormatPr baseColWidth="10" defaultRowHeight="16" x14ac:dyDescent="0.2" outlineLevelCol="2"\/>/);
  assert.equal(out.match(/<sheetFormatPr/g)!.length, 1);
  for (const c of wb.sheet("Cols")!.columns.values()) delete c.outlineLevel;
  assert.match(await sheet3(), /<sheetFormatPr baseColWidth="10" defaultRowHeight="16" x14ac:dyDescent="0.2"\/>/, "kept with no outline");

  for (const bad of [8, -1, 1.5]) {
    const w = new Workbook();
    w.addSheet().row(2).outlineLevel = bad;
    await assert.rejects(write(w), /bad row outline level/, String(bad));
    const c = new Workbook();
    c.addSheet().column("B").outlineLevel = bad;
    await assert.rejects(write(c), /bad column outline level/, String(bad));
  }
});
