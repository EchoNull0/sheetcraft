// Run the same streaming program against exceljs's stream.xlsx.WorkbookWriter and sheetcraft's, then
// read the files back with exceljs, sheetcraft and (when SHEETCRAFT_PYTHON is set) openpyxl.
// Usage: npm install --no-save exceljs@4.4.0 && npm run build && node test/exceljs-stream-parity.mjs
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync, createWriteStream } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { createRequire } from "node:module";
import { PassThrough } from "node:stream";
import * as ours from "../dist/src/exceljs.js";
import { json, tidy, fontTidy, readTidy, readValue } from "./parity-tools.mjs";

const require = createRequire(process.env.EXCELJS_DIR ? join(process.env.EXCELJS_DIR, "x.js") : import.meta.url);
const theirs = require("exceljs");
const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "oracle.py");
const dir = process.env.PARITY_DIR ?? mkdtempSync(join(tmpdir(), "sheetcraft-stream-parity-"));
let failures = 0;

const ROWS = 2600;
const when = new Date(Date.UTC(2024, 4, 17, 0, 0, 0));

/** What a streaming exceljs program does. Returns once the workbook is committed. */
async function build(lib, options) {
  const wb = new lib.stream.xlsx.WorkbookWriter({ ...options, created: when, modified: when });
  wb.title = "Stream";
  const data = wb.addWorksheet("Data", { views: [{ state: "frozen", ySplit: 1 }] });
  // a second sheet added now and written to before the first is done
  const later = wb.addWorksheet("Later", { state: "hidden" });
  later.getCell("A1").value = "first";
  data.columns = [
    { header: "Id", key: "id", width: 8 },
    { header: "Name", key: "name", width: 20, style: { font: { italic: true } } },
    { header: "When", key: "when", width: 12 },
    { header: "Amount", key: "amount", style: { numFmt: "#,##0.00" } },
    { header: "Ok", key: "ok" },
  ];
  data.getRow(1).font = { bold: true };
  data.getRow(1).commit();
  for (let i = 1; i <= ROWS; i++) {
    const row = data.addRow({ id: i, name: `name ${i % 37}`, when: new Date(Date.UTC(2024, 0, 1 + (i % 400))), amount: i * 1.25, ok: i % 3 === 0 });
    if (i % 500 === 0) {
      row.height = 30;
      row.getCell(6).value = { formula: `A${row.number}*2`, result: i * 2 };
      row.getCell(7).value = { text: "link", hyperlink: `https://example.com/${i}` };
      row.getCell(8).value = { richText: [{ text: "rich " }, { text: "bold", font: { bold: true } }] };
      row.getCell(9).value = { error: "#N/A" };
      row.getCell(2).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFFF00" } };
      row.getCell(2).border = { bottom: { style: "thin", color: { argb: "FF0000FF" } } };
      row.getCell(5).alignment = { horizontal: "center" };
      row.getCell(1).note = `note ${i}`;
    }
    if (i === 40) row.hidden = true;
    if (i % 7 === 0 && i < 100) row.getCell(10).value = "sparse";
    if (i === 70) {
      row.getCell(11).value = "merged";
      data.mergeCells(row.number, 11, row.number + 2, 12);
    }
    if (i === 90) data.getCell(`M${row.number}`).dataValidation = { type: "list", allowBlank: true, formulae: ['"a,b,c"'] };
    // commit some rows one by one, and others a block at a time
    if (i < 1000 || i % 50 === 0) row.commit();
  }
  // exceljs fails on conditional formats without useStyles (its stand-in style table has no dxfs)
  if (options.useStyles) data.addConditionalFormatting({ ref: `D2:D${ROWS + 1}`, rules: [{ type: "cellIs", operator: "greaterThan", formulae: [3000], style: { font: { color: { argb: "FFFF0000" } } } }] });
  data.commit();
  for (let i = 2; i <= 30; i++) later.addRow([i, `later ${i}`]).commit();
  later.getCell("C40").value = 1.5;
  await wb.commit();
  return wb;
}

/** A file read back with the (in-memory) exceljs API of `lib`. */
async function probe(lib, file) {
  const wb = new lib.Workbook();
  await wb.xlsx.readFile(file);
  const out = { sheets: wb.worksheets.map((w) => [w.name, w.state]), title: wb.title, creator: wb.creator, created: json(wb.created) };
  wb.eachSheet((ws) => {
    const p = (out[ws.name] = {});
    p.counts = [ws.rowCount, ws.actualRowCount, ws.columnCount];
    p.views = (ws.views ?? []).filter((v) => v.state === "frozen").map((v) => [v.xSplit ?? 0, v.ySplit ?? 0]);
    p.columns = ws.columns.map((c) => [c.number, c.width]);
    p.rows = [];
    ws.eachRow((row, n) => {
      const styles = [];
      row.eachCell((c, col) => {
        const s = readTidy({ font: c.font, fill: c.fill, border: c.border, alignment: c.alignment });
        if (s || (c.numFmt && c.numFmt !== "General")) styles.push([col, s, c.numFmt]);
      });
      p.rows.push([n, json(row.values.map((v, i) => readValue(v, row.getCell(i)))), row.height, row.hidden, json(styles)]);
    });
    p.notes = [];
    ws.eachRow((row) => row.eachCell((c) => c.note && p.notes.push([c.address, typeof c.note === "string" ? c.note : c.note.texts.map((t) => t.text).join("")])));
    p.validation = json(ws.getCell("M91").dataValidation);
    p.merged = [ws.getCell("K71").isMerged, ws.getCell("L73").master.address];
    p.cf = json(tidy(ws.conditionalFormattings?.map((f) => ({ ref: f.ref, rules: f.rules.map(({ priority, ...r }) => ({ ...r, style: readTidy(r.style) })) }))));
  });
  return out;
}

function compare(label, a, b, expected = []) {
  const diffs = [];
  const walk = (x, y, path) => {
    if (json(x) === json(y)) return;
    if (expected.some((e) => path.startsWith(e))) return;
    if (x && y && typeof x === "object" && typeof y === "object" && !Array.isArray(x)) {
      for (const k of new Set([...Object.keys(x), ...Object.keys(y)])) walk(x[k], y[k], `${path}.${k}`);
    } else if (Array.isArray(x) && Array.isArray(y) && x.length === y.length) {
      x.forEach((v, i) => walk(v, y[i], `${path}[${i}]`));
    } else diffs.push(`${path}: exceljs ${json(x)} | sheetcraft ${json(y)}`);
  };
  walk(a, b, "");
  if (diffs.length) {
    failures++;
    console.error(`✗ ${label}\n  ${diffs.slice(0, 20).join("\n  ")}${diffs.length > 20 ? `\n  … ${diffs.length - 20} more` : ""}`);
  } else console.log(`✓ ${label}`);
}

const dump = (f) => {
  const r = spawnSync(PY, ["-I", ORACLE, "dump", f], { encoding: "utf8", maxBuffer: 1 << 28 });
  if (r.status !== 0) throw new Error(r.stderr);
  const d = JSON.parse(r.stdout);
  delete d.namedStyles;
  for (const sh of d.sheets) {
    sh.cells = Object.fromEntries(
      sh.cells.map((c) => {
        if (c.style?.font) {
          const font = fontTidy(c.style.font);
          if (font) c.style.font = font;
          else delete c.style.font;
          if (!Object.keys(c.style).length) delete c.style;
        }
        return [c.ref, c];
      }),
    );
    for (const n of Object.values(sh.notes ?? {})) delete n.author;
  }
  d.sheets = Object.fromEntries(d.sheets.map((sh) => [sh.name, sh]));
  return d;
};

/** Collect what a stream gets, as a Node writable stream would pass it on. */
function collector() {
  const s = new PassThrough();
  const parts = [];
  s.on("data", (c) => parts.push(c));
  return { stream: s, bytes: () => Buffer.concat(parts) };
}

// Known difference: exceljs writes a column with a style (as Amount has) with a width of 9 and the
// style as the column's own; sheetcraft has no column styles yet, so writes neither (its cells, as
// exceljs's, have the style).
const COLUMN_STYLE = [".Data.columns[3]", ".sheets.Data.columns.D"];

for (const [label, options] of [
  ["styles", { useStyles: true }],
  ["no styles", {}],
  ["styles, shared strings", { useStyles: true, useSharedStrings: true }],
]) {
  const slug = label.replace(/\W+/g, "-");
  const fileTheirs = join(dir, `exceljs-${slug}.xlsx`);
  const fileOurs = join(dir, `sheetcraft-${slug}.xlsx`);
  await build(theirs, { ...options, filename: fileTheirs });
  // ours to a stream this time, to a file below
  const out = collector();
  await build(ours, { ...options, stream: out.stream });
  writeFileSync(fileOurs, out.bytes());
  const tt = await probe(theirs, fileTheirs);
  compare(`${label}: exceljs reads both files the same`, tt, await probe(theirs, fileOurs), COLUMN_STYLE);
  compare(`${label}: both read exceljs's file the same`, tt, await probe(ours, fileTheirs));
  compare(`${label}: both read their own file the same`, tt, await probe(ours, fileOurs), COLUMN_STYLE);
  if (PY) compare(`${label}: openpyxl reads both files the same`, dump(fileTheirs), dump(fileOurs), COLUMN_STYLE);
}

// The same bytes whether written to a file or a stream.
{
  const f = join(dir, "sheetcraft-file.xlsx");
  await build(ours, { useStyles: true, filename: f });
  const out = collector();
  await build(ours, { useStyles: true, stream: out.stream });
  const { readFileSync } = await import("node:fs");
  compare("sheetcraft writes the same bytes to a file and to a stream", readFileSync(f).equals(out.bytes()), true);
}

// A write stream to a file, ended by commit() as with exceljs.
{
  const f = join(dir, "sheetcraft-ws.xlsx");
  const ws = createWriteStream(f);
  const closed = new Promise((r) => ws.on("close", r));
  const wb = new ours.stream.xlsx.WorkbookWriter({ stream: ws });
  wb.addWorksheet("S").addRow([1, "two"]).commit();
  await wb.commit();
  await closed;
  const back = new theirs.Workbook();
  await back.xlsx.readFile(f);
  compare("exceljs reads a file sheetcraft streamed through fs.createWriteStream", json(back.getWorksheet("S").getRow(1).values), json([null, 1, "two"]));
}

if (failures) {
  console.error(`${failures} comparison(s) differ`);
  process.exit(1);
}
console.log("sheetcraft/exceljs streaming matches exceljs");
