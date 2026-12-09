// Write a workbook, let LibreOffice convert it to CSV, and compare.
// Usage: node test/libreoffice-check.mjs  (needs `soffice` on PATH; run after `npm run build`)
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { deflateSync } from "node:zlib";
import { Workbook, WorkbookWriter, CellError, cfFill, read, write } from "../dist/src/index.js";
import { crc32 } from "../dist/src/zip.js";

/** A small solid-color PNG. */
function png(w, h, rgb) {
  const chunk = (type, data) => {
    const out = new Uint8Array(12 + data.length);
    const v = new DataView(out.buffer);
    v.setUint32(0, data.length);
    out.set(new TextEncoder().encode(type), 4);
    out.set(data, 8);
    v.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)));
    return out;
  };
  const ihdr = new Uint8Array(13);
  new DataView(ihdr.buffer).setUint32(0, w);
  new DataView(ihdr.buffer).setUint32(4, h);
  ihdr.set([8, 2, 0, 0, 0], 8);
  const raw = new Uint8Array(h * (1 + 3 * w));
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) raw.set(rgb, y * (1 + 3 * w) + 1 + 3 * x);
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk("IHDR", ihdr), chunk("IDAT", deflateSync(raw)), chunk("IEND", new Uint8Array())]);
}

const dir = mkdtempSync(join(tmpdir(), "sheetcraft-lo-"));
const wb = new Workbook();
const ws = wb.addSheet("Data");
ws.addRow(["text", "한글", "a,b \"q\""]);
ws.addRow([1.5, -2, 1e-7]);
ws.addRow([true, false, new CellError("#N/A")]);
ws.set("A4", new Date(Date.UTC(2024, 1, 29, 13, 5, 7)));
ws.set("B4", 0.125, "0.00%");
ws.cell("C4").formula = "B2*3";
// styles: LibreOffice re-saves the file as xlsx and we read the styles back
ws.cell("A1").style = { font: { bold: true, color: { rgb: "FFFF0000" } }, fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFFFF00" } } };
ws.cell("B1").style = { border: { bottom: { style: "thick" } }, alignment: { horizontal: "center", wrapText: true } };
ws.cell("C1").style = { font: { italic: true, size: 16, name: "Arial" } };
// a named cell style (font only, so the CSV is unchanged)
wb.cellStyles.push({ name: "Checked", style: { font: { bold: true, italic: true } } });
wb.applyCellStyle(ws.cell("A3"), "Checked");
// rich text (row 5 is not in the CSV check)
ws.cell("A5").richText = [{ text: "plain " }, { text: "bold red", font: { bold: true, color: { rgb: "FFFF0000" } } }];
// layout
ws.set("A6", "merged");
ws.merge("A6:B6");
ws.column("D").width = 25;
// row and column formats, with no cells under them
ws.column("J").style = { font: { bold: true } };
ws.row(9).style = { fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFDDEEFF" } } };
ws.row(7).height = 30;
ws.freeze = { rows: 1, cols: 0 };
ws.set("E1", "link").hyperlink = "https://example.com/";
const wide = ws.set("A7", "wide link");
wide.hyperlink = "https://example.com/wide";
wide.hyperlinkRange = "A7:B7";
wb.names.push({ name: "Total", ref: "Data!$A$2:$C$2" });
// document properties (LibreOffice splits keywords at commas and joins them with spaces, so one keyword)
wb.properties = { title: "Check <&>", subject: "LibreOffice", creator: "sheetcraft test", keywords: "q3", description: "two\nlines", created: new Date(Date.UTC(2024, 1, 29, 13, 14, 15)) };
// data validation (no effect on the CSV)
ws.validations.push(
  { ref: "F2:F5", type: "list", formula1: '"Yes,No"', showErrorMessage: true, error: "Pick one" },
  { ref: "G2", type: "whole", formula1: "1", formula2: "10", showInputMessage: true, prompt: "1 to 10" },
);
// conditional formats (no effect on the CSV)
ws.conditionalFormats.push(
  { ref: "B2:C2", rules: [{ type: "cellIs", operator: "greaterThan", formulas: ["1"], style: { font: { bold: true, color: { rgb: "FF9C0006" } }, fill: cfFill("FFC7CE") } }] },
  { ref: "A2:C2", rules: [{ type: "colorScale", colorScale: { values: [{ type: "min" }, { type: "max" }], colors: [{ rgb: "FFF8696B" }, { rgb: "FF63BE7B" }] } }] },
  { ref: "A4:C4", rules: [{ type: "expression", formulas: ["$B$4>0"], style: { font: { italic: true } } }] },
  { ref: "B2:B4", rules: [{ type: "dataBar", dataBar: { values: [{ type: "min" }, { type: "max" }], color: { rgb: "FF638EC6" } } }] },
);
// filter buttons with criteria every row passes (no effect on the CSV)
ws.autoFilter = { ref: "A1:C4", columns: [{ colId: 1, criteria: { type: "custom", filters: [{ operator: "notEqual", val: "zzz" }] } }] };
// notes (no effect on the CSV)
ws.cell("A2").note = { text: "checked by Ann", author: "Ann" };
ws.cell("D5").note = { text: "note on an empty cell" };
const cfRules = (sheet) => sheet.conditionalFormats.flatMap((f) => f.rules);
const file = join(dir, "check.xlsx");
writeFileSync(file, await write(wb));
execFileSync("soffice", ["--headless", "--convert-to", "csv:Text - txt - csv (StarCalc):44,34,76", "--outdir", dir, file], { stdio: "inherit" });
const csv = readFileSync(join(dir, "check.csv"), "utf8").trim().split(/\r?\n/);
const expected = [
  'text,한글,"a,b ""q"""',
  "1.5,-2,0.0000001",
  "TRUE,FALSE,#N/A",
  "2024-02-29 13:05:07,12.50%,-6",
];
// E1 holds the link text, so every CSV row now runs to column E (D stays empty).
expected[0] += ",,link";
for (let i = 1; i < expected.length; i++) expected[i] += ",,";
let ok = true;
expected.forEach((line, i) => {
  if (csv[i] !== line) {
    ok = false;
    console.error(`row ${i + 1}: expected ${JSON.stringify(line)} got ${JSON.stringify(csv[i])}`);
  }
});

const out = join(dir, "resaved");
execFileSync("soffice", ["--headless", "--convert-to", "xlsx", "--outdir", out, file], { stdio: "inherit" });
const wbBack = await read(readFileSync(join(out, "check.xlsx")));
const back = wbBack.sheet(0);
const st = (ref) => back.getCell(ref)?.style ?? {};
const checks = [
  ["A1 bold", st("A1").font?.bold === true],
  ["A1 red", st("A1").font?.color?.rgb === "FFFF0000"],
  ["A1 yellow fill", st("A1").fill?.type === "pattern" && st("A1").fill.pattern === "solid" && st("A1").fill.fgColor?.rgb === "FFFFFF00"],
  ["B1 thick bottom", st("B1").border?.bottom?.style === "thick"],
  ["B1 centered", st("B1").alignment?.horizontal === "center"],
  ["B1 wrapped", st("B1").alignment?.wrapText === true],
  ["C1 italic Arial 16", st("C1").font?.italic === true && st("C1").font?.name === "Arial" && st("C1").font?.size === 16],
  ...["title", "subject", "creator", "keywords", "description"].map((k) => [`document ${k} ${JSON.stringify(wbBack.properties[k])}`, wbBack.properties[k] === wb.properties[k]]),
  ["document created date", wbBack.properties.created?.getTime() === wb.properties.created.getTime()],
  ["A3 named style Checked", back.getCell("A3")?.styleName === "Checked" && wbBack.cellStyle("Checked")?.style?.font?.bold === true],
  ["A3 bold italic", st("A3").font?.bold === true && st("A3").font?.italic === true],
  ["B4 percent format kept", back.getCell("B4")?.numFmt === "0.00%"],
  ["A6:B6 merged", back.merges.includes("A6:B6")],
  ["column J format bold", back.columns.get(10)?.style?.font?.bold === true],
  ["row 9 format fill", back.rows.get(9)?.style?.fill?.fgColor?.rgb === "FFDDEEFF"],
  ["D width about 25", Math.abs((back.columns.get(4)?.width ?? 0) - 25) < 1],
  ["row 7 height about 30", Math.abs((back.rows.get(7)?.height ?? 0) - 30) < 1],
  ["first row frozen", back.freeze?.rows === 1 && back.freeze?.cols === 0],
  // LibreOffice keeps links per cell, so it saves the A7:B7 range link back on A7 alone.
  ["A7 range link opened", back.getCell("A7")?.hyperlink === "https://example.com/wide"],
  ["E1 link", back.getCell("E1")?.hyperlink === "https://example.com/"],
  ["list validation", back.validations.some((v) => v.type === "list" && v.ref === "F2:F5" && v.formula1 === '"Yes,No"' && v.error === "Pick one")],
  ["whole validation", back.validations.some((v) => v.type === "whole" && v.ref === "G2" && v.formula1 === "1" && v.formula2 === "10" && v.prompt === "1 to 10")],
  ["A5 rich text", back.get("A5") === "plain bold red" && (() => {
    const runs = back.getCell("A5")?.richText ?? [];
    const last = runs[runs.length - 1];
    return runs.map((r) => r.text).join("") === "plain bold red" && last?.text.endsWith("bold red") && last.font?.bold === true && last.font?.color?.rgb === "FFFF0000" && !runs[0].font?.bold;
  })()],
  ["A2 note", back.getCell("A2")?.note?.text === "checked by Ann"],
  ["cellIs rule with its style", (() => {
    const r = cfRules(back).find((r) => r.type === "cellIs");
    const f = r?.style?.fill;
    return r?.operator === "greaterThan" && r.formulas?.[0] === "1" && r.style?.font?.bold === true && [f?.bgColor?.rgb, f?.fgColor?.rgb].includes("FFFFC7CE");
  })()],
  ["color scale", cfRules(back).some((r) => r.type === "colorScale" && r.colorScale?.colors.length === 2)],
  ["expression rule", cfRules(back).some((r) => r.type === "expression" && r.formulas?.[0] === "$B$4>0" && r.style?.font?.italic === true)],
  ["data bar", cfRules(back).some((r) => r.type === "dataBar")],
  ["D5 note", back.getCell("D5")?.note?.text === "note on an empty cell"],
  ["autoFilter range", back.autoFilter?.ref === "A1:C4"],
  // LibreOffice writes and="1" even for a single comparison, where it makes no difference.
  ["autoFilter criteria", (() => {
    const k = back.autoFilter?.columns?.find((c) => c.colId === 1)?.criteria;
    return k?.type === "custom" && k.filters.length === 1 && k.filters[0].operator === "notEqual" && k.filters[0].val === "zzz";
  })()],
  ["_FilterDatabase name kept", wbBack.names.some((n) => n.name === "_xlnm._FilterDatabase" && n.sheet === "Data" && n.hidden && n.ref.replace(/'/g, "") === "Data!$A$1:$C$4")],
  ["name Total", wbBack.names.some((n) => n.name === "Total" && n.ref.replace(/'/g, "") === "Data!$A$2:$C$2")],
];
for (const [name, pass] of checks) {
  if (!pass) {
    ok = false;
    console.error(`after LibreOffice re-save: ${name} failed`);
  }
}
if (!ok) {
  console.error("styles:", JSON.stringify(back.cells().slice(0, 3).map((c) => [c.address, c.style])));
  console.error("layout:", JSON.stringify({ merges: back.merges, cols: [...back.columns], rows: [...back.rows], freeze: back.freeze, names: wbBack.names, validations: back.validations, cellStyles: wbBack.cellStyles, a3: back.getCell("A3")?.styleName, a5: back.getCell("A5")?.richText, notes: back.cells().filter((c) => c.note).map((c) => [c.address, c.note]), cf: back.conditionalFormats, autoFilter: back.autoFilter, e1: back.getCell("E1")?.hyperlink, a7: [back.getCell("A7")?.hyperlink, back.getCell("A7")?.hyperlinkRange] }));
  process.exit(1);
}
console.log("LibreOffice read the file as expected");

// Tables: LibreOffice must resolve the structured references (Orders[Qty]) to compute the
// formulas, and keep the table when it saves the file again.
{
  const twb = new Workbook();
  const ts = twb.addSheet("Tbl");
  ts.addRow(["Item", "Qty", "Price", "Amount"]);
  [["pen", 1, 1.5], ["ink", 2, 3], ["pad", 3, 4.5]].forEach((r, i) => {
    ts.addRow(r);
    ts.cell(i + 2, 4).formula = "Orders[[#This Row],[Qty]]*Orders[[#This Row],[Price]]";
  });
  ts.addTable({
    name: "Orders", ref: "A1:D5", totalsRow: true,
    columns: [{ name: "Item", totalsRowLabel: "Total" }, { name: "Qty", totalsRowFunction: "sum" }, "Price", { name: "Amount", totalsRowFunction: "custom", totalsRowFormula: "SUM(Orders[Amount])" }],
  });
  const tf = join(dir, "table.xlsx");
  writeFileSync(tf, await write(twb));
  execFileSync("soffice", ["--headless", "--convert-to", "csv:Text - txt - csv (StarCalc):44,34,76", "--outdir", dir, tf], { stdio: "inherit" });
  const tcsv = readFileSync(join(dir, "table.csv"), "utf8").trim().split(/\r?\n/);
  const want = ["Item,Qty,Price,Amount", "pen,1,1.5,1.5", "ink,2,3,6", "pad,3,4.5,13.5", "Total,6,,21"];
  if (JSON.stringify(tcsv) !== JSON.stringify(want)) {
    console.error("table CSV:", JSON.stringify(tcsv), "expected", JSON.stringify(want));
    process.exit(1);
  }
  const tout = join(dir, "table-resaved");
  execFileSync("soffice", ["--headless", "--convert-to", "xlsx", "--outdir", tout, tf], { stdio: "inherit" });
  const tback = (await read(readFileSync(join(tout, "table.xlsx")))).sheet("Tbl");
  const t = tback.tables[0];
  if (!t || t.name !== "Orders" || t.ref !== "A1:D5" || !t.totalsRow || t.columns.map((c) => c.name).join() !== "Item,Qty,Price,Amount") {
    console.error("table after LibreOffice re-save:", JSON.stringify(tback.tables));
    process.exit(1);
  }
  console.log("LibreOffice computed the table formulas and kept the table:", JSON.stringify(t.columns));
}

// Lossless round trip: an openpyxl file with charts, a picture and a table, read and written by us,
// must still open in LibreOffice with its charts and values.
const PY = process.env.SHEETCRAFT_PYTHON;
if (PY) {
  const oracle = new URL("./oracle.py", import.meta.url).pathname;
  const rich = join(dir, "rich-src.xlsx");
  execFileSync(PY, ["-I", oracle, "rich", rich]);
  const rwb = await read(readFileSync(rich));
  rwb.sheet("Data").set("B2", 999);
  // Our pictures next to the source's: one at a cell in the drawing with the chart, one over a range on a sheet without one.
  rwb.sheet("Data").addPicture(new Uint8Array(png(12, 8, [20, 160, 60])), "K2", { name: "Green", description: "green box" });
  rwb.sheet("Hidden").addPicture(new Uint8Array(png(6, 6, [20, 20, 160])), "B2:D6");
  const rt = join(dir, "rich.xlsx");
  writeFileSync(rt, await write(rwb));
  const lo = join(dir, "rich-lo");
  execFileSync("soffice", ["--headless", "--convert-to", "xlsx", "--outdir", lo, rt], { stdio: "inherit" });
  const info = JSON.parse(execFileSync(PY, ["-I", oracle, "inspect", join(lo, "rich.xlsx")], { encoding: "utf8" }));
  const loBack = await read(readFileSync(join(lo, "rich.xlsx")));
  const rchecks = [
    ["sheets", JSON.stringify(info.sheets) === JSON.stringify(["Data", "Other", "Hidden", "ChartSheet"])],
    ["Data chart", info.worksheets.Data?.charts.length === 1],
    ["Data pictures", info.worksheets.Data?.images.length === 2],
    ["Hidden picture", info.worksheets.Hidden?.images.length === 1],
    ["our reader sees the pictures", loBack.sheet("Data")?.pictures.length === 2 && loBack.sheet("Hidden")?.pictures.length === 1],
    ["picture cells", JSON.stringify(loBack.sheet("Data")?.pictures.map((p) => `${p.anchor.from?.row},${p.anchor.from?.col}`).sort()) === JSON.stringify(["2,11", "20,7"])],
    ["Other chart", info.worksheets.Other?.charts.length === 1],
    // LibreOffice saves a chartsheet as a worksheet holding the chart.
    ["chartsheet chart", (info.chartsheets[0]?.charts ?? info.worksheets.ChartSheet?.charts)?.length === 1],
    ["B2 edited", loBack.sheet("Data")?.get("B2") === 999],
    ["Hidden still hidden", loBack.sheet("Hidden")?.state === "hidden"],
  ];
  for (const [name, pass] of rchecks) if (!pass) { ok = false; console.error(`round trip through LibreOffice: ${name} failed`); }
  if (!ok) {
    console.error(JSON.stringify(info));
    process.exit(1);
  }
  console.log("LibreOffice opened the round-tripped file with its charts and pictures:", JSON.stringify(loBack.sheet("Data").pictures.map((p) => p.anchor)));
}

// Streamed file: inline strings (with rich text), data descriptors, ZIP64 records.
for (const opts of [{}, { zip64: "always" }]) {
  const w = new WorkbookWriter(opts);
  const bytes = new Response(w.readable).arrayBuffer();
  const s = await w.addSheet("Stream");
  s.sheet.column("A").width = 18;
  await s.addRow(["name", "qty"]);
  s.sheet.cell("C1").richText = [{ text: "x " }, { text: "bold", font: { bold: true } }];
  for (let r = 2; r <= 3000; r++) await s.addRow([`item ${r}`, r]);
  await w.close();
  const name = opts.zip64 ? "stream64" : "stream";
  const f = join(dir, `${name}.xlsx`);
  writeFileSync(f, new Uint8Array(await bytes));
  execFileSync("soffice", ["--headless", "--convert-to", "csv", "--outdir", dir, f], { stdio: "inherit" });
  const lines = readFileSync(join(dir, `${name}.csv`), "utf8").trim().split(/\r?\n/);
  const want = [lines.length === 3000, lines[0] === "name,qty,x bold", lines[2999] === "item 3000,3000,"];
  if (want.includes(false)) {
    console.error(`streamed ${name}: ${lines.length} lines`, JSON.stringify([lines[0], lines[2999]]));
    process.exit(1);
  }
}
console.log("LibreOffice read the streamed files");

// Array formulas: B1:B3 is one formula filling three cells; written as an ordinary formula only B1
// would get a value. The shared-formula file is read and written back as plain formulas.
{
  const awb = new Workbook();
  const as = awb.addSheet("Arr");
  for (let r = 1; r <= 3; r++) as.set(`A${r}`, r);
  Object.assign(as.cell("B1"), { formula: "A1:A3*10", arrayRange: "B1:B3" });
  Object.assign(as.cell("C1"), { formula: "SUM(A1:A3*A1:A3)", arrayRange: "C1" });
  as.cell("D1").formula = "A1+$A$1";
  const af = join(dir, "array.xlsx");
  writeFileSync(af, await write(awb));
  execFileSync("soffice", ["--headless", "--convert-to", "csv", "--outdir", dir, af], { stdio: "inherit" });
  const acsv = readFileSync(join(dir, "array.csv"), "utf8").trim().split(/\r?\n/);
  const want = ["1,10,14,2", "2,20,,", "3,30,,"];
  if (JSON.stringify(acsv) !== JSON.stringify(want)) {
    console.error("array CSV:", JSON.stringify(acsv), "expected", JSON.stringify(want));
    process.exit(1);
  }
  const aout = join(dir, "array-resaved");
  execFileSync("soffice", ["--headless", "--convert-to", "xlsx", "--outdir", aout, af], { stdio: "inherit" });
  const b1 = (await read(readFileSync(join(aout, "array.xlsx")))).sheet("Arr").getCell("B1");
  if (b1?.arrayRange !== "B1:B3") {
    console.error("array formula after LibreOffice re-save:", b1?.formula, b1?.arrayRange);
    process.exit(1);
  }
}
console.log("LibreOffice computed the array formulas");

// Inserting and deleting rows: the formulas and the name that follow the cells compute as expected.
{
  const rwb = new Workbook();
  const rs = rwb.addSheet("Rows");
  for (let r = 1; r <= 5; r++) rs.set(`A${r}`, r);
  rs.cell("C8").formula = "SUM(A1:A5)";
  rs.cell("D8").formula = "A5*2";
  rs.cell("E8").formula = "Five*3";
  rwb.names.push({ name: "Five", ref: "Rows!$A$5" });
  rs.insertRows(3, 2);
  rs.set("A3", 100);
  rs.deleteRows(1);
  const rf = join(dir, "rows.xlsx");
  writeFileSync(rf, await write(rwb));
  execFileSync("soffice", ["--headless", "--convert-to", "csv", "--outdir", dir, rf], { stdio: "inherit" });
  const rcsv = readFileSync(join(dir, "rows.csv"), "utf8").trim().split(/\r?\n/);
  const want = ["2,,,,", "100,,,,", ",,,,", "3,,,,", "4,,,,", "5,,,,", ",,,,", ",,,,", ",,114,10,15"];
  if (JSON.stringify(rcsv) !== JSON.stringify(want)) {
    console.error("rows CSV:", JSON.stringify(rcsv), "expected", JSON.stringify(want));
    process.exit(1);
  }
}
console.log("LibreOffice computed the formulas after inserting and deleting rows");

// Inserting and deleting columns: the formulas and the name that follow the cells compute as expected.
{
  const cwb = new Workbook();
  const cs = cwb.addSheet("Cols");
  for (let c = 1; c <= 5; c++) cs.set(`${"ABCDE"[c - 1]}1`, c);
  cs.cell("H3").formula = "SUM(A1:E1)";
  cs.cell("H4").formula = "E1*2";
  cs.cell("H5").formula = "Five*3";
  cwb.names.push({ name: "Five", ref: "Cols!$E$1" });
  cs.insertColumns(3, 2);
  cs.set("C1", 100);
  cs.deleteColumns(1);
  const cf = join(dir, "cols.xlsx");
  writeFileSync(cf, await write(cwb));
  execFileSync("soffice", ["--headless", "--convert-to", "csv", "--outdir", dir, cf], { stdio: "inherit" });
  const ccsv = readFileSync(join(dir, "cols.csv"), "utf8").trim().split(/\r?\n/);
  const want = ["2,100,,3,4,5,,,", ",,,,,,,,", ",,,,,,,,114", ",,,,,,,,10", ",,,,,,,,15"];
  if (JSON.stringify(ccsv) !== JSON.stringify(want)) {
    console.error("cols CSV:", JSON.stringify(ccsv), "expected", JSON.stringify(want));
    process.exit(1);
  }
}
console.log("LibreOffice computed the formulas after inserting and deleting columns");

// Sheet settings: LibreOffice opens the file and saves them back.
{
  const pwb = new Workbook();
  const ps = pwb.addSheet("Page");
  ps.cell("A1").value = "x";
  ps.tabColor = { rgb: "FF3366FF" };
  ps.view = { showGridLines: false, zoomScale: 150 };
  ps.margins = { left: 0.5, top: 1.25 };
  ps.pageSetup = { orientation: "landscape", paperSize: 9 };
  ps.headerFooter = { oddHeader: "&CReport", oddFooter: "&R&P" };
  ps.rowBreaks = [10, 20];
  ps.colBreaks = [3];
  const pf = join(dir, "page.xlsx");
  writeFileSync(pf, await write(pwb));
  const pout = join(dir, "page-resaved");
  execFileSync("soffice", ["--headless", "--convert-to", "xlsx", "--outdir", pout, pf], { stdio: "inherit" });
  const back = (await read(readFileSync(join(pout, "page.xlsx")))).sheet("Page");
  const got = {
    tab: back.tabColor?.rgb,
    grid: back.view?.showGridLines,
    zoom: back.view?.zoomScale,
    left: back.margins?.left,
    top: back.margins?.top,
    orientation: back.pageSetup?.orientation,
    paper: back.pageSetup?.paperSize,
    header: back.headerFooter?.oddHeader,
    rows: back.rowBreaks,
    cols: back.colBreaks,
  };
  console.log("page settings after LibreOffice:", JSON.stringify(got));
  const ok =
    got.tab === "FF3366FF" && got.grid === false && got.zoom === 150 && got.left === 0.5 && got.top === 1.25 &&
    got.orientation === "landscape" && got.paper === 9 && /Report/.test(got.header ?? "") &&
    JSON.stringify(got.rows) === "[10,20]" && JSON.stringify(got.cols) === "[3]";
  if (!ok) {
    console.error("page settings were not kept");
    process.exit(1);
  }
}
console.log("LibreOffice kept the sheet settings");
