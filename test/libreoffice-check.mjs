// Write a workbook, let LibreOffice convert it to CSV, and compare.
// Usage: node test/libreoffice-check.mjs  (needs `soffice` on PATH; run after `npm run build`)
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Workbook, CellError, read, write } from "../dist/src/index.js";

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
let ok = true;
expected.forEach((line, i) => {
  if (csv[i] !== line) {
    ok = false;
    console.error(`row ${i + 1}: expected ${JSON.stringify(line)} got ${JSON.stringify(csv[i])}`);
  }
});

const out = join(dir, "resaved");
execFileSync("soffice", ["--headless", "--convert-to", "xlsx", "--outdir", out, file], { stdio: "inherit" });
const back = (await read(readFileSync(join(out, "check.xlsx")))).sheet(0);
const st = (ref) => back.getCell(ref)?.style ?? {};
const checks = [
  ["A1 bold", st("A1").font?.bold === true],
  ["A1 red", st("A1").font?.color?.rgb === "FFFF0000"],
  ["A1 yellow fill", st("A1").fill?.type === "pattern" && st("A1").fill.pattern === "solid" && st("A1").fill.fgColor?.rgb === "FFFFFF00"],
  ["B1 thick bottom", st("B1").border?.bottom?.style === "thick"],
  ["B1 centered", st("B1").alignment?.horizontal === "center"],
  ["B1 wrapped", st("B1").alignment?.wrapText === true],
  ["C1 italic Arial 16", st("C1").font?.italic === true && st("C1").font?.name === "Arial" && st("C1").font?.size === 16],
  ["B4 percent format kept", back.getCell("B4")?.numFmt === "0.00%"],
];
for (const [name, pass] of checks) {
  if (!pass) {
    ok = false;
    console.error(`after LibreOffice re-save: ${name} failed`, JSON.stringify(back.cells().slice(0, 3).map((c) => [c.address, c.style])));
  }
}
if (!ok) process.exit(1);
console.log("LibreOffice read the file as expected");
