// Write a workbook, let LibreOffice convert it to CSV, and compare.
// Usage: node test/libreoffice-check.mjs  (needs `soffice` on PATH; run after `npm run build`)
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Workbook, CellError, write } from "../dist/src/index.js";

const dir = mkdtempSync(join(tmpdir(), "sheetcraft-lo-"));
const wb = new Workbook();
const ws = wb.addSheet("Data");
ws.addRow(["text", "한글", "a,b \"q\""]);
ws.addRow([1.5, -2, 1e-7]);
ws.addRow([true, false, new CellError("#N/A")]);
ws.set("A4", new Date(Date.UTC(2024, 1, 29, 13, 5, 7)));
ws.set("B4", 0.125, "0.00%");
ws.cell("C4").formula = "B2*3";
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
if (!ok) process.exit(1);
console.log("LibreOffice read the file as expected");
