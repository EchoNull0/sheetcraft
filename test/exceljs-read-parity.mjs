// Read the same files with exceljs's stream.xlsx.WorkbookReader and sheetcraft's, and compare what
// each row gives. The files come from exceljs and from sheetcraft (in memory and streamed).
// Usage: npm install --no-save exceljs@4.4.0 && npm run build && node test/exceljs-read-parity.mjs
import { mkdtempSync, writeFileSync, readFileSync, createReadStream } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { createRequire } from "node:module";
import * as ours from "../dist/src/exceljs.js";
import { readZip, writeZip } from "../dist/src/zip.js";
import { json, readTidy, readValue } from "./parity-tools.mjs";

const require = createRequire(process.env.EXCELJS_DIR ? join(process.env.EXCELJS_DIR, "x.js") : import.meta.url);
const theirs = require("exceljs");
const dir = process.env.PARITY_DIR ?? mkdtempSync(join(tmpdir(), "sheetcraft-read-parity-"));
let failures = 0;

const ROWS = 1500;

/** A workbook with what the streaming readers give back: kinds of values, styles, row settings. */
async function build(lib, file, streaming) {
  const wb = streaming ? new lib.stream.xlsx.WorkbookWriter({ filename: file, useStyles: true, useSharedStrings: true }) : new lib.Workbook();
  const ws = wb.addWorksheet("Data");
  ws.columns = [{ header: "Id", key: "id", width: 8 }, { header: "Name", key: "name" }, { header: "When", key: "when", style: { numFmt: "yyyy-mm-dd" } }, { header: "Amount", key: "amount" }];
  ws.getRow(1).font = { bold: true };
  for (let i = 1; i <= ROWS; i++) {
    const row = ws.addRow({ id: i, name: `name ${i % 23}`, when: new Date(Date.UTC(2023, 11, 1 + (i % 300))), amount: i / 4 });
    if (i % 250 === 0) {
      row.height = 24;
      row.getCell(5).value = { formula: `A${row.number}*2`, result: i * 2 };
      row.getCell(6).value = { formula: `C${row.number}+1`, result: new Date(Date.UTC(2024, 0, 2)) };
      row.getCell(6).numFmt = "dd/mm/yyyy";
      row.getCell(7).value = { richText: [{ text: "plain " }, { text: "bold", font: { bold: true, size: 12, name: "Arial", color: { argb: "FFFF0000" } } }] };
      row.getCell(8).value = { error: "#DIV/0!" };
      row.getCell(9).value = i % 500 === 0;
      row.getCell(10).value = "x & <y> \"z\"";
      row.getCell(2).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF00FF00" } };
      row.getCell(4).numFmt = "0.00%";
      row.getCell(4).alignment = { horizontal: "right" };
      row.getCell(4).border = { top: { style: "thin" } };
    }
    if (i === 30) row.hidden = true;
    if (streaming) row.commit();
  }
  // a row with only a height, then a gap and a sparse row far to the right
  ws.getRow(ROWS + 3).height = 40;
  ws.getCell(`Z${ROWS + 10}`).value = 0.5;
  if (streaming) ws.commit();
  const hidden = wb.addWorksheet("Hidden", { state: "hidden" });
  hidden.addRow(["only", 1, true]);
  if (streaming) hidden.commit();
  const empty = wb.addWorksheet("Empty");
  if (streaming) empty.commit();
  const last = wb.addWorksheet("Last");
  for (let i = 0; i < 20; i++) last.addRow([`same ${i % 3}`, i]);
  if (streaming) {
    last.commit();
    await wb.commit();
  } else await wb.xlsx.writeFile(file);
}

/** Rich text with only the font parts both streaming readers read. */
function richTidy(v) {
  if (!(v && typeof v === "object" && "richText" in v)) return v;
  return {
    richText: v.richText.map((r) => {
      const f = r.font && Object.fromEntries(Object.entries(r.font).filter(([k]) => ["bold", "italic", "underline", "size"].includes(k)));
      return f && Object.keys(f).length ? { text: r.text, font: f } : { text: r.text };
    }),
  };
}

/** Every row of every sheet, as `lib`'s streaming reader gives them. */
async function probe(lib, input, options, how, resolve = true) {
  const out = [];
  const rowOf = (row) => {
    const styles = [];
    row.eachCell((c, col) => {
      const s = readTidy({ font: c.font, fill: c.fill, border: c.border, alignment: c.alignment });
      if (s || (c.numFmt && c.numFmt !== "General")) styles.push([col, s, c.numFmt]);
    });
    // Known differences: exceljs's streaming reader leaves row.hidden false, and reads only some of a
    // rich text run's font (no name, an empty color). Those are left out here.
    return [row.number, row.values.map((v, i) => richTidy(readValue(v, row.getCell(i)))), row.height ?? null, json(styles), row.cellCount, row.actualCellCount];
  };
  const sheetOf = (ws) => {
    // exceljs gives the state as the file has it: undefined when a visible sheet's is left out
    const s = { name: ws.name, state: ws.state ?? "visible", rows: [] };
    out.push(s);
    return s;
  };
  const reader = new lib.stream.xlsx.WorkbookReader(input, options);
  if (how === "events") {
    reader.on("worksheet", (ws) => {
      const s = sheetOf(ws);
      ws.on("row", (row) => s.rows.push(rowOf(row)));
    });
    let ended = 0;
    reader.on("end", () => ended++);
    reader.on("finished", () => ended++);
    await reader.read();
    if (ended !== 2) throw new Error(`end/finished: ${ended}`);
  } else {
    for await (const ws of reader) {
      const s = sheetOf(ws);
      for await (const row of ws) s.rows.push(rowOf(row));
    }
  }
  // Known difference: when xl/sharedStrings.xml comes after the sheets in the ZIP (as in streamed
  // files), exceljs gives { sharedString: index } for text; sheetcraft reads by offset and gives
  // the text. Put the text in exceljs's values to compare the rest.
  let full;
  for (const s of out)
    for (const r of s.rows) {
      for (let col = 0; col < r[1].length; col++) {
        const v = r[1][col];
        if (!resolve || !(v && typeof v === "object" && "sharedString" in v)) continue;
        if (!full) {
          full = new theirs.Workbook();
          await full.xlsx.readFile(input);
        }
        r[1][col] = richTidy(readValue(full.getWorksheet(s.name).getCell(r[0], col).value));
      }
      r[1] = json(r[1]);
    }
  return out;
}

function compare(label, a, b) {
  const diffs = [];
  const walk = (x, y, path) => {
    if (json(x) === json(y)) return;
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

const files = {
  "exceljs file": join(dir, "exceljs.xlsx"),
  "exceljs streamed file": join(dir, "exceljs-stream.xlsx"),
  "sheetcraft file": join(dir, "sheetcraft.xlsx"),
  "sheetcraft streamed file": join(dir, "sheetcraft-stream.xlsx"),
};
await build(theirs, files["exceljs file"], false);
await build(theirs, files["exceljs streamed file"], true);
await build(ours, files["sheetcraft file"], false);
await build(ours, files["sheetcraft streamed file"], true);

// exceljs's streaming reader goes through the ZIP in order and needs the workbook, its relationships
// and the shared text before the sheets. Otherwise it can fail (its own in-memory file, where
// xl/workbook.xml comes last: "Cannot read properties of undefined (reading 'sheets')" on macOS,
// not every time elsewhere), or names the sheets Sheet1, Sheet2, … and drops some (streamed files,
// where those parts come after the sheets). sheetcraft reads by offset, so the order does not
// matter. The rows expected are what exceljs reads from a copy with the parts in its order.
try {
  await probe(theirs, files["exceljs file"], {}, "iterate");
  console.log("(exceljs read its own in-memory file this time)");
} catch (e) {
  if (!/reading 'sheets'/.test(e.message)) throw e;
  console.log("(exceljs failed on its own in-memory file, as it can)");
}
const stand = {};
for (const [label, file] of Object.entries(files)) {
  const parts = await readZip(readFileSync(file));
  const first = ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/sharedStrings.xml"];
  const names = first.filter((n) => parts.has(n)).concat([...parts.keys()].filter((n) => !first.includes(n)));
  stand[label] = join(dir, `ordered-${basename(file)}`);
  writeFileSync(stand[label], await writeZip(names.map((name) => ({ name, data: parts.get(name) }))));
}
// sheetcraft writes its in-memory files in that order
{
  const names = [...(await readZip(readFileSync(files["sheetcraft file"]))).keys()];
  const sheet = names.findIndex((n) => n.startsWith("xl/worksheets/"));
  compare("sheetcraft's file has the workbook, styles and shared text before the sheets", ["xl/workbook.xml", "xl/_rels/workbook.xml.rels", "xl/styles.xml", "xl/sharedStrings.xml"].map((n) => names.indexOf(n) >= 0 && names.indexOf(n) < sheet), [true, true, true, true]);
}

for (const [label, file] of Object.entries(files))
  for (const options of [{}, { styles: "cache" }]) {
    const opt = options.styles ? "styles cached" : "styles ignored";
    const expected = await probe(theirs, stand[label], options, "iterate");
    compare(`${label}, ${opt}, iterating`, expected, await probe(ours, file, options, "iterate"));
    compare(`${label}, ${opt}, events`, expected, await probe(ours, file, options, "events"));
    compare(`${label}, ${opt}, from a stream`, expected, await probe(ours, createReadStream(file), options, "iterate"));
  }
compare("exceljs reads sheetcraft's in-memory file as it is", await probe(theirs, stand["sheetcraft file"], { styles: "cache" }, "iterate"), await probe(theirs, files["sheetcraft file"], { styles: "cache" }, "iterate", false));
compare("sheetcraft reads bytes as it reads the file", await probe(ours, files["exceljs file"], {}, "iterate"), await probe(ours, readFileSync(files["exceljs file"]), {}, "iterate"));

if (failures) {
  console.error(`${failures} comparison(s) differ`);
  process.exit(1);
}
writeFileSync(join(dir, "done"), "");
