// Styles: our own round trip, and cross-checks against openpyxl in both directions.
import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, dirname } from "node:path";
import { fileURLToPath } from "node:url";
import { Workbook, read, write, type Style } from "../src/index.js";
import { readZip } from "../src/zip.js";

const unzipText = async (data: Uint8Array, name: string) => new TextDecoder().decode((await readZip(data)).get(name)!);

const PY = process.env.SHEETCRAFT_PYTHON;
const ORACLE = join(dirname(fileURLToPath(import.meta.url)), "../../test/oracle.py");
const skip = PY ? false : "SHEETCRAFT_PYTHON not set";
const dir = mkdtempSync(join(tmpdir(), "sheetcraft-styles-"));

function py(...args: string[]): string {
  const r = spawnSync(PY!, ["-I", ORACLE, ...args], { encoding: "utf8" });
  if (r.status !== 0) throw new Error(r.stderr);
  return r.stdout;
}

const STYLES: Record<string, Style> = {
  A1: { font: { bold: true } },
  A2: { font: { name: "Arial", size: 14, italic: true, underline: "double", strike: true, color: { rgb: "FFFF0000" } } },
  A3: { font: { color: { theme: 4, tint: 0.4 }, vertAlign: "superscript" } },
  A4: { font: { name: "맑은 고딕", size: 9, underline: "single" } },
  B1: { fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFFFF00" } } },
  B2: { fill: { type: "pattern", pattern: "darkGrid", fgColor: { rgb: "FF0000FF" }, bgColor: { rgb: "FF00FF00" } } },
  B3: {
    fill: {
      type: "gradient",
      gradient: "linear",
      degree: 90,
      stops: [
        { position: 0, color: { rgb: "FFFFFFFF" } },
        { position: 1, color: { rgb: "FF4472C4" } },
      ],
    },
  },
  B4: { fill: { type: "pattern", pattern: "gray125" } },
  C1: { border: { left: { style: "thin" }, right: { style: "thick", color: { rgb: "FF00B050" } }, top: { style: "dashed" }, bottom: { style: "double" } } },
  C2: { border: { diagonal: { style: "hair", color: { rgb: "FF7F7F7F" } }, diagonalUp: true, diagonalDown: true } },
  D1: { alignment: { horizontal: "center", vertical: "top", wrapText: true } },
  D2: { alignment: { horizontal: "left", indent: 2, shrinkToFit: true } },
  D3: { alignment: { textRotation: 45 } },
  D4: { alignment: { textRotation: 255 } },
  E1: { protection: { locked: false, hidden: true } },
  F1: {
    font: { bold: true, color: { rgb: "FFFFFFFF" } },
    fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FF305496" } },
    border: { bottom: { style: "medium" } },
    alignment: { horizontal: "right" },
  },
};
// Cells sharing a style must share one xf.
const SHARED = ["G1", "G2", "G3"];
const SHARED_STYLE: Style = { font: { bold: true }, fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFDDEBF7" } } };

function build(): Workbook {
  const wb = new Workbook();
  const ws = wb.addSheet("Styles");
  for (const [ref, style] of Object.entries(STYLES)) {
    ws.set(ref, ref).style = style;
  }
  for (const ref of SHARED) ws.set(ref, 1, "0.00").style = SHARED_STYLE;
  ws.cell("H1").style = { fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFF0000" } } }; // styled but empty
  return wb;
}

/** Every key in `want` must match in `got`; `got` may have more (e.g. the default font name). */
function assertSubset(got: unknown, want: unknown, where: string) {
  if (want && typeof want === "object") {
    assert.ok(got && typeof got === "object", `${where}: missing, want ${JSON.stringify(want)}`);
    for (const [k, v] of Object.entries(want)) assertSubset((got as any)[k], v, `${where}.${k}`);
  } else {
    assert.deepEqual(got, want, where);
  }
}

test("styles survive our own round trip", async () => {
  const data = await write(build());
  const wb = await read(data);
  const ws = wb.sheet("Styles")!;
  for (const [ref, style] of Object.entries(STYLES)) assertSubset(ws.getCell(ref)!.style, style, ref);
  for (const ref of SHARED) {
    assertSubset(ws.getCell(ref)!.style, SHARED_STYLE, ref);
    assert.equal(ws.getCell(ref)!.numFmt, "0.00");
  }
  assert.equal(ws.getCell("G1")!.style, ws.getCell("G2")!.style, "same xf gives the same object");
  assert.ok(Object.isFrozen(ws.getCell("G1")!.style!.font), "read styles are frozen");
  const h1 = ws.getCell("H1");
  assert.ok(h1, "styled empty cell kept");
  assert.equal(h1.value, null);
  assertSubset(h1.style, { fill: { pattern: "solid" } }, "H1");
  // unstyled cells stay unstyled
  ws.set("Z1", "plain");
  const again = await read(await write(wb));
  assert.equal(again.sheet("Styles")!.getCell("Z1")!.style, undefined);
});

test("writing dedups fonts, fills and xfs", async () => {
  const styles = await unzipText(await write(build()), "xl/styles.xml");
  const count = (tag: string) => Number(new RegExp(`<${tag} count="(\\d+)"`).exec(styles)![1]);
  // xfs: default + one per STYLES entry + shared + H1
  assert.equal(count("cellXfs"), 1 + Object.keys(STYLES).length + 1 + 1);
  // fonts: default + A1(bold, also used by G) + A2 + A3 + A4 + F1
  assert.equal(count("fonts"), 6);
  // fills: none + gray125 (also B4) + B1 + B2 + B3 + F1 + shared + H1(red)
  assert.equal(count("fills"), 8);
});

test("bad colors are rejected", async () => {
  const wb = new Workbook();
  wb.addSheet().set("A1", 1).style = { font: { color: { rgb: "red" } } };
  await assert.rejects(write(wb), /bad color/);
});

test("short color forms are normalised", async () => {
  const wb = new Workbook();
  const ws = wb.addSheet();
  ws.set("A1", 1).style = { font: { color: { rgb: "#f00" } } };
  ws.set("A2", 1).style = { font: { color: { rgb: "00ff00" } } };
  const back = (await read(await write(wb))).sheet(0)!;
  assert.equal(back.getCell("A1")!.style!.font!.color!.rgb, "FFFF0000");
  assert.equal(back.getCell("A2")!.style!.font!.color!.rgb, "FF00FF00");
});

test("openpyxl reads the styles we write", { skip }, async () => {
  const file = join(dir, "ours.xlsx");
  writeFileSync(file, await write(build()));
  const dump = JSON.parse(py("dump", file));
  const cells = new Map<string, any>(dump.sheets[0].cells.map((c: any) => [c.ref, c]));
  for (const [ref, style] of Object.entries(STYLES)) assertSubset(cells.get(ref)?.style, style, `openpyxl ${ref}`);
  for (const ref of SHARED) assertSubset(cells.get(ref)?.style, SHARED_STYLE, `openpyxl ${ref}`);
  assertSubset(cells.get("H1")?.style, { fill: { pattern: "solid", fgColor: { rgb: "FFFF0000" } } }, "openpyxl H1");
});

test("we read the styles openpyxl writes", { skip }, async () => {
  const spec = {
    sheets: [
      {
        name: "Styles",
        cells: [
          ...Object.entries(STYLES).map(([ref, style]) => ({ ref, value: ref, style })),
          ...SHARED.map((ref) => ({ ref, value: 1, fmt: "0.00", style: SHARED_STYLE })),
          { ref: "H1", style: { fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFF0000" } } } },
        ],
      },
    ],
  };
  const specFile = join(dir, "spec.json");
  const file = join(dir, "theirs.xlsx");
  writeFileSync(specFile, JSON.stringify(spec));
  py("make", specFile, file);
  const ws = (await read(readFileSync(file))).sheet("Styles")!;
  for (const c of spec.sheets[0].cells) assertSubset(ws.getCell(c.ref)?.style, c.style, `ours ${c.ref}`);
  assert.equal(ws.getCell("Z9"), undefined);
});
