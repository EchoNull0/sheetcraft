// exceljs-shaped sheet settings (pageSetup, headerFooter, properties, views, sheetProtection).
import { test } from "node:test";
import assert from "node:assert/strict";
import { sheetPasswordSha512, read } from "../src/index.js";
import { Workbook } from "../src/exceljs.js";
import { readZip } from "../src/zip.js";

const dec = new TextDecoder();
const sheetXml = async (bytes: Uint8Array) => dec.decode((await readZip(bytes)).get("xl/worksheets/sheet1.xml")!);
const roundTrip = async (wb: Workbook) => {
  const b = new Workbook();
  await b.xlsx.load((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer);
  return b.getWorksheet(1)!;
};

test("SHA-512 sheet password hash matches exceljs's (known value)", async () => {
  // from exceljs 4.4's Encryptor.convertPasswordToHash("pässword", "SHA512", salt, 50)
  const salt = new TextEncoder().encode("0123456789abcdef");
  const h = await sheetPasswordSha512("pässword", { salt, spinCount: 50 });
  assert.equal(h.hashValue, "HOCzqSGsVQjyoanBNcC5WJI9oTh9z+aQUO+w8s9J2YJjnJKIaE8dVu5rsLOAzIzLK+Is7GvfxalBg3fPvvRz+w==");
  assert.equal(h.saltValue, btoa("0123456789abcdef"));
  assert.equal(h.algorithmName, "SHA-512");
  await assert.rejects(sheetPasswordSha512("x", { spinCount: -1 }), /spinCount/);
});

test("pageSetup properties read and write the model, with exceljs's defaults", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  assert.equal(ws.pageSetup.orientation, "portrait");
  assert.equal(ws.pageSetup.scale, 100);
  assert.equal(ws.pageSetup.cellComments, "None");
  assert.deepEqual(ws.pageSetup.margins, { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 });
  assert.equal(ws.sheetcraft.pageSetup, undefined);
  ws.pageSetup.orientation = "landscape";
  ws.pageSetup.paperSize = 9;
  ws.pageSetup.fitToPage = true;
  ws.pageSetup.fitToWidth = 1;
  ws.pageSetup.fitToHeight = 0;
  ws.pageSetup.horizontalCentered = true;
  ws.pageSetup.showGridLines = true;
  ws.pageSetup.firstPageNumber = 4;
  ws.pageSetup.cellComments = "atEnd";
  ws.pageSetup.margins = { left: 0.5, top: 2 };
  ws.pageSetup.printArea = "A1:C5&E1:F2";
  ws.pageSetup.printTitlesRow = "1:2";
  ws.pageSetup.printTitlesColumn = "A:A";
  assert.deepEqual(ws.sheetcraft.pageSetup, { orientation: "landscape", paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0, firstPageNumber: 4, useFirstPageNumber: true, cellComments: "atEnd" });
  assert.deepEqual(ws.sheetcraft.printOptions, { horizontalCentered: true, gridLines: true });
  assert.deepEqual(ws.sheetcraft.margins, { left: 0.5, top: 2 });
  assert.deepEqual(ws.sheetcraft.printArea, ["A1:C5", "E1:F2"]);
  assert.deepEqual(ws.sheetcraft.printTitles, { rows: "1:2", columns: "A:A" });
  const back = await roundTrip(wb);
  assert.equal(back.pageSetup.orientation, "landscape");
  assert.equal(back.pageSetup.paperSize, 9);
  assert.equal(back.pageSetup.fitToPage, true);
  assert.equal(back.pageSetup.fitToHeight, 0);
  assert.equal(back.pageSetup.firstPageNumber, 4);
  assert.equal(back.pageSetup.cellComments, "atEnd");
  assert.equal(back.pageSetup.printArea, "A1:C5&E1:F2");
  assert.equal(back.pageSetup.printTitlesRow, "1:2");
  assert.equal(back.pageSetup.printTitlesColumn, "A:A");
  assert.equal(back.pageSetup.margins?.left, 0.5);
  assert.equal(back.pageSetup.margins?.right, 0.7);
  // undefined and the default range clear what was set
  back.pageSetup.printArea = undefined;
  back.pageSetup.orientation = undefined;
  assert.equal(back.sheetcraft.printArea, undefined);
  assert.equal(back.pageSetup.orientation, "portrait");
});

test("assigning pageSetup replaces it; fitToPage is worked out only from addWorksheet options", () => {
  const wb = new Workbook();
  const a = wb.addWorksheet("A", { pageSetup: { fitToWidth: 2, fitToHeight: 3 } });
  assert.equal(a.pageSetup.fitToPage, true);
  const b = wb.addWorksheet("B", { pageSetup: { fitToWidth: 2, scale: 90 } });
  assert.equal(b.pageSetup.fitToPage, false);
  const c = wb.addWorksheet("C");
  c.pageSetup.orientation = "landscape";
  c.pageSetup.printArea = "A1:B2";
  c.pageSetup = { fitToWidth: 2, fitToHeight: 2 };
  assert.equal(c.pageSetup.fitToPage, false);
  assert.equal(c.pageSetup.orientation, "portrait");
  assert.equal(c.pageSetup.printArea, undefined);
  assert.equal(c.sheetcraft.printArea, undefined);
  // exceljs's own spelling of the comments option, and its "None"
  c.pageSetup.cellComments = "asDisplyed" as never;
  assert.equal(c.sheetcraft.pageSetup?.cellComments, "asDisplayed");
  c.pageSetup.cellComments = "None";
  assert.equal(c.sheetcraft.pageSetup?.cellComments, "none");
  assert.equal(c.pageSetup.cellComments, "None");
  // exceljs's own DPI default does not fit Excel's field and is not stored
  c.pageSetup.horizontalDpi = 4294967295;
  assert.equal(c.sheetcraft.pageSetup?.horizontalDpi, undefined);
  c.pageSetup.horizontalDpi = 300;
  assert.equal(c.sheetcraft.pageSetup?.horizontalDpi, 300);
});

test("headerFooter: text, null for none, flags", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  assert.equal(ws.headerFooter.oddHeader, null);
  assert.equal(ws.headerFooter.differentFirst, false);
  ws.headerFooter.oddHeader = "&CTitle";
  ws.headerFooter.firstFooter = "&Lfirst";
  ws.headerFooter.differentFirst = true;
  assert.deepEqual(ws.sheetcraft.headerFooter, { oddHeader: "&CTitle", firstFooter: "&Lfirst", differentFirst: true });
  ws.headerFooter.oddHeader = null;
  assert.equal(ws.sheetcraft.headerFooter?.oddHeader, undefined);
  ws.headerFooter.oddHeader = "&CTitle";
  const back = await roundTrip(wb);
  assert.equal(back.headerFooter.oddHeader, "&CTitle");
  assert.equal(back.headerFooter.firstFooter, "&Lfirst");
  assert.equal(back.headerFooter.differentFirst, true);
  back.headerFooter = { evenFooter: "&Rx", differentOddEven: true };
  assert.deepEqual(back.sheetcraft.headerFooter, { evenFooter: "&Rx", differentOddEven: true });
});

test("properties: tab colour, outline summary, depths", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S", { properties: { tabColor: { argb: "FF112233" }, outlineProperties: { summaryBelow: false, summaryRight: true } } });
  assert.deepEqual(ws.sheetcraft.tabColor, { rgb: "FF112233" });
  assert.deepEqual(ws.sheetcraft.outlineSummary, { below: false, right: true });
  assert.equal(ws.properties.outlineLevelRow, 0);
  ws.getRow(3).outlineLevel = 2;
  ws.getColumn(2).outlineLevel = 1;
  assert.equal(ws.properties.outlineLevelRow, 2);
  assert.equal(ws.properties.outlineLevelCol, 1);
  assert.equal(ws.properties.defaultRowHeight, 15);
  const back = await roundTrip(wb);
  assert.deepEqual(back.properties.tabColor, { argb: "FF112233" });
  assert.deepEqual(back.properties.outlineProperties, { summaryBelow: false, summaryRight: true });
  back.properties.tabColor = undefined;
  assert.equal(back.sheetcraft.tabColor, undefined);
});

test("views: gridlines, zoom, style, right to left; frozen panes kept", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S", { views: [{ state: "frozen", xSplit: 1, ySplit: 2, showGridLines: false, zoomScale: 80, style: "pageBreakPreview", rightToLeft: true, tabSelected: true }] });
  assert.deepEqual(ws.sheetcraft.freeze, { rows: 2, cols: 1 });
  assert.deepEqual(ws.sheetcraft.view, { rightToLeft: true, tabSelected: true, showGridLines: false, zoomScale: 80, view: "pageBreakPreview" });
  const back = await roundTrip(wb);
  assert.deepEqual(back.views[0], { state: "frozen", xSplit: 1, ySplit: 2, topLeftCell: "B3", rightToLeft: true, tabSelected: true, showGridLines: false, zoomScale: 80, style: "pageBreakPreview" });
  back.views = [{ state: "normal" }];
  assert.equal(back.sheetcraft.view, undefined);
  assert.equal(back.sheetcraft.freeze, undefined);
  assert.deepEqual(back.views, []);
});

test("sheetProtection and protect(): exceljs's flags mean allowed", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  assert.equal(ws.sheetProtection, null);
  await ws.protect(undefined, { formatCells: true, insertRows: true, selectLockedCells: false, objects: false });
  assert.deepEqual(ws.sheetcraft.protection, { sheet: true, formatCells: false, insertRows: false, selectLockedCells: true, objects: true });
  assert.deepEqual(ws.sheetProtection, { sheet: true, formatCells: true, insertRows: true, selectLockedCells: false, objects: false });
  const xml = await sheetXml((await wb.xlsx.writeBuffer()) as Uint8Array);
  assert.match(xml, /<sheetProtection sheet="1"[^>]*formatCells="0"/);
  ws.unprotect();
  assert.equal(ws.sheetProtection, null);
  assert.equal(ws.sheetcraft.protection, undefined);
});

test("protect with a password writes a salted SHA-512 hash", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  await ws.protect("secret", { spinCount: 20 });
  const p = ws.sheetcraft.protection!;
  assert.equal(p.algorithmName, "SHA-512");
  assert.equal(p.spinCount, 20);
  const again = await sheetPasswordSha512("secret", { salt: Uint8Array.from(atob(p.saltValue!), (c) => c.charCodeAt(0)), spinCount: 20 });
  assert.equal(again.hashValue, p.hashValue);
  const back = await roundTrip(wb);
  assert.equal(back.sheetProtection?.hashValue, p.hashValue);
  assert.equal((await read((await wb.xlsx.writeBuffer()) as Uint8Array)).sheets[0].protection?.spinCount, 20);
});

test("row.addPageBreak keeps breaks sorted and unique", async () => {
  const wb = new Workbook();
  const ws = wb.addWorksheet("S");
  ws.getRow(20).addPageBreak();
  ws.getRow(10).addPageBreak();
  ws.getRow(10).addPageBreak();
  assert.deepEqual(ws.sheetcraft.rowBreaks, [10, 20]);
  assert.deepEqual(ws.rowBreaks.map((b) => b.id), [10, 20]);
  const back = await roundTrip(wb);
  assert.deepEqual(back.sheetcraft.rowBreaks, [10, 20]);
});
