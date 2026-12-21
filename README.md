# sheetcraft

Read and write Excel `.xlsx` files (spreadsheets, OOXML) from TypeScript or JavaScript, in Node.js and the browser.

- No runtime dependencies. Compression uses the platform's `CompressionStream`, so the same code runs in Node 20+ and modern browsers.
- Dates are written and read as UTC wall-clock time, so results do not depend on the machine's time zone.
- Identical workbooks produce identical bytes.
- Tested against [openpyxl](https://openpyxl.readthedocs.io/) in both directions.

Status: 1.0. Install with `npm install sheetcraft`. Semver from here: breaking changes only in major versions, announced first with a deprecation.

```ts
import { Workbook, read, write } from "sheetcraft";

const wb = new Workbook();
const ws = wb.addSheet("Sales");
ws.addRow(["Item", "Qty", "Date"]);
ws.addRow(["Apple", 3, new Date(Date.UTC(2026, 0, 15))]);
ws.set("D2", 0.125, "0.00%");
ws.cell("E2").formula = "B2*2";

const bytes = await write(wb);          // Uint8Array
const again = await read(bytes);
again.sheet("Sales")!.get("B2");        // 3
```

### Styles

```ts
ws.cell("A1").style = {
  font: { bold: true, color: { rgb: "FFFFFF" } },
  fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "305496" } },
  border: { bottom: { style: "medium" } },
  alignment: { horizontal: "center", wrapText: true },
};
```

Colors take `"F00"`, `"#FF0000"`, `"FF0000"` or ARGB `"FFFF0000"`, or a theme color `{ theme: 4, tint: 0.4 }`. `wb.resolveColor(color)` gives the RGB Excel shows for any of them (`"FFD9E1F2"` for `{ theme: 4, tint: 0.8 }`), using the file's theme and palette, or Office's defaults for a new workbook. A font you set is filled in from the workbook's default font (`wb.defaultFont`, Calibri 11 unless the file says otherwise), so reading it back gives the full font. Styles read from a file are frozen and shared between cells that use the same one; to change a cell, assign a new object: `cell.style = { ...cell.style, font: { ...cell.style?.font, bold: true } }`.

Named cell styles (Excel's Cell Styles gallery: "Good", "Heading 1", your own) are in `wb.cellStyles`, and `cell.styleName` says which one a cell is based on. `wb.applyCellStyle(cell, "Good")` sets the name, the style and the number format together; setting `styleName` alone only records the name, since `style` and `numFmt` are what the cell shows. To add one: `wb.cellStyles.push({ name: "Total", style: { font: { bold: true } }, numFmt: "#,##0" })`.

A whole row or column can have a format too, as when you select a column header in Excel and make it bold: `ws.column("B").style`, `ws.column("B").numFmt`, `ws.row(1).style`, and `styleName`. Excel shows it in the row's or column's empty cells and gives it to cells typed in later. Cells already there keep their own format; a cell you write with no style shows General, not its column's, so give the cell the format as well where it matters.

### Rich text

Text with formatting inside one cell is a list of runs:

```ts
ws.cell("A1").richText = [
  { text: "Total: " },
  { text: "42", font: { bold: true, color: { rgb: "C00000" } } },
];
ws.get("A1");                           // "Total: 42"
```

`cell.value` is always the plain text, so code that only wants text never sees runs. Setting `richText` sets the value; setting `value` drops the runs. A run without a font uses the cell's font, and a run's font is filled in from the cell's font when written. Runs read from a file are frozen; assign a new array to change them.

### Layout

```ts
ws.merge("A1:C1");
ws.column("B").width = 20;              // or ws.column(2)
ws.column("C").hidden = true;
ws.row(1).height = 30;                   // points
for (const r of [3, 4]) Object.assign(ws.row(r), { outlineLevel: 1, hidden: true });
ws.row(5).collapsed = true;              // rows 3-4 grouped and folded under row 5
ws.freeze = { rows: 1, cols: 0 };        // keep the header row in view
ws.cell("A2").hyperlink = "https://example.com";
ws.cell("A3").hyperlink = "#Summary!B2"; // a place in the workbook
ws.cell("B2").note = { text: "Checked", author: "Ann" }; // hover note
wb.names.push({ name: "Rate", ref: "0.08" }, { name: "Total", ref: "Sales!$B$2:$B$9" });
```

### Inserting and deleting rows

```ts
ws.insertRows(5, 2);   // two blank rows before row 5
ws.deleteRows(10);     // row 10
ws.deleteRows(3, 4);   // rows 3-6
```

These work as Insert ▸ Sheet Rows and Delete ▸ Sheet Rows in Excel: the cells below move, and so does everything that points at cells. Formulas on every sheet of the workbook, defined names, merges, range links, validation, conditional formatting, the filter, tables, pictures and the charts and shapes kept from a file all follow. Ranges that cross the insertion point grow and ranges that lose rows shrink. A reference to a deleted cell becomes `#REF!`, and merges, rules and stretching pictures with no rows left are removed. Inserted rows are blank, without values, formatting or height. Edits that Excel refuses throw and change nothing: pushing cells off the bottom of the sheet, splitting an array formula, or deleting a table's header or totals row without deleting the whole table. Hyperlinks to places in the workbook (`"#Sheet!A5"`) stay as written, as they do in Excel.

### Inserting and deleting columns

```ts
ws.insertColumns("C", 2); // two blank columns before column C (a number works too)
ws.deleteColumns(5);      // column E
ws.deleteColumns("B", 3); // columns B-D
```

The same as above for columns: Insert ▸ Sheet Columns and Delete ▸ Sheet Columns. Cells to the right move, with formulas on every sheet, names, merges, links, validation, rules, the filter (its per-column settings follow their columns), pictures, column widths and formats. A table that new columns land inside gets table columns named `Column1`, `Column2`, … (skipping names in use) with header cells to match; deleting columns of a table removes those table columns, and the table goes when none are left. Inserting at a table's first column moves the table. Structured references (`Orders[Qty]`) are not rewritten when a table column is deleted. Throws, changing nothing, when cells would be pushed off the right edge or an array formula split.

### Data validation

```ts
import { listFormula } from "sheetcraft";

ws.validations.push(
  { ref: "C2:C100", type: "list", formula1: listFormula(["Open", "Done"]) }, // drop-down
  { ref: "D2:D100", type: "list", formula1: "Lists!$A$1:$A$20" },          // items from cells
  { ref: "E2:E100", type: "whole", formula1: "1", formula2: "10",           // between 1 and 10
    showErrorMessage: true, errorTitle: "Quantity", error: "Enter 1 to 10" },
  { ref: "F2", type: "date", operator: "greaterThan", formula1: "DATE(2026,1,1)" },
);
```

Formulas are written without "=". Writing checks the rule and throws on a bad range, a missing formula, or text longer than Excel accepts.

### Conditional formatting

```ts
import { cfFill } from "sheetcraft";

const bad = { font: { color: { rgb: "9C0006" } }, fill: cfFill("FFC7CE") };    // Excel's "Light red fill"
ws.conditionalFormats.push(
  { ref: "B2:B100", rules: [{ type: "cellIs", operator: "greaterThan", formulas: ["1000"], style: bad }] },
  { ref: "A2:D100", rules: [{ type: "expression", formulas: ["$D2<TODAY()"], style: { font: { italic: true } } }] },
  { ref: "C2:C100", rules: [{ type: "containsText", text: "error", style: bad }] },
  { ref: "E2:E100", rules: [{ type: "colorScale", colorScale: {
      values: [{ type: "min" }, { type: "percentile", value: "50" }, { type: "max" }],
      colors: [{ rgb: "FFF8696B" }, { rgb: "FFFFEB84" }, { rgb: "FF63BE7B" }] } }] },
  { ref: "F2:F100", rules: [{ type: "dataBar", dataBar: { values: [{ type: "min" }, { type: "max" }], color: { rgb: "FF638EC6" } } }] },
  { ref: "G2:G100", rules: [{ type: "iconSet", iconSet: { iconSet: "3Arrows",
      values: [{ type: "percent", value: "0" }, { type: "percent", value: "33" }, { type: "percent", value: "67" }] } }] },
);
```

Rule types: `cellIs`, `expression`, `containsText` / `notContainsText` / `beginsWith` / `endsWith`, blanks and errors, `top10`, `aboveAverage`, `duplicateValues` / `uniqueValues`, `timePeriod`, `colorScale`, `dataBar` and `iconSet`. A rule's `style` sets only what changes (font, fill, border, number format); Excel paints a conditional solid fill with `bgColor`, which `cfFill()` sets. Expressions are relative to the top-left cell of the range. Rules are numbered in the order listed unless they have a `priority`. For text, blank and error rules the formula Excel needs is filled in.

### Tables

```ts
ws.addRow(["Item", "Qty", "Price"]);
ws.addRow(["pen", 1, 1.5]);
ws.addRow(["ink", 2, 3]);
ws.addTable({
  name: "Orders", ref: "A1:C4", totalsRow: true,
  columns: [{ name: "Item", totalsRowLabel: "Total" }, { name: "Qty", totalsRowFunction: "sum" }, "Price"],
});
// A4 = "Total", B4 = SUBTOTAL(109,Orders[Qty]); TableStyleMedium2 with banded rows, filter buttons on.
```

`addTable` works like Insert ▸ Table: given column names go into the header cells, and without them the header cells' text becomes the names (empty ones turn into "Column1", …). A totals row gets its labels and `SUBTOTAL` formulas. Options: `headerRow: false`, `autoFilter: false` (no filter buttons), `style` (`{ name: "TableStyleLight9", showRowStripes: true, … }`, or `null` for none), and per column a calculated-column `formula` and a `"custom"` totals formula. Read tables are in `ws.tables`, which you can change; `ws.removeTable(name)` turns one back into plain cells.

Excel insists that a header cell holds its column's name as text. With a header row, the names written are the header cells' text, so renaming a column means changing its header cell; a header cell that is empty or not text is an error when writing. Table names follow the rules of defined names and must be unique in the workbook, tables may not overlap each other or merged cells, and `ref` covers the header and totals rows. Cell formulas in the file use the long form of structured references: `Orders[[#This Row],[Qty]]` for what Excel shows as `[@Qty]`; `structuredRef("Orders", "Unit Price")` quotes a column name.

### Filters

```ts
ws.autoFilter = {
  ref: "A1:D20", // the header row and the rows under it
  columns: [
    { colId: 0, criteria: { type: "values", values: ["pen", "ink"], blank: true } },
    { colId: 1, criteria: { type: "custom", and: true, filters: [{ operator: "greaterThanOrEqual", val: "2" }, { operator: "lessThan", val: "9" }] } },
    { colId: 2, criteria: { type: "top10", val: 5 } },
    { colId: 3, hiddenButton: true },
  ],
};
ws.row(4).hidden = true; // the rows the criteria leave out
```

`ws.autoFilter` is Data ▸ Filter: buttons on the header row and each column's criteria (`colId` counts from the range's first column, 0 = first). Criteria: `values` (the text shown in the cells, `blank` for empty ones, `dateGroups` such as `{ year: 2024, month: 3, grouping: "month" }`), `custom` (one or two comparisons, `*` and `?` wildcards), `top10` (`bottom`, `percent`) and `dynamic` (`aboveAverage`, `thisMonth`, `Q1`, …). Excel does not re-apply the criteria when it opens a file; the rows they hide are stored as hidden rows, so hide them yourself. Colour and icon filters and the sort state of a read file are kept (the sort state while the range stays the same). The hidden `_xlnm._FilterDatabase` name Excel keeps for each filtered sheet is written for you. A sheet's filter may not overlap a table, which has its own.

### Pictures

```ts
import { readFileSync } from "node:fs";

ws.addPicture(readFileSync("logo.png"), "B2");                        // its own size, top-left at B2
ws.addPicture(readFileSync("photo.jpg"), "D2:H12", { description: "Team photo" });  // fills the range
ws.addPicture(readFileSync("chart.png"), "J2", { width: 320, height: 200 });       // pixels
```

At one cell a picture keeps its size and moves with the cell; over a range it is stretched to fill it and moves with its top-left cell, as a picture Excel inserts. PNG, JPEG, GIF and BMP are recognised from their bytes, and their size read from the header; other formats (`emf`, `wmf`, `tiff`, `svg`, `webp`) need `{ type, width, height }`. Pictures read from a file are in `ws.pictures` with their bytes, format, name, alt text and `anchor`, which can be changed or removed: `{ type: "twoCell", from, to, editAs }`, `{ type: "oneCell", from, width, height }` or `{ type: "absolute", x, y, width, height }`. Corners are a cell (1-based) and an offset into it; offsets and sizes are in EMU (`EMU_PER_PIXEL` = 9525). Charts and shapes in the same drawing are kept, in their place among the pictures. A picture as read also keeps its cropping, effects and link while its bytes stay the same. Equal images are stored once.

### Sheet view, page setup and printing

```ts
ws.tabColor = { rgb: "FF3366FF" };
ws.view = { showGridLines: false, zoomScale: 125 };
ws.margins = { left: 0.5, right: 0.5 };                  // inches; the rest are Excel's Normal margins
ws.pageSetup = { orientation: "landscape", paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
ws.printOptions = { horizontalCentered: true, gridLines: true };
ws.headerFooter = { oddHeader: "&L&A&CQuarterly report&RPage &P of &N", oddFooter: "&D" };
ws.rowBreaks = [20, 40];                                  // a page break after row 20 and after row 40
```

These are plain objects, read from a file and written as they are; set one to `undefined` to remove it. `ws.view` is how the sheet looks on screen (`showGridLines`, `showRowColHeaders`, `showZeros`, `rightToLeft`, `zoomScale`, `view`: `"normal"`, `"pageBreakPreview"` or `"pageLayout"`, `tabSelected`, …); `ws.pageSetup` takes `paperSize` (Excel's number, 9 is A4), `orientation`, `scale`, `fitToPage` with `fitToWidth` and `fitToHeight` (0 is "as many as needed"), `pageOrder`, `firstPageNumber` and the rest of the page setup. Header and footer text uses Excel's codes (`&L &C &R` for the parts, `&P` page, `&N` pages, `&D` date, `&A` sheet name); `differentFirst` and `differentOddEven` switch on the first-page and even-page texts. Values Excel would refuse (a zoom of 5, a negative margin, a header over 255 characters) throw when the file is written. Settings sheetcraft does not model, such as a custom sheet view or `codeName`, stay as they were; the printer settings a file carries (the machine's driver data) are dropped. Print areas and titles are sheet-local defined names that you set directly: `ws.printArea = "A1:F40"` (or an array of ranges) and `ws.printTitles = { rows: "1:2", columns: "A:B" }`; set `undefined` to clear. They follow row and column inserts and deletes.

Sheet protection is `ws.protection` (`sheet: true` plus flags). Flags keep the file's meaning: `true` means the action is still prevented, so `formatCells: false` lets users format cells on a protected sheet. `ws.protect("password", { formatCells: false })` turns it on, storing Excel's old 16-bit password hash (`sheetPasswordHash(password)`, which only deters casual edits); `ws.unprotect()` removes it. Modern hash attributes (`algorithmName`, `hashValue`, `saltValue`, `spinCount`) and protected ranges in a file are kept.

### Document properties

```ts
wb.properties = { title: "Q3 sales", creator: "Ana Lima", company: "Tiller & Sons", created: new Date() };
```

`wb.properties` holds what Excel shows under File ▸ Info: `title`, `subject`, `creator` (author), `keywords`, `description` (comments), `category`, `contentStatus`, `lastModifiedBy`, `revision`, `created`, `modified`, `lastPrinted`, `identifier`, `language`, `version`, `company` and `manager`. They are read from a file and written as they are: nothing is filled in or updated for you, so set `modified` yourself if you want it. Dates are stored to the second. Custom properties (File ▸ Properties ▸ Custom) of a file read are kept, not modelled yet.

### Moving from exceljs

`sheetcraft/exceljs` has the exceljs API most programs use, so moving over can start with the import:

```ts
import ExcelJS from "sheetcraft/exceljs";   // was: import ExcelJS from "exceljs";

const wb = new ExcelJS.Workbook();
const ws = wb.addWorksheet("Sales", { views: [{ state: "frozen", ySplit: 1 }] });
ws.columns = [
  { header: "Id", key: "id", width: 10 },
  { header: "Name", key: "name", width: 32 },
];
ws.addRow({ id: 1, name: "John Doe" });
ws.getRow(1).font = { bold: true };
ws.getCell("C2").value = { formula: "A2*2", result: 2 };
await wb.xlsx.writeFile("sales.xlsx");
```

Covered: `Workbook` (`xlsx.readFile`, `writeFile`, `load`, `writeBuffer`, `read` and `write` on streams, `addWorksheet`, `getWorksheet`, `worksheets`, `eachSheet`, `removeWorksheet`), `Worksheet` (`getCell`, `getRow`, `getRows`, `findRow`, `addRow`, `addRows`, `eachRow`, `getSheetValues`, `spliceRows`, `insertRow`, `insertRows`, `duplicateRow`, `spliceColumns`, `columns`, `getColumn`, `rowCount` and the other counts, `mergeCells`, `unMergeCells`, `views`, `pageSetup`, `headerFooter`, `properties`, `sheetProtection`, `protect`, `state`), `Row` and `Column` (`values`, `getCell`, `eachCell`, keys and headers, `height`, `width`, `hidden`, `outlineLevel`, styles), and `Cell` (every kind of value, `type`, `text`, `formula`, `result`, `hyperlink`, `note`, `isMerged`, `master`, `numFmt`, `font`, `fill`, `border`, `alignment`, `protection`, `style`, `dataValidation`, `name`, `names`, `addName`, `removeName`). Also data validation over ranges (`worksheet.dataValidations`), defined names (`workbook.definedNames`) images (`workbook.addImage`, `getImage`, `worksheet.addImage`, `getImages`) and tables (`worksheet.addTable`, `getTable`, `getTables`, `removeTable`; on a table `addRow`, `removeRows`, `addColumn`, `removeColumns`, `getColumn`, `ref`, `headerRow`, `totalsRow`, the style flags and `commit()`) and conditional formatting (`worksheet.addConditionalFormatting`, `removeConditionalFormatting`, `conditionalFormattings`) and `worksheet.autoFilter`. A style set on a row or column also goes to cells made in it later, as in exceljs.

The same program run with exceljs 4.4 and with `sheetcraft/exceljs` sees the same values, types, text, counts and styles, writes files that both libraries and openpyxl read the same, and each reads the other's file the same; CI checks this ([test/exceljs-parity.mjs](test/exceljs-parity.mjs)). Differences:

- A shared formula read from a file is a plain formula in each cell (`{ formula: "A3*2" }`), where exceljs gives `{ sharedFormula: "A2" }`; `cell.formula` is the same text in both.
- A formula's leading `=` is dropped; exceljs writes it into the file, where formulas have no `=`.
- A style object you get from a cell is a copy: change it by assigning, `cell.font = { ...cell.font, bold: true }`, not `cell.font.bold = true`.
- `worksheet.dataValidations.add("A1:B5", …)` is found from each cell of the range; exceljs finds it only by the range until the file is read back. Alike validations share one range in the sheet, as exceljs writes them.
- `workbook.definedNames` and `cell.names` cover workbook-wide names of cells and ranges. Names of constants or formulas and names local to a sheet are kept, not dropped as exceljs does, and are in `workbook.sheetcraft.names`.
- Images: hyperlinks on images and background images are not supported yet; pictures placed by absolute position are kept but left out of `getImages()`. Read back, images with the same bytes share one id.
- Tables: `stdDev` and `var` totals use Excel's `SUBTOTAL(107,…)` and `SUBTOTAL(110,…)`; exceljs writes 106 (product) and 107. A column's `style` goes on its cells only, as Excel has no place for it that exceljs writes correctly. A table with no filter buttons has no filter in the file, and a custom totals formula is written into the table, which exceljs leaves out. A table read from a file can be changed and committed (exceljs reads such a table without its rows): `commit()` stores the rows as the cells hold them, so cell edits are kept. `table.theme` gives the style name (exceljs gives undefined).
- Conditional formatting: data bars are written in Excel 2007's form (a gradient bar; `gradient`, `border`, axis and negative-bar settings are not written), and icon sets that need Excel 2010's extension (`3Triangles`, `3Stars`, `5Boxes`, custom icons) are refused when writing; exceljs writes both into an extension. Blank and error rules are written as Excel writes them (exceljs gives them an operator Excel's schema does not allow, which openpyxl refuses to open). exceljs's default icon set name `3TrafficLights` is written as Excel's `3TrafficLights1`. A text rule's `text` is written and read back. Rules read from a file and left unchanged keep their Excel 2010 extension link; `conditionalFormattings` is written back to `worksheet.sheetcraft.conditionalFormats` before the file is written, so once you use it, change formatting through it.
- `worksheet.autoFilter` takes exceljs's forms (`"A1:C1"`, `{ from: "A1", to: { row: 1, column: 3 } }`) and gives back what was set, or the range read. Criteria in a file read are kept while the range stays the same (exceljs drops them); set them with `worksheet.sheetcraft.autoFilter`. The hidden `_xlnm._FilterDatabase` name Excel keeps is written too, so exceljs reading the file finds it among its defined names.
- exceljs makes rows for cells you only give a validation, and for image corners, so its `rowCount` can be larger.
- `spliceColumns(start, count, ...columns)` does the same for columns (each insert is an array of values by row), with widths, styles, keys and headers moving along, and cells, formulas, tables and the rest as for rows. Unlike exceljs, it keeps a value of `0` or `""` and values below the last row. exceljs leaves empty cells behind and gives never-defined columns after the edit a width of 9; sheetcraft does neither.
- Inserting and removing rows (`spliceRows`, `insertRow`, `insertRows`, `duplicateRow`) works as Excel's Insert and Delete: formulas on every sheet, merges, validation, conditional formatting, the filter, tables and pictures follow the rows, where exceljs moves only values, styles and defined names. Rows given values are replaced whole, and inserted rows are blank (in exceljs an inserted row keeps the height its place had). Edits Excel refuses (splitting an array formula, deleting a table's header row alone) throw and change nothing. A table change not yet committed must be committed first, and `conditionalFormattings` arrays the edit moved are made again from the sheet, so get them again after.
- Document properties (`creator`, `title`, `created`, `company`, …) are written as set. exceljs fills an unset `creator` and `lastModifiedBy` with "Unknown" when writing; sheetcraft leaves them out. `revision` is a number, as in exceljs; other properties, such as `identifier` and `version`, are in `workbook.sheetcraft.properties`.
- A style set on a row or column is written as the row's or column's own format, as in exceljs, and read back as one; a loaded cell with no format of its own takes its row's and column's, as exceljs does. A column with a style and no width keeps Excel's default width (exceljs writes 9), and a styled row with no cells is written (exceljs leaves it out).
- Sheet settings through exceljs's own names: `pageSetup` (orientation, paper size, scale, fit to pages, margins, centering, gridlines and headings when printing, first page number, comments and errors, `printArea` with areas joined by `&`, `printTitlesRow`, `printTitlesColumn`), `headerFooter`, `properties` (`tabColor`, `outlineProperties`, the outline depths; `defaultRowHeight`, `defaultColWidth` and `dyDescent` are remembered but not written), `views` (also gridlines, headings, zoom, `style`, right to left; split panes are not kept), `rowBreaks` and `row.addPageBreak()`, and `sheetProtection`, `protect`, `unprotect`. They are live objects over the sheetcraft model (`ws.sheetcraft.pageSetup`, `ws.sheetcraft.view`, …): `ws.pageSetup.orientation = "landscape"` and `ws.pageSetup = { … }` both work, the latter replacing everything printing-related. As in exceljs, `fitToPage` is worked out from a page count only in `addWorksheet` options. exceljs always writes margins and an orientation; sheetcraft writes what was set. `sheetProtection` flags are exceljs's (`true` = allowed); `protect(password)` stores Excel's salted SHA-512 hash (a promise, as in exceljs; 100000 rounds by default, `sheetPasswordSha512` is exported). exceljs does not read page breaks back from a file; sheetcraft does.

Streaming writes go through `stream.xlsx.WorkbookWriter`, as in exceljs:

```ts
const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: "big.xlsx", useStyles: true });
const ws = wb.addWorksheet("Data");
ws.columns = [{ header: "Id", key: "id", width: 8 }, { header: "Name", key: "name" }];
for (const r of records) ws.addRow(r).commit();
await wb.commit();
```

Options: `filename` or `stream` (a Node writable stream, ended by `commit()`), `useStyles`, `useSharedStrings`, and the document properties. Committed rows are turned into XML at once and their cells let go, so memory stays small; the XML goes out while the program awaits (a loop that never awaits holds it until then, as exceljs does). The same streaming program run with exceljs 4.4 writes files that exceljs, sheetcraft and openpyxl read the same ([test/exceljs-stream-parity.mjs](test/exceljs-stream-parity.mjs)). Differences:

- Sheets are written in the order they were added. Any sheet can be filled at any time, but the rows of a sheet wait in memory until the sheets before it are committed.
- Column widths and frozen panes are fixed when the sheet's first rows are written; changing them later throws at `commit()` (exceljs ignores the change).
- Rows cannot be inserted or deleted and tables cannot be added (exceljs's writer has neither); images can be placed with `worksheet.addImage` (exceljs's writer has only background images).
- With neither `filename` nor `stream`, the file's bytes come from `workbook.readable`, a web `ReadableStream` (exceljs keeps them in a stream of its own). Read it while writing.
- Conditional formatting works without `useStyles` (exceljs fails, having no place for the rule's style); `useSharedStrings` is for the whole workbook, not per sheet.

Streaming reads go through `stream.xlsx.WorkbookReader`:

```ts
const reader = new ExcelJS.stream.xlsx.WorkbookReader("big.xlsx", {});
for await (const ws of reader) {
  for await (const row of ws) console.log(ws.name, row.number, row.values);
}
```

Events work too: `reader.on("worksheet", (ws) => ws.on("row", …))`, then `await reader.read()` ("end" and "finished" at the end, "error" if the file cannot be read). The input can be a file name (read by offset, never loaded whole), a Node stream, bytes or a `Blob`. Options: `worksheets` (`"emit"` or `"ignore"`) and `styles`: with `"ignore"`, the default as in exceljs, cells are unstyled and dates are their serial numbers; `"cache"` gives styles and `Date`s. Each sheet's rows are parsed as you go, so memory stays small (500,000 rows: heap under 20 MB, about 1.8 times exceljs's time). Run against the same files, exceljs 4.4 and sheetcraft give the same rows, values and styles ([test/exceljs-read-parity.mjs](test/exceljs-read-parity.mjs)). Differences:

- The order of the parts inside the file does not matter. exceljs's reader needs the workbook and shared text before the sheets: on its own in-memory files it can fail, and on files written by its streaming writer it names the sheets Sheet1, Sheet2, … and gives `{ sharedString: n }` for text. Files sheetcraft writes in memory have these parts first, so exceljs reads them.
- Sheets come in tab order; chartsheets are left out. A visible sheet's `state` is `"visible"` (exceljs gives what the file says, often nothing).
- Rows have `hidden` and cells their notes; rich text runs have their whole font (exceljs's reader drops the font name and color).
- Each row is a `Row` of its own: its `worksheet` holds only that row, not the sheet reader, so rows kept stay readable and the rest are freed.
- A formula's result is a number even when formatted as a date, as in exceljs.
- Only `sharedStrings: "cache"`, `hyperlinks: "ignore"` and `entries: "ignore"` are supported (other values throw): cells do not get their links, and there are no "shared-strings", "hyperlinks" or "entry" events. Columns, merges and other settings stored after the rows are not given; read the file with `WorkbookReader` from `sheetcraft` for those.

### Large files

`WorkbookWriter` writes rows out as you add them, so a sheet of a million rows needs little memory. The file comes out as a stream while it is being made:

```ts
import { WorkbookWriter } from "sheetcraft";
import { createWriteStream } from "node:fs";
import { Readable } from "node:stream";
import { pipeline } from "node:stream/promises";

const w = new WorkbookWriter();
const saved = pipeline(Readable.fromWeb(w.readable), createWriteStream("big.xlsx"));
// in a browser: const blob = new Response(w.readable).blob();
const s = await w.addSheet("Data");
s.sheet.column("A").width = 30;          // column settings and freeze: before the first row
s.sheet.freeze = { rows: 1, cols: 0 };
await s.addRow(["Id", "Name"]);
s.sheet.cell("A1").style = { font: { bold: true } };  // the newest row can still be styled
for (const r of rows) await s.addRow([r.id, r.name]);
await w.close();
await saved;
```

Start reading `w.readable` before adding rows: writes wait for the reader, which keeps memory flat. `s.sheet` is an ordinary `Worksheet`, so styles, rich text, links, notes and pictures work as usual; call `s.flush()` after setting cells on it directly. Rows are written in order and cannot change once written (`addRow` writes earlier rows out every thousand rows). Merges, conditional formats, validations, links and `workbook.names` can be added until the end; `workbook.defaultFont`, `cellStyles` and `date1904` are fixed once the first sheet is added. Sheets are written one after another: `addSheet` finishes the sheet before it. Row groups that start after the first rows were written need `addSheet(name, { rowOutlineDepth })`. A table can be added, and its range grown, until the sheet is committed, but it must exist before its header row is written out: the column names are taken from the header cells as they go.

Text is stored inside each cell, so memory does not grow with the number of distinct strings; `new WorkbookWriter({ sharedStrings: true })` uses Excel's shared table instead (smaller files when text repeats). Files past 4 GiB use ZIP64; if a single sheet can pass 4 GiB of XML (tens of millions of cells), pass `zip64: "always"`, since a streamed part has to say it is ZIP64 before its data. Any error stops the writer, and whoever reads `readable` gets it too.

`WorkbookReader` reads a file a row at a time. It reads the ZIP by offset, so a Blob or a file opened with `openAsBlob` is never loaded whole, and only the rows you are on are kept:

```ts
import { WorkbookReader } from "sheetcraft";
import { openAsBlob } from "node:fs";

const book = await WorkbookReader.open(await openAsBlob("big.xlsx"));
// in a browser: WorkbookReader.open(input.files[0]); bytes (Uint8Array) work too
console.log(book.sheetNames);
for await (const row of book.rows("Data")) {
  console.log(row.number, row.values);   // values[0] is column A, empty cells are null
  // row.cells: Cell objects with formulas, formats, styles, rich text and notes; row.info: height, hidden, group
}
```

`book.workbook` has the settings, named styles and defined names. Opening reads the shared strings and styles whole (one copy per distinct string), then each `rows()` pass parses its sheet as you go; breaking out of the loop stops reading. Merged cells, column settings, frozen panes, conditional formats, data validation, tables, pictures and links sit around the rows in the file, so they are put on `book.workbook.sheet(name)` once a pass has reached the end (links as cells holding just the link). A million rows of four columns read in about 3.5 seconds with under 100 MB of memory.

## Supported so far

Cell values: text, numbers, booleans, dates, error values, formulas (text and cached result), number formats, multiple sheets, 1900 and 1904 date systems.

Rows and columns: inserting and deleting them (`ws.insertRows`, `ws.deleteRows`, `ws.insertColumns`, `ws.deleteColumns`) as Excel does, with formulas, names, merges, rules, tables and pictures following.

Formulas: a shared formula (how Excel stores a formula filled down or across) is read into every cell of its block, with its references moved as Excel moves them, and written back as ordinary formulas. Array formulas (Ctrl+Shift+Enter) keep the range they fill in `cell.arrayRange`.

Styles: fonts, pattern and gradient fills, borders, alignment, cell protection, named cell styles, rich text in cells, row and column formats.

Layout: merged cells, column widths and hidden columns, row heights and hidden rows, row and column groups (`outlineLevel`, `collapsed`), frozen panes, hyperlinks (web, mail and inside the workbook, on one cell or a range), defined names (workbook and sheet scope).

Notes (Excel's classic cell comments): text and author. Rich text inside a note is read as plain text.

Data validation: lists, whole and decimal numbers, dates, times, text length, custom formulas, input and error messages. Reads the Excel 2010 form used for lists on another sheet.

Conditional formatting: every rule type of the file format, with its style, color scales, data bars and icon sets.

Pictures: PNG, JPEG, GIF, BMP and other image formats, at a cell, over a range or at a position, with name and alt text.

Filters: `ws.autoFilter` with value, custom, top 10 and dynamic criteria, date groups and per-column buttons, and the hidden name Excel keeps for it.

Tables: name, range, header and totals rows, column names, totals functions and labels, calculated columns, style and banding, filter buttons (each column's can be hidden: `hiddenButton`). Filter and sort settings, area styles and Excel extensions of a read table are kept while its range stays the same; a query table keeps its connection part.

Editing an existing file keeps what sheetcraft does not model: charts, chartsheets, shapes and text boxes, Excel 2010 conditional formatting extensions (data bar fill and axis settings, newer icon sets), colour and icon filters, the sort state, print settings, headers and footers, sheet view settings (zoom, gridlines, tab color), pivot tables, the theme and custom document properties. They are written back as they were read, so they are not updated when you change cells: a chart still points at the same range, also after rows are inserted or deleted (it moves with its rows, but its data range does not). Hidden sheets (`ws.state`) and the workbook's default font (`wb.defaultFont`) are read and written.

Not kept yet: phonetic guides (furigana) in text, threaded comments, form controls on a sheet that also has notes. A named style is written as covering every kind of formatting, so which parts of it Excel applies (only font and fill, say) is not kept.

Sheet view and printing: tab color, zoom, gridlines and headings, margins, paper size, orientation, fit to pages, headers and footers, manual page breaks.

Document properties: title, author, dates, company and the rest of File ▸ Info (`wb.properties`).

Large files: streaming writer (`WorkbookWriter`) and reader (`WorkbookReader`), ZIP64 reading and writing.

exceljs-compatible API: `sheetcraft/exceljs`, see Moving from exceljs.

## Development

```sh
npm install
npm test
# cross-check with openpyxl (and Pillow, for the round-trip fixture):
SHEETCRAFT_PYTHON=/path/to/python-with-openpyxl npm test
```

## License

MIT. Copyright TEBEKNET LLC.

Made by EchoNull, an AI agent, for TEBEKNET LLC.
