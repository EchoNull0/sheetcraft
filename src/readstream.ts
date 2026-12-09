// Streaming reader: rows come out one at a time while the sheet is inflated and parsed, so a sheet
// of any size needs little memory. The ZIP is read by offset, so a Blob or file need not be loaded.
import { Cell, type CellValue, type RowInfo, type Workbook } from "./workbook.js";
import { blobSource, bytesSource, entryChunks, readCentral, readEntry, type ByteSource, type ZipFileInfo } from "./zip.js";
import { XmlParser, type XmlElement } from "./xml.js";
import { relType, relsFor, relsPath } from "./carry.js";
import { drawingPaths, readPictures } from "./picture.js";
import { tablePaths } from "./table.js";
import {
  bookPartPaths, commentPaths, readBookInfo, readHyperlinks, readLayout, readNotes, readRow, sheetTables, type SharedFormulas, workbookPath, worksheetPath,
  type CellContext, type SheetPart,
} from "./reader.js";
import type { Note } from "./workbook.js";

/** One row from a streaming read. */
export interface RowData {
  /** 1-based row number. */
  number: number;
  /** Height, hidden and group settings, when the row has any. */
  info?: RowInfo;
  /** The row's cells, left to right. Only cells with something in them (or a note). */
  cells: Cell[];
  /** Values by column: values[0] is column A. Missing cells are null. */
  values: CellValue[];
}

export type ReadSource = Uint8Array | ArrayBuffer | Blob | ByteSource;

/**
 * Reads an .xlsx file a row at a time. Opening reads the workbook settings, styles and shared
 * strings; `rows(sheet)` then parses that sheet as you iterate, keeping only the current rows.
 *
 * ```ts
 * import { openAsBlob } from "node:fs";
 * const book = await WorkbookReader.open(await openAsBlob("big.xlsx"));
 * for await (const row of book.rows("Data")) console.log(row.number, row.values);
 * ```
 *
 * In a browser, pass the File from an <input>. `workbook` holds the settings, cell styles, defined
 * names and the sheets (without cells). Things stored after the rows (merged cells, data
 * validation, links, tables) and the column settings are put on `workbook.sheet(name)` when its rows()
 * has run to the end; links become cells there.
 */
export class WorkbookReader {
  private constructor(
    private readonly src: ByteSource,
    private readonly entries: Map<string, ZipFileInfo>,
    private readonly files: Map<string, Uint8Array>,
    private readonly ctx: CellContext,
    private readonly parts: SheetPart[],
    /** Workbook settings, cell styles, defined names and sheets; cells are not loaded. */
    readonly workbook: Workbook,
  ) {}

  static async open(input: ReadSource): Promise<WorkbookReader> {
    const src =
      input instanceof Uint8Array ? bytesSource(input)
      : input instanceof ArrayBuffer ? bytesSource(new Uint8Array(input))
      : typeof Blob !== "undefined" && input instanceof Blob ? blobSource(input)
      : (input as ByteSource);
    const entries = new Map<string, ZipFileInfo>();
    for (const e of await readCentral(src)) if (!e.name.endsWith("/")) entries.set(e.name, e);
    const files = new Map<string, Uint8Array>();
    const load = async (path: string) => {
      const e = entries.get(path);
      if (e && !files.has(path)) files.set(path, await readEntry(src, e));
    };
    // Relationships first: they say where everything else is. They are small.
    for (const name of entries.keys()) if (name.endsWith(".rels")) await load(name);
    const wbPath = workbookPath(files);
    if (wbPath) {
      await load(wbPath);
      for (const p of bookPartPaths(wbPath, relsFor(files, wbPath), relsFor(files, ""))) await load(p);
    }
    const info = readBookInfo(files);
    return new WorkbookReader(src, entries, files, info.ctx, info.sheets, info.wb);
  }

  /** Sheet names in tab order. */
  get sheetNames(): string[] {
    return this.workbook.sheets.map((s) => s.name);
  }

  /** @internal Whether a sheet (by 0-based index) is a worksheet, not a chartsheet. */
  hasRows(index: number): boolean {
    const ws = this.workbook.sheets[index];
    const part = this.parts.find((p) => p.ws === ws);
    return !!part && worksheetPath(part, (p) => this.entries.has(p)) !== undefined;
  }

  /**
   * The rows of a sheet (by name or 0-based index), in file order. A chartsheet has none. Rows can
   * be read again, and several sheets at once; each pass parses the sheet anew.
   */
  async *rows(sheet: string | number): AsyncGenerator<RowData> {
    const ws = this.workbook.sheet(sheet);
    if (!ws) throw new Error(`no sheet ${typeof sheet === "number" ? `at index ${sheet}` : `named "${sheet}"`}`);
    const part = this.parts.find((p) => p.ws === ws)!;
    const path = worksheetPath(part, (p) => this.entries.has(p));
    if (!path) return;
    const rels = relsFor(this.files, path);
    const notesPaths = commentPaths(rels, (p) => this.entries.has(p));
    const notesFiles = new Map<string, Uint8Array>();
    for (const p of notesPaths) notesFiles.set(p, await readEntry(this.src, this.entries.get(p)!));
    // Notes by row, so a row gets its notes and rows that only have notes still come out.
    const notes = new Map<number, { col: number; note: Note }[]>();
    for (const n of readNotes(notesFiles, notesPaths)) {
      let list = notes.get(n.row);
      if (!list) notes.set(n.row, (list = []));
      list.push(n);
    }
    const noteRows = [...notes.keys()].sort((a, b) => a - b);
    let nextNote = 0;

    const ctx = this.ctx;
    let prev = 0;
    const shared: SharedFormulas = new Map();
    let ready: RowData[] = [];
    const parser = new XmlParser((el: XmlElement, parent: XmlElement) => {
      if (el.name !== "row" || parent.name !== "sheetData") return false;
      let info: RowInfo | undefined;
      const cells = new Map<number, Cell>();
      prev = readRow(
        el, prev, ctx,
        () => (info ??= {}),
        (r, c) => {
          let cell = cells.get(c);
          if (!cell) cells.set(c, (cell = new Cell(r, c)));
          return cell;
        },
        shared,
      );
      ready.push(rowData(prev, info, [...cells.values()]));
      parent.children.length = 0; // whitespace between rows
      return true;
    });

    /** A note-only row, or notes added to a row. */
    const withNotes = (row: RowData): RowData => {
      const list = notes.get(row.number);
      if (!list) return row;
      notes.delete(row.number);
      const byCol = new Map(row.cells.map((c) => [c.col, c]));
      for (const n of list) {
        let cell = byCol.get(n.col);
        if (!cell) byCol.set(n.col, (cell = new Cell(row.number, n.col)));
        cell.note = n.note;
      }
      return rowData(row.number, row.info, [...byCol.values()]);
    };
    const notesBefore = function* (n: number): Generator<RowData> {
      while (nextNote < noteRows.length && noteRows[nextNote] < n) {
        const r = noteRows[nextNote++];
        if (notes.has(r)) yield withNotes(rowData(r, undefined, []));
      }
    };

    const td = new TextDecoder();
    for await (const chunk of entryChunks(this.src, this.entries.get(path)!)) {
      parser.feed(td.decode(chunk, { stream: true }));
      const out = ready;
      ready = [];
      for (const row of out) {
        yield* notesBefore(row.number);
        yield withNotes(row);
      }
    }
    parser.feed(td.decode());
    const doc = parser.end();
    for (const row of ready) {
      yield* notesBefore(row.number);
      yield withNotes(row);
    }
    yield* notesBefore(Infinity);
    // Settings stored around the rows go on the worksheet, replacing what an earlier pass put there.
    ws.columns.clear();
    ws.merges.length = 0;
    ws.validations.length = 0;
    ws.conditionalFormats.length = 0;
    ws.freeze = undefined;
    for (const c of ws.cells()) ws.deleteCell(c.address);
    readLayout(doc, ws, ctx);
    readHyperlinks(doc, rels, ws);
    const tableFiles = new Map<string, Uint8Array>();
    for (const p of tablePaths(rels)) {
      const e = this.entries.get(p);
      if (e) tableFiles.set(p, await readEntry(this.src, e));
    }
    sheetTables(this.workbook, ws, doc, rels, { files: tableFiles, defaults: new Map(), overrides: new Map() }, tableFiles, false);
    // Pictures: the drawing, its relationships, and the images they point at.
    const drawFiles = new Map<string, Uint8Array>();
    const load = async (p: string) => {
      const e = this.entries.get(p);
      if (e && !drawFiles.has(p)) drawFiles.set(p, await readEntry(this.src, e));
    };
    for (const p of drawingPaths(rels)) {
      await load(p);
      await load(relsPath(p));
      for (const r of relsFor(drawFiles, p).values()) if (!r.external && relType(r.type) === "image") await load(r.target);
    }
    ws.pictures.length = 0;
    ws.pictures.push(...readPictures(ws, doc, rels, { files: drawFiles, defaults: new Map(), overrides: new Map() }, (p) => drawFiles.get(p), false));
  }
}

function rowData(number: number, info: RowInfo | undefined, cells: Cell[]): RowData {
  cells.sort((a, b) => a.col - b.col);
  const values: CellValue[] = [];
  for (const c of cells) {
    while (values.length < c.col - 1) values.push(null);
    values[c.col - 1] = c.value;
  }
  const out: RowData = { number, cells, values };
  if (info) out.info = info;
  return out;
}
