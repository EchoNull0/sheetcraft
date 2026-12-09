// Streaming writer: rows go out as they are added, so a sheet of any size needs little memory.
import { Workbook, takeCells, type Cell, type CellValue, type RowInfo, type Worksheet } from "./workbook.js";
import { ZipWriter } from "./zip.js";
import { DEFAULT_FONT } from "./styles.js";
import { escapeAttr } from "./xml.js";
import {
  REL, SHEET_DATA, SharedStrings, StyleTable, bookFiles, checkSheets, commentsXml, drawingPart, hyperlinkXml, notesVml, relsXml, rowsXml, sheetFrame, tableParts,
} from "./writer.js";
import { MediaPool } from "./picture.js";
import { relsPath } from "./carry.js";
import { checkSheetTables } from "./table.js";
import { decodeRange } from "./address.js";

export interface WorkbookWriterOptions {
  /**
   * Keep text in one shared table, as Excel does: smaller files when text repeats, but every
   * distinct string stays in memory until close(). By default text is written inside each cell.
   */
  sharedStrings?: boolean;
  /**
   * "always" writes ZIP64 records for every part. Use it when one sheet can pass 4 GiB of XML
   * (tens of millions of cells): a streamed part has to declare ZIP64 before its data, so with
   * "auto" such a sheet ends with a record that strict readers may refuse. Files over 4 GiB in
   * total are fine with "auto".
   */
  zip64?: "auto" | "always";
}

export interface SheetWriterOptions {
  /**
   * The deepest row group level (1-7) the sheet will use. Needed when grouped rows come after the
   * first rows are written, since the outline depth is stored ahead of the rows.
   */
  rowOutlineDepth?: number;
}

/** What the sheets of one WorkbookWriter share. */
interface Shared {
  zip: ZipWriter;
  sst: SharedStrings | null;
  styles: StyleTable;
  date1904: boolean;
  wb: Workbook;
  /** Table names used so far (lower case), and how many tables were written. */
  tableNames: Set<string>;
  tableCount: { n: number };
  tablePaths: string[];
  media: MediaPool;
  /** Image parts already in the zip. */
  mediaWritten: Set<string>;
  drawingCount: { n: number };
  drawingPaths: string[];
  definedNames(): Set<string>;
  /** Throws if a sheet added before this one is still open: sheets are written in order. */
  checkTurn(index: number): void;
  committed(index: number, notes: boolean): void;
  fail(e: unknown): unknown;
}

const enc = new TextEncoder();
/** Rows addRow keeps before writing them out. */
const ROWS_HELD = 1000;

/**
 * Writes an .xlsx file as a stream. Rows are written out as they are added and then forgotten,
 * so memory stays small however many rows there are. Sheets are written one after another.
 *
 * ```ts
 * const w = new WorkbookWriter();
 * const saved = new Response(w.readable).arrayBuffer();     // or pipe w.readable to a file
 * const s = await w.addSheet("Data");
 * for (const r of rows) await s.addRow(r);
 * await w.close();
 * ```
 *
 * Start reading `readable` before adding rows: writes wait until the reader takes the bytes.
 * Workbook settings (`workbook.defaultFont`, `cellStyles`, `date1904`) are fixed when the first
 * sheet is added; `workbook.names` and sheet `state` can change until close().
 */
export class WorkbookWriter {
  /** Holds the workbook settings and the sheets (whose cells are removed once written). */
  readonly workbook = new Workbook();
  /** The .xlsx bytes. */
  readonly readable: ReadableStream<Uint8Array>;
  readonly #out: WritableStreamDefaultWriter<Uint8Array>;
  readonly #zip: ZipWriter;
  readonly #sst: SharedStrings | null;
  #shared?: Shared;
  #settings = "";
  readonly #written: Worksheet[] = [];
  readonly #noteSheets: number[] = [];
  /** Sheets added and not yet committed, in order. */
  readonly #open: SheetWriter[] = [];
  #done = false;
  #error?: unknown;

  constructor(options: WorkbookWriterOptions = {}) {
    const ts = new TransformStream<Uint8Array, Uint8Array>(undefined, undefined, { highWaterMark: 16 });
    this.readable = ts.readable;
    this.#out = ts.writable.getWriter();
    this.#out.closed.catch(() => {});
    this.#zip = new ZipWriter({ write: (c) => this.#out.write(c) }, options.zip64 === "always");
    this.#sst = options.sharedStrings ? new SharedStrings() : null;
  }

  #check() {
    if (this.#error !== undefined) throw this.#error;
    if (this.#done) throw new Error("the workbook writer is closed");
  }

  #fail(e: unknown): unknown {
    if (this.#error === undefined) {
      this.#error = e;
      this.#out.abort(e).catch(() => {});
    }
    return e;
  }

  #settingsKey() {
    const wb = this.workbook;
    return JSON.stringify([wb.date1904, wb.defaultFont ?? null, wb.cellStyles]);
  }

  /** Start the next sheet. The sheets before it are committed first. */
  async addSheet(name?: string, options: SheetWriterOptions = {}): Promise<SheetWriter> {
    this.#check();
    for (const s of [...this.#open]) await s.commit();
    return this.openSheet(name, options);
  }

  /**
   * Start the next sheet, leaving the sheets before it open. Its rows are held until they are
   * all committed: a sheet writes nothing (flush, commit, or addRow once it holds many rows)
   * while one added before it is open.
   */
  openSheet(name?: string, options: SheetWriterOptions = {}): SheetWriter {
    this.#check();
    const wb = this.workbook;
    if (!this.#shared) {
      try {
        this.#shared = {
          zip: this.#zip,
          sst: this.#sst,
          styles: new StyleTable(wb.defaultFont ?? DEFAULT_FONT, undefined, wb.cellStyles),
          date1904: wb.date1904,
          wb,
          tableNames: new Set(),
          tableCount: { n: 0 },
          tablePaths: [],
          media: new MediaPool(),
          mediaWritten: new Set(),
          drawingCount: { n: 0 },
          drawingPaths: [],
          definedNames: () => new Set(wb.names.map((n) => n.name.toLowerCase())),
          checkTurn: (i) => {
            const first = this.#open[0];
            if (first && this.#written.indexOf(first.sheet) < i) throw new Error(`commit sheet "${first.name}" before writing "${this.#written[i].name}": sheets are written in order`);
          },
          committed: (i, notes) => {
            if (notes) this.#noteSheets.push(i + 1);
            this.#open.splice(this.#open.findIndex((s) => s.sheet === this.#written[i]), 1);
          },
          fail: (e) => this.#fail(e),
        };
      } catch (e) {
        throw this.#fail(e);
      }
      this.#settings = this.#settingsKey();
    }
    const d = options.rowOutlineDepth;
    if (d !== undefined && (!Number.isInteger(d) || d < 0 || d > 7)) throw new Error(`bad rowOutlineDepth: ${d} (0-7)`);
    const ws = wb.addSheet(name);
    this.#written.push(ws);
    const sw = new SheetWriter(ws, this.#written.length - 1, this.#shared, d ?? 0);
    this.#open.push(sw);
    return sw;
  }

  /** Commit the open sheet and finish the file. `readable` ends after this. */
  async close(): Promise<void> {
    this.#check();
    for (const s of [...this.#open]) await s.commit();
    this.#done = true;
    try {
      const wb = this.workbook;
      checkSheets(wb);
      if (wb.sheets.length !== this.#written.length || wb.sheets.some((ws, i) => ws !== this.#written[i]))
        throw new Error("sheets were added to or removed from workbook directly; use addSheet()");
      if (this.#settingsKey() !== this.#settings)
        throw new Error("date1904, defaultFont and cellStyles must be set before the first sheet is added");
      const shared = this.#shared!;
      const sst = shared.sst?.list.length ? shared.sst : null;
      for (const n of shared.definedNames()) if (shared.tableNames.has(n)) throw new Error(`defined name "${n}" is also a table name`);
      const files = bookFiles(wb, { sst: !!sst, noteSheets: this.#noteSheets, tables: shared.tablePaths, drawings: shared.drawingPaths, mediaTypes: shared.media.types });
      files.push(["xl/styles.xml", shared.styles.toXml()]);
      if (sst) files.push(["xl/sharedStrings.xml", sst.toXml()]);
      for (const [name, xml] of files) await this.#zip.add(name, enc.encode(xml));
      await this.#zip.finish();
      await this.#out.close();
    } catch (e) {
      throw this.#fail(e);
    }
  }

  /** Stop writing; whoever reads `readable` gets the error. */
  async abort(reason?: unknown): Promise<void> {
    this.#fail(reason ?? new Error("aborted"));
  }
}

/**
 * One sheet of a WorkbookWriter. Add rows with addRow(), or set cells on `sheet` as usual
 * (`s.sheet.cell("B7").style = …`) and call flush(). Rows are written in order: once a row is
 * written it cannot be changed. Column widths, frozen panes and column groups must be set before
 * the first row is written; merges, validations, links and pictures can be added any time before commit().
 */
export class SheetWriter {
  readonly #ctx: Shared;
  readonly #index: number;
  #entry?: { write(chunk: Uint8Array): Promise<void>; close(): Promise<void> };
  #head = "";
  /** Whether the part before the rows has been made. */
  #started = false;
  /** XML made and not yet sent. */
  readonly #queue: Uint8Array[] = [];
  #sending: Promise<void> = Promise.resolve();
  #rowDepth: number;
  /** Last row written. */
  #written = 0;
  #lastAdded = 0;
  readonly #links: string[] = [];
  readonly #hyperlinks: string[] = [];
  readonly #notes: Cell[] = [];
  /** Header cell values of the sheet's tables, kept as their rows go out: the column names come from them. */
  readonly #headers = new Map<number, CellValue>();
  #committed = false;

  /** @internal Use WorkbookWriter.addSheet(). */
  constructor(
    /** The sheet's settings and its cells not yet written. */
    readonly sheet: Worksheet,
    index: number,
    ctx: Shared,
    rowOutlineDepth: number,
  ) {
    this.#index = index;
    this.#ctx = ctx;
    this.#rowDepth = rowOutlineDepth;
  }

  get name(): string {
    return this.sheet.name;
  }

  /** The last row written out so far; rows up to it can no longer change. */
  get writtenRows(): number {
    return this.#written;
  }

  /**
   * Add a row of values after the last row added or written, and return its number. Its cells
   * can still be styled through `sheet` until the next row is added; earlier rows may be written
   * out at any time.
   */
  async addRow(values: CellValue[], info?: RowInfo): Promise<number> {
    this.#check();
    const row = Math.max(this.#lastAdded, this.#written) + 1;
    if (row - 1 - this.#written >= ROWS_HELD) await this.#flush(row - 1);
    values.forEach((v, i) => {
      if (v !== null && v !== undefined) this.sheet.cell(row, i + 1).value = v;
    });
    if (info) Object.assign(this.sheet.row(row), info);
    this.#lastAdded = row;
    return row;
  }

  /** Write out the rows the sheet holds now, up to row `upTo` (all of them by default). */
  flush(upTo = Infinity): Promise<void> {
    this.#check();
    return this.#flush(upTo);
  }

  /** Write the rest of the sheet. Nothing can be added to it after this. */
  async commit(): Promise<void> {
    if (this.#committed) return;
    this.#check();
    await this.#flush(Infinity);
    this.#committed = true;
    const ws = this.sheet;
    const ctx = this.#ctx;
    try {
      const notes = this.#notes;
      const links = this.#links;
      checkSheetTables(ws, ctx.tableNames, ctx.definedNames());
      const dp = drawingPart(ws, ctx.media, ctx.drawingCount);
      const { xml } = sheetFrame(ws, {
        styles: ctx.styles, hyperlinks: this.#hyperlinks.join(""), links: links.length, notes: notes.length > 0, rowDepth: this.#rowDepth, tables: ws.tables.length, drawing: !!dp,
      });
      const at = xml.indexOf(SHEET_DATA);
      if (xml.slice(0, at) !== this.#head)
        throw new Error(`${ws.name}: column settings, frozen panes and column groups must be set before the first row is written`);
      await this.#entry!.write(enc.encode(xml.slice(at + SHEET_DATA.length)));
      await this.#entry!.close();
      const k = this.#index + 1;
      const rels = links.map((t, j) => `<Relationship Id="rId${j + 1}" Type="${REL}/hyperlink" Target="${escapeAttr(t)}" TargetMode="External"/>`);
      if (notes.length) {
        rels.push(
          `<Relationship Id="rId${links.length + 1}" Type="${REL}/comments" Target="../comments${k}.xml"/>`,
          `<Relationship Id="rId${links.length + 2}" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing${k}.vml"/>`,
        );
        await ctx.zip.add(`xl/comments${k}.xml`, enc.encode(commentsXml(ws, notes)));
        await ctx.zip.add(`xl/drawings/vmlDrawing${k}.vml`, enc.encode(notesVml(this.#index, notes)));
      }
      const tp = tableParts(ctx.wb, ws, rels.length + 1, ctx.tableCount, (r, c) => this.#headers.get(r * 16385 + c));
      rels.push(...tp.rels);
      for (const [path, xml] of tp.files) {
        await ctx.zip.add(path, enc.encode(xml));
        ctx.tablePaths.push(path);
      }
      if (dp) {
        rels.push(dp.rel(rels.length + 1));
        await ctx.zip.add(dp.path, enc.encode(dp.out.xml));
        await ctx.zip.add(relsPath(dp.path), enc.encode(relsXml(dp.out.rels)));
        ctx.drawingPaths.push(dp.path);
        for (const [path, data] of ctx.media.parts)
          if (!ctx.mediaWritten.has(path)) {
            ctx.mediaWritten.add(path);
            await ctx.zip.add(path, data);
          }
      }
      if (rels.length) await ctx.zip.add(`xl/worksheets/_rels/sheet${k}.xml.rels`, enc.encode(relsXml(rels)));
      ctx.committed(this.#index, notes.length > 0);
    } catch (e) {
      throw ctx.fail(e);
    }
  }

  #check() {
    if (this.#committed) throw new Error(`${this.sheet.name}: sheet already committed`);
  }

  async #flush(upTo: number): Promise<void> {
    this.render(upTo);
    await this.#send();
  }

  /**
   * @internal Turn the rows held up to `upTo` into XML now, to be sent with the next flush or
   * commit. Text is much smaller than the cells it comes from.
   */
  render(upTo: number): void {
    const ws = this.sheet;
    const ctx = this.#ctx;
    if (!this.#started) ctx.checkTurn(this.#index);
    try {
      if (!this.#started) {
        // The part before the rows is written now, so what it holds is fixed from here on.
        for (const r of ws.rows.values()) this.#rowDepth = Math.max(this.#rowDepth, r.outlineLevel ?? 0);
        const { xml } = sheetFrame(ws, { styles: ctx.styles, hyperlinks: "", links: 0, notes: false, rowDepth: this.#rowDepth });
        this.#head = xml.slice(0, xml.indexOf(SHEET_DATA));
        this.#queue.push(enc.encode(this.#head));
        this.#started = true;
      }
      const cells = takeCells(ws, upTo);
      const rows = [...ws.rows].filter(([n]) => n <= upTo);
      for (const [n] of rows) ws.rows.delete(n);
      if (!cells.length && !rows.length) return;
      let first = Infinity, last = 0;
      for (const c of cells) (first = Math.min(first, c.row)), (last = Math.max(last, c.row));
      for (const [n, r] of rows) {
        first = Math.min(first, n);
        last = Math.max(last, n);
        if ((r.outlineLevel ?? 0) > this.#rowDepth)
          throw new Error(`${ws.name}: row ${n} is at group level ${r.outlineLevel}; pass { rowOutlineDepth: ${r.outlineLevel} } to addSheet()`);
      }
      if (first <= this.#written) throw new Error(`${ws.name}: row ${first} changed after it was written; rows are written in order`);
      const heads = ws.tables.filter((t) => t.headerRow !== false).map((t) => decodeRange(t.ref));
      for (const c of cells) {
        if (heads.some((h) => h.top === c.row && c.col >= h.left && c.col <= h.right)) this.#headers.set(c.row * 16385 + c.col, c.value);
        const h = hyperlinkXml(ws, c, this.#links);
        if (h) this.#hyperlinks.push(h);
        if (c.note !== undefined) this.#notes.push(c);
      }
      const xml = rowsXml(ws, cells, rows, ctx.sst, ctx.styles, ctx.date1904);
      this.#written = last;
      this.#queue.push(enc.encode(xml));
    } catch (e) {
      this.#committed = true;
      throw ctx.fail(e);
    }
  }

  /** Send the XML made so far, one send at a time. */
  #send(): Promise<void> {
    const ctx = this.#ctx;
    this.#sending = this.#sending.then(async () => {
      try {
        this.#entry ??= await ctx.zip.entry(`xl/worksheets/sheet${this.#index + 1}.xml`);
        while (this.#queue.length) await this.#entry.write(this.#queue.shift()!);
      } catch (e) {
        this.#committed = true;
        throw ctx.fail(e);
      }
    });
    return this.#sending;
  }
}
