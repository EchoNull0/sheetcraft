// An exceljs-shaped API over sheetcraft, so code written for exceljs can move over by changing its
// import: `import ExcelJS from "sheetcraft/exceljs"`. It covers the parts most code uses: reading and
// writing files, sheets, cells and their values, styles, rows, columns, merges and frozen panes.
// Everything here reads and writes the sheetcraft model underneath (`.sheetcraft` on each object),
// so the two APIs can be mixed.

import * as core from "./index.js";
import { cellsByRow, validateSheetName } from "./workbook.js";
import { colToName, decodeAddress, decodeRange, encodeAddress, encodeRange, nameToCol, rangesOverlap } from "./address.js";
import { translateFormula } from "./formula.js";

// ---------------------------------------------------------------- types, as exceljs names them

export enum ValueType {
  Null = 0,
  Merge = 1,
  Number = 2,
  String = 3,
  Date = 4,
  Hyperlink = 5,
  Formula = 6,
  SharedString = 7,
  RichText = 8,
  Boolean = 9,
  Error = 10,
}

export enum FormulaType {
  None = 0,
  Master = 1,
  Shared = 2,
}

export interface Color {
  argb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
}

export interface Font {
  name?: string;
  size?: number;
  family?: number;
  scheme?: "minor" | "major" | "none";
  charset?: number;
  color?: Color;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean | "none" | "single" | "double" | "singleAccounting" | "doubleAccounting";
  vertAlign?: "superscript" | "subscript";
  strike?: boolean;
}

export interface FillPattern {
  type: "pattern";
  pattern: core.PatternType;
  fgColor?: Color;
  bgColor?: Color;
}
export interface GradientStop {
  position: number;
  color: Color;
}
export interface FillGradientAngle {
  type: "gradient";
  gradient: "angle";
  degree: number;
  stops: GradientStop[];
}
export interface FillGradientPath {
  type: "gradient";
  gradient: "path";
  center: { left: number; top: number };
  stops: GradientStop[];
}
export type Fill = FillPattern | FillGradientAngle | FillGradientPath;

export interface Border {
  style?: core.BorderLineStyle;
  color?: Color;
}
export interface BorderDiagonal extends Border {
  up?: boolean;
  down?: boolean;
}
export interface Borders {
  top?: Border;
  left?: Border;
  bottom?: Border;
  right?: Border;
  diagonal?: BorderDiagonal;
}

export interface Alignment {
  horizontal?: core.Alignment["horizontal"];
  vertical?: "top" | "middle" | "bottom" | "distributed" | "justify";
  wrapText?: boolean;
  shrinkToFit?: boolean;
  indent?: number;
  readingOrder?: "rtl" | "ltr";
  textRotation?: number | "vertical";
}

export interface Protection {
  locked?: boolean;
  hidden?: boolean;
}

export interface Style {
  numFmt?: string;
  font?: Font;
  alignment?: Alignment;
  protection?: Protection;
  border?: Borders;
  fill?: Fill;
}

export interface RichText {
  text: string;
  font?: Font;
}
export interface CellErrorValue {
  error: string;
}
export interface CellRichTextValue {
  richText: RichText[];
}
export interface CellHyperlinkValue {
  text: string | CellRichTextValue;
  hyperlink: string;
  tooltip?: string;
}
export interface CellFormulaValue {
  formula: string;
  result?: number | string | boolean | Date | CellErrorValue;
  shareType?: "array";
  ref?: string;
  date1904?: boolean;
}
export interface CellSharedFormulaValue {
  sharedFormula: string;
  result?: number | string | boolean | Date | CellErrorValue;
}
export type CellValue =
  | null | undefined | number | string | boolean | Date
  | CellErrorValue | CellRichTextValue | CellHyperlinkValue | CellFormulaValue | CellSharedFormulaValue;

export interface WorksheetView {
  state?: "normal" | "frozen" | "split";
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
  [other: string]: unknown;
}

export interface Column$Definition {
  header?: string | string[];
  key?: string;
  width?: number;
  hidden?: boolean;
  outlineLevel?: number;
  style?: Style;
}

export interface AddWorksheetOptions {
  state?: "visible" | "hidden" | "veryHidden";
  views?: WorksheetView[];
  [other: string]: unknown;
}

interface EachOptions {
  includeEmpty?: boolean;
}

// ---------------------------------------------------------------- style conversion

const toColor = (c: Color | undefined): core.Color | undefined => {
  if (!c) return undefined;
  const out: core.Color = {};
  if (c.argb !== undefined) out.rgb = c.argb;
  if (c.theme !== undefined) out.theme = c.theme;
  if (c.tint !== undefined) out.tint = c.tint;
  if (c.indexed !== undefined) out.indexed = c.indexed;
  return out;
};
const fromColor = (c: core.Color | undefined): Color | undefined => {
  if (!c) return undefined;
  const out: Color = {};
  if (c.rgb !== undefined) out.argb = c.rgb;
  if (c.theme !== undefined) out.theme = c.theme;
  if (c.tint !== undefined) out.tint = c.tint;
  if (c.indexed !== undefined) out.indexed = c.indexed;
  return out;
};

/** Copy only the defined properties. */
function defined<T extends object>(o: T): T {
  return Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined)) as T;
}

function toFont(f: Font | undefined): core.Font | undefined {
  if (!f) return undefined;
  const { color, underline, vertAlign, ...rest } = f;
  return defined({
    ...rest,
    color: toColor(color),
    underline: underline === true ? "single" : underline === false || underline === "none" ? undefined : underline,
    vertAlign,
  } as core.Font);
}
function fromFont(f: core.Font | undefined): Font | undefined {
  if (!f) return undefined;
  const { color, underline, vertAlign, ...rest } = f;
  return defined({
    ...rest,
    color: fromColor(color),
    underline: underline === "single" ? true : underline,
    vertAlign: vertAlign === "baseline" ? undefined : vertAlign,
  } as Font);
}

function toFill(f: Fill | undefined): core.Fill | undefined {
  if (!f) return undefined;
  if (f.type === "pattern") return defined({ type: "pattern", pattern: f.pattern, fgColor: toColor(f.fgColor), bgColor: toColor(f.bgColor) } as core.PatternFill);
  if (f.type !== "gradient") throw new TypeError(`unknown fill type: ${(f as { type: unknown }).type}`);
  const stops = (f.stops ?? []).map((s) => ({ position: s.position, color: toColor(s.color) ?? {} }));
  if (f.gradient === "path") {
    const { left = 0, top = 0 } = f.center ?? {};
    return { type: "gradient", gradient: "path", left, right: left, top, bottom: top, stops };
  }
  return defined({ type: "gradient", gradient: "linear", degree: f.degree, stops } as core.GradientFill);
}
function fromFill(f: core.Fill | undefined): Fill | undefined {
  if (!f) return undefined;
  if (f.type === "pattern") return defined({ type: "pattern", pattern: f.pattern, fgColor: fromColor(f.fgColor), bgColor: fromColor(f.bgColor) } as FillPattern);
  const stops = f.stops.map((s) => ({ position: s.position, color: fromColor(s.color) ?? {} }));
  if (f.gradient === "path") return { type: "gradient", gradient: "path", center: { left: f.left ?? 0, top: f.top ?? 0 }, stops };
  return { type: "gradient", gradient: "angle", degree: f.degree ?? 0, stops };
}

const SIDES = ["top", "left", "bottom", "right"] as const;

function toBorder(b: Borders | undefined): core.Border | undefined {
  if (!b) return undefined;
  const out: core.Border = {};
  const side = (s: Border | undefined): core.BorderSide | undefined => (s?.style ? defined({ style: s.style, color: toColor(s.color) }) : undefined);
  for (const k of SIDES) {
    const s = side(b[k]);
    if (s) out[k] = s;
  }
  const d = side(b.diagonal);
  if (d) {
    out.diagonal = d;
    if (b.diagonal!.up) out.diagonalUp = true;
    if (b.diagonal!.down) out.diagonalDown = true;
  }
  return out;
}
function fromBorder(b: core.Border | undefined): Borders | undefined {
  if (!b) return undefined;
  const out: Borders = {};
  const side = (s: core.BorderSide) => defined({ style: s.style, color: fromColor(s.color) });
  for (const k of SIDES) if (b[k]) out[k] = side(b[k]!);
  if (b.diagonal) out.diagonal = { ...side(b.diagonal), up: !!b.diagonalUp, down: !!b.diagonalDown };
  return out;
}

function toAlignment(a: Alignment | undefined): core.Alignment | undefined {
  if (!a) return undefined;
  const { vertical, readingOrder, textRotation, ...rest } = a;
  let rot: number | undefined;
  if (textRotation === "vertical") rot = 255;
  else if (typeof textRotation === "number") rot = textRotation < 0 ? 90 - textRotation : textRotation;
  return defined({
    ...rest,
    vertical: vertical === "middle" ? "center" : vertical,
    readingOrder: readingOrder === "rtl" ? 2 : readingOrder === "ltr" ? 1 : undefined,
    textRotation: rot,
  } as core.Alignment);
}
function fromAlignment(a: core.Alignment | undefined): Alignment | undefined {
  if (!a) return undefined;
  const { vertical, readingOrder, textRotation, ...rest } = a;
  let rot: number | "vertical" | undefined = textRotation;
  if (textRotation === 255) rot = "vertical";
  else if (textRotation !== undefined && textRotation > 90) rot = 90 - textRotation;
  return defined({
    ...rest,
    vertical: vertical === "center" ? "middle" : vertical,
    readingOrder: readingOrder === 2 ? "rtl" : readingOrder === 1 ? "ltr" : undefined,
    textRotation: rot,
  } as Alignment);
}

type StyleKey = "font" | "fill" | "border" | "alignment" | "protection";

/** Set one part of a cell's style, leaving the others. */
function setStylePart(c: core.Cell, k: StyleKey, v: core.Style[StyleKey] | undefined) {
  const next: core.Style = { ...c.style };
  if (v === undefined) delete next[k];
  else (next as Record<StyleKey, unknown>)[k] = v;
  c.style = Object.keys(next).length ? next : undefined;
}

// ---------------------------------------------------------------- cells

const cellWrappers = new WeakMap<core.Cell, Cell>();
/** Cells given a { sharedFormula } value: the master's address and the formula it gave, to show the value as set. */
const sharedFrom = new WeakMap<core.Cell, { master: string; formula: string }>();
/** Cells whose number format was set only because a date went in. */
const autoDateFmt = new WeakSet<core.Cell>();
const DATE_FMT = "mm-dd-yy";

export class Cell {
  /** @internal */
  constructor(
    readonly worksheet: Worksheet,
    /** The sheetcraft cell underneath. */
    readonly sheetcraft: core.Cell,
  ) {}

  get row(): number {
    return this.sheetcraft.row;
  }
  get col(): number {
    return this.sheetcraft.col;
  }
  get address(): string {
    return this.sheetcraft.address;
  }
  get $col$row(): string {
    return `$${colToName(this.col)}$${this.row}`;
  }
  get fullAddress() {
    return { sheetName: this.worksheet.name, address: this.address, row: this.row, col: this.col };
  }

  /** The merged range this cell is in, if any. */
  #merge(): core.Range | undefined {
    for (const m of this.worksheet.sheetcraft.merges) {
      const r = decodeRange(m);
      if (this.row >= r.top && this.row <= r.bottom && this.col >= r.left && this.col <= r.right) return r;
    }
    return undefined;
  }
  get isMerged(): boolean {
    return this.#merge() !== undefined;
  }
  /** The top-left cell of the merge this cell is in; the cell itself when it is not merged. */
  get master(): Cell {
    const r = this.#merge();
    return r && (r.top !== this.row || r.left !== this.col) ? this.worksheet.getCell(r.top, r.left) : this;
  }
  #isSlave(): boolean {
    return this.master !== this;
  }

  get type(): ValueType {
    if (this.#isSlave()) return ValueType.Merge;
    const c = this.sheetcraft;
    if (c.formula !== undefined) return ValueType.Formula;
    const v = c.value;
    if (v === null) return ValueType.Null;
    if (c.hyperlink !== undefined) return ValueType.Hyperlink;
    if (c.richText) return ValueType.RichText;
    if (typeof v === "string") return ValueType.String;
    if (typeof v === "number") return ValueType.Number;
    if (typeof v === "boolean") return ValueType.Boolean;
    if (v instanceof Date) return ValueType.Date;
    return ValueType.Error;
  }

  get value(): CellValue {
    if (this.#isSlave()) return this.master.value;
    const c = this.sheetcraft;
    const shared = sharedFrom.get(c);
    if (shared && shared.formula === c.formula) {
      const out: CellSharedFormulaValue = { sharedFormula: shared.master };
      if (c.value !== null) out.result = plain(c.value) as CellFormulaValue["result"];
      return out;
    }
    if (c.formula !== undefined) {
      const out: CellFormulaValue = { formula: c.formula };
      if (c.value !== null) out.result = plain(c.value) as CellFormulaValue["result"];
      if (c.arrayRange !== undefined) Object.assign(out, { shareType: "array", ref: c.arrayRange });
      return out;
    }
    if (c.value === null) return null;
    if (c.hyperlink !== undefined) {
      const out: CellHyperlinkValue = { text: c.richText ? { richText: runsOut(c.richText) } : String(c.value), hyperlink: c.hyperlink };
      if (c.hyperlinkTooltip !== undefined) out.tooltip = c.hyperlinkTooltip;
      return out;
    }
    if (c.richText) return { richText: runsOut(c.richText) };
    return plain(c.value);
  }
  set value(v: CellValue) {
    if (this.#isSlave()) {
      this.master.value = v;
      return;
    }
    const c = this.sheetcraft;
    sharedFrom.delete(c);
    if (autoDateFmt.delete(c) && c.numFmt === DATE_FMT) c.numFmt = undefined;
    c.formula = c.arrayRange = c.hyperlink = c.hyperlinkTooltip = c.hyperlinkRange = undefined;
    c.value = null;
    if (v === null || v === undefined) return;
    if (typeof v !== "object" || v instanceof Date) {
      c.value = v;
      // exceljs writes dates with Excel's built-in short date format, without showing it as set
      if (v instanceof Date && c.numFmt === undefined) {
        c.numFmt = DATE_FMT;
        autoDateFmt.add(c);
      }
      return;
    }
    if ("formula" in v || "sharedFormula" in v) {
      let formula: string;
      if ("sharedFormula" in v) {
        const m = this.worksheet.getCell(v.sharedFormula).sheetcraft;
        if (m.formula === undefined) throw new Error(`${this.address}: shared formula master ${v.sharedFormula} has no formula`);
        formula = translateFormula(m.formula, this.row - m.row, this.col - m.col);
        sharedFrom.set(c, { master: v.sharedFormula, formula });
      } else formula = String(v.formula).replace(/^=/, "");
      c.formula = formula;
      if ("shareType" in v && v.shareType === "array") c.arrayRange = v.ref ?? this.address;
      if (v.result !== undefined && v.result !== null) c.value = plainIn(v.result);
      return;
    }
    if ("richText" in v) {
      c.richText = runsIn(v.richText);
      return;
    }
    if ("hyperlink" in v) {
      const t = v.text;
      if (typeof t === "object" && t && "richText" in t) c.richText = runsIn(t.richText);
      else c.value = String(t ?? v.hyperlink);
      c.hyperlink = v.hyperlink;
      if (v.tooltip !== undefined) c.hyperlinkTooltip = v.tooltip;
      return;
    }
    if ("error" in v) {
      c.value = new core.CellError(v.error);
      return;
    }
    throw new TypeError(`${this.address}: unsupported cell value ${JSON.stringify(v)}`);
  }

  /** The value as text, as exceljs shows it. */
  get text(): string {
    const v = this.value;
    if (v === null || v === undefined) return "";
    if (v instanceof Date) return v.toString();
    if (typeof v !== "object") return String(v);
    if ("formula" in v || "sharedFormula" in v) return v.result === undefined ? "" : textOf(v.result);
    if ("richText" in v) return v.richText.map((r) => r.text).join("");
    if ("hyperlink" in v) return typeof v.text === "string" ? v.text : v.text.richText.map((r) => r.text).join("");
    return textOf(v as CellErrorValue);
  }
  toString(): string {
    return this.text;
  }

  get formula(): string | undefined {
    return this.master.sheetcraft.formula;
  }
  get formulaType(): FormulaType {
    return this.formula === undefined ? FormulaType.None : FormulaType.Master;
  }
  get result(): CellFormulaValue["result"] {
    const c = this.master.sheetcraft;
    return c.formula !== undefined && c.value !== null ? (plain(c.value) as CellFormulaValue["result"]) : undefined;
  }
  get hyperlink(): string | undefined {
    return this.master.sheetcraft.hyperlink;
  }

  /** The note's text; set a string, or { texts: [{ text }] }. */
  get note(): string | undefined {
    return this.sheetcraft.note?.text;
  }
  set note(n: string | { texts: { text: string }[] } | undefined | null) {
    if (n === undefined || n === null) this.sheetcraft.note = undefined;
    else this.sheetcraft.note = { text: typeof n === "string" ? n : n.texts.map((t) => t.text).join("") };
  }

  get numFmt(): string | undefined {
    return autoDateFmt.has(this.sheetcraft) && this.sheetcraft.numFmt === DATE_FMT ? undefined : this.sheetcraft.numFmt;
  }
  set numFmt(f: string | undefined) {
    autoDateFmt.delete(this.sheetcraft);
    this.sheetcraft.numFmt = f === "General" ? undefined : f;
  }
  get font(): Font | undefined {
    return fromFont(this.sheetcraft.style?.font);
  }
  set font(f: Font | undefined) {
    setStylePart(this.sheetcraft, "font", toFont(f));
  }
  get fill(): Fill | undefined {
    return fromFill(this.sheetcraft.style?.fill);
  }
  set fill(f: Fill | undefined) {
    setStylePart(this.sheetcraft, "fill", toFill(f));
  }
  get border(): Borders | undefined {
    return fromBorder(this.sheetcraft.style?.border);
  }
  set border(b: Borders | undefined) {
    setStylePart(this.sheetcraft, "border", toBorder(b));
  }
  get alignment(): Alignment | undefined {
    return fromAlignment(this.sheetcraft.style?.alignment);
  }
  set alignment(a: Alignment | undefined) {
    setStylePart(this.sheetcraft, "alignment", toAlignment(a));
  }
  get protection(): Protection | undefined {
    const p = this.sheetcraft.style?.protection;
    return p ? { ...p } : undefined;
  }
  set protection(p: Protection | undefined) {
    setStylePart(this.sheetcraft, "protection", p ? defined({ locked: p.locked, hidden: p.hidden }) : undefined);
  }
  get style(): Style {
    return defined({ numFmt: this.numFmt, font: this.font, fill: this.fill, border: this.border, alignment: this.alignment, protection: this.protection });
  }
  set style(s: Style | undefined) {
    this.sheetcraft.style = undefined;
    this.numFmt = s?.numFmt;
    if (!s) return;
    this.font = s.font;
    this.fill = s.fill;
    this.border = s.border;
    this.alignment = s.alignment;
    this.protection = s.protection;
  }
}

const plain = (v: core.CellValue): CellValue => (v instanceof core.CellError ? { error: v.code } : v);
const plainIn = (v: NonNullable<CellFormulaValue["result"]>): core.CellValue =>
  typeof v === "object" && !(v instanceof Date) ? new core.CellError(v.error) : v;
const textOf = (v: NonNullable<CellFormulaValue["result"]>): string =>
  v instanceof Date ? v.toString() : typeof v === "object" ? v.error : String(v);
const runsOut = (runs: readonly core.TextRun[]): RichText[] => runs.map((r) => (r.font ? { text: r.text, font: fromFont(r.font) } : { text: r.text }));
const runsIn = (runs: RichText[]): core.TextRun[] => runs.map((r) => (r.font ? { text: r.text, font: toFont(r.font) } : { text: r.text }));

const hasValue = (c: core.Cell) => c.value !== null || c.formula !== undefined;

/** Cells covered by a merge but not its top-left, as "row,col"; exceljs counts them as holding the merge's value. */
const slaveCache = new WeakMap<core.Worksheet, { key: string; set: Set<string> }>();
function slaves(ws: core.Worksheet): Set<string> {
  const key = ws.merges.join("|");
  const known = slaveCache.get(ws);
  if (known && known.key === key) return known.set;
  const set = new Set<string>();
  for (const m of ws.merges) {
    const r = decodeRange(m);
    for (let i = r.top; i <= r.bottom; i++) for (let j = r.left; j <= r.right; j++) if (i !== r.top || j !== r.left) set.add(`${i},${j}`);
  }
  slaveCache.set(ws, { key, set });
  return set;
}
/** A cell holding a value, or the merge's value. */
function filled(ws: core.Worksheet): (c: core.Cell) => boolean {
  const s = slaves(ws);
  return (c) => hasValue(c) || (s.size > 0 && s.has(`${c.row},${c.col}`));
}

// ---------------------------------------------------------------- rows

export class Row {
  /** @internal */
  constructor(
    readonly worksheet: Worksheet,
    readonly number: number,
  ) {}

  #cells(): core.Cell[] {
    return cellsByRow(this.worksheet.sheetcraft).get(this.number) ?? [];
  }

  /** A cell of the row by column number, letter or column key. */
  getCell(col: number | string): Cell {
    return this.worksheet.getCell(this.number, this.worksheet.columnNumber(col));
  }

  /** Values by column number (index 0 is unused), as exceljs gives them. */
  get values(): CellValue[] {
    const out: CellValue[] = [];
    for (const c of this.#cells()) {
      const v = this.worksheet.wrap(c).value;
      if (v !== null) out[c.col] = v;
    }
    return out;
  }
  /**
   * Replace the row's values: an array starting at column A (or a sparse one indexed by column
   * number, when index 0 is empty), or an object by column key.
   */
  set values(values: CellValue[] | Record<string, CellValue>) {
    for (const c of this.#cells()) this.worksheet.wrap(c).value = null;
    if (Array.isArray(values)) {
      const offset = Object.prototype.hasOwnProperty.call(values, 0) ? 1 : 0;
      values.forEach((v, i) => {
        if (v !== undefined) this.getCell(i + offset).value = v;
      });
    } else if (values && typeof values === "object") {
      for (const [k, v] of Object.entries(values)) {
        const col = this.worksheet.keyColumn(k);
        if (col !== undefined && v !== undefined) this.getCell(col).value = v;
      }
    }
  }

  eachCell(cb: (cell: Cell, colNumber: number) => void): void;
  eachCell(opt: EachOptions, cb: (cell: Cell, colNumber: number) => void): void;
  eachCell(a: EachOptions | ((cell: Cell, colNumber: number) => void), b?: (cell: Cell, colNumber: number) => void): void {
    const [opt, cb] = typeof a === "function" ? [{}, a] : [a, b!];
    if (opt.includeEmpty) {
      const n = this.cellCount;
      for (let c = 1; c <= n; c++) cb(this.getCell(c), c);
    } else {
      const f = filled(this.worksheet.sheetcraft);
      for (const c of this.#cells()) if (f(c)) cb(this.worksheet.wrap(c), c.col);
    }
  }

  /** The last column with a cell. */
  get cellCount(): number {
    const cells = this.#cells();
    return cells.length ? cells[cells.length - 1].col : 0;
  }
  /** Cells holding a value. */
  get actualCellCount(): number {
    return this.#cells().filter(filled(this.worksheet.sheetcraft)).length;
  }
  get hasValues(): boolean {
    return this.#cells().some(filled(this.worksheet.sheetcraft));
  }

  get height(): number | undefined {
    return this.worksheet.sheetcraft.rows.get(this.number)?.height;
  }
  set height(h: number | undefined) {
    this.worksheet.sheetcraft.row(this.number).height = h;
  }
  get hidden(): boolean {
    return !!this.worksheet.sheetcraft.rows.get(this.number)?.hidden;
  }
  set hidden(h: boolean) {
    this.worksheet.sheetcraft.row(this.number).hidden = h || undefined;
  }
  get outlineLevel(): number {
    return this.worksheet.sheetcraft.rows.get(this.number)?.outlineLevel ?? 0;
  }
  set outlineLevel(n: number) {
    this.worksheet.sheetcraft.row(this.number).outlineLevel = n || undefined;
  }
  get collapsed(): boolean {
    return !!this.worksheet.sheetcraft.rows.get(this.number)?.collapsed;
  }
  set collapsed(c: boolean) {
    this.worksheet.sheetcraft.row(this.number).collapsed = c || undefined;
  }

  // A style set on a row goes to the cells the row has, and to cells made in it later.
  get font(): Font | undefined {
    return this.#style.font;
  }
  set font(f: Font | undefined) {
    this.#set("font", f);
  }
  get fill(): Fill | undefined {
    return this.#style.fill;
  }
  set fill(f: Fill | undefined) {
    this.#set("fill", f);
  }
  get border(): Borders | undefined {
    return this.#style.border;
  }
  set border(b: Borders | undefined) {
    this.#set("border", b);
  }
  get alignment(): Alignment | undefined {
    return this.#style.alignment;
  }
  set alignment(a: Alignment | undefined) {
    this.#set("alignment", a);
  }
  get numFmt(): string | undefined {
    return this.#style.numFmt;
  }
  set numFmt(f: string | undefined) {
    this.#set("numFmt", f);
  }
  get protection(): Protection | undefined {
    return this.#style.protection;
  }
  set protection(p: Protection | undefined) {
    this.#set("protection", p);
  }
  get #style(): Style {
    return this.worksheet.rowStyles.get(this.number) ?? {};
  }
  #set<K extends keyof Style>(k: K, v: Style[K]) {
    this.worksheet.rowStyles.set(this.number, { ...this.#style, [k]: v });
    for (const c of this.#cells()) (this.worksheet.wrap(c) as Style)[k] = v;
  }

  /** Nothing to do: rows are written when the workbook is. */
  commit(): void {}
}

// ---------------------------------------------------------------- columns

export class Column {
  /** @internal */
  constructor(
    readonly worksheet: Worksheet,
    readonly number: number,
  ) {}

  get letter(): string {
    return colToName(this.number);
  }
  get key(): string | undefined {
    return this.worksheet.columnKey(this.number);
  }
  set key(k: string | undefined) {
    this.worksheet.setColumnKey(this.number, k);
  }
  /** The header text, from row 1 (and the rows under it when set as an array). */
  get header(): string | string[] | undefined {
    return this.worksheet.headers.get(this.number);
  }
  set header(h: string | string[] | undefined) {
    if (h === undefined) {
      this.worksheet.headers.delete(this.number);
      return;
    }
    this.worksheet.headers.set(this.number, h);
    (Array.isArray(h) ? h : [h]).forEach((text, i) => (this.worksheet.getCell(i + 1, this.number).value = text));
  }
  get width(): number | undefined {
    return this.worksheet.sheetcraft.columns.get(this.number)?.width;
  }
  set width(w: number | undefined) {
    this.worksheet.sheetcraft.column(this.number).width = w;
  }
  get hidden(): boolean {
    return !!this.worksheet.sheetcraft.columns.get(this.number)?.hidden;
  }
  set hidden(h: boolean) {
    this.worksheet.sheetcraft.column(this.number).hidden = h || undefined;
  }
  get outlineLevel(): number {
    return this.worksheet.sheetcraft.columns.get(this.number)?.outlineLevel ?? 0;
  }
  set outlineLevel(n: number) {
    this.worksheet.sheetcraft.column(this.number).outlineLevel = n || undefined;
  }
  get collapsed(): boolean {
    return !!this.worksheet.sheetcraft.columns.get(this.number)?.collapsed;
  }
  set collapsed(c: boolean) {
    this.worksheet.sheetcraft.column(this.number).collapsed = c || undefined;
  }

  #cells(): core.Cell[] {
    const out: core.Cell[] = [];
    for (const cells of cellsByRow(this.worksheet.sheetcraft).values()) for (const c of cells) if (c.col === this.number) out.push(c);
    return out;
  }
  /** Values by row number (index 0 is unused). */
  get values(): CellValue[] {
    const out: CellValue[] = [];
    for (const c of this.#cells()) {
      const v = this.worksheet.wrap(c).value;
      if (v !== null) out[c.row] = v;
    }
    return out;
  }
  set values(values: CellValue[]) {
    for (const c of this.#cells()) this.worksheet.wrap(c).value = null;
    const offset = Object.prototype.hasOwnProperty.call(values, 0) ? 1 : 0;
    values.forEach((v, i) => {
      if (v !== undefined) this.worksheet.getCell(i + offset, this.number).value = v;
    });
  }
  eachCell(cb: (cell: Cell, rowNumber: number) => void): void;
  eachCell(opt: EachOptions, cb: (cell: Cell, rowNumber: number) => void): void;
  eachCell(a: EachOptions | ((cell: Cell, rowNumber: number) => void), b?: (cell: Cell, rowNumber: number) => void): void {
    // As exceljs does: this column's cell in every row with values (or every row), made if needed.
    const [opt, cb] = typeof a === "function" ? [{}, a] : [a, b!];
    this.worksheet.eachRow(opt, (row, n) => cb(row.getCell(this.number), n));
  }

  // A style set on a column goes to its cells in rows with values, and to cells made in it later.
  get font(): Font | undefined {
    return this.#style.font;
  }
  set font(f: Font | undefined) {
    this.#set("font", f);
  }
  get fill(): Fill | undefined {
    return this.#style.fill;
  }
  set fill(f: Fill | undefined) {
    this.#set("fill", f);
  }
  get border(): Borders | undefined {
    return this.#style.border;
  }
  set border(b: Borders | undefined) {
    this.#set("border", b);
  }
  get alignment(): Alignment | undefined {
    return this.#style.alignment;
  }
  set alignment(a: Alignment | undefined) {
    this.#set("alignment", a);
  }
  get numFmt(): string | undefined {
    return this.#style.numFmt;
  }
  set numFmt(f: string | undefined) {
    this.#set("numFmt", f);
  }
  get protection(): Protection | undefined {
    return this.#style.protection;
  }
  set protection(p: Protection | undefined) {
    this.#set("protection", p);
  }
  get style(): Style {
    return this.#style;
  }
  set style(s: Style) {
    this.worksheet.columnStyles.set(this.number, { ...s });
    this.eachCell((c) => (c.style = { ...c.style, ...s }));
  }
  get #style(): Style {
    return this.worksheet.columnStyles.get(this.number) ?? {};
  }
  #set<K extends keyof Style>(k: K, v: Style[K]) {
    this.worksheet.columnStyles.set(this.number, { ...this.#style, [k]: v });
    this.eachCell((c) => ((c as Style)[k] = v));
  }
}

// ---------------------------------------------------------------- worksheets

export class Worksheet {
  readonly #rows = new Map<number, Row>();
  readonly #columns = new Map<number, Column>();
  readonly #keys = new Map<string, number>();
  /** @internal Header texts given through `columns`. */
  readonly headers = new Map<number, string | string[]>();
  /** @internal Styles set on rows and columns, given to cells made in them. */
  readonly rowStyles = new Map<number, Style>();
  /** @internal */
  readonly columnStyles = new Map<number, Style>();

  /** @internal */
  constructor(
    readonly workbook: Workbook,
    readonly id: number,
    /** The sheetcraft sheet underneath. */
    readonly sheetcraft: core.Worksheet,
  ) {
    // exceljs has a cell for every position of a merge
    for (const m of sheetcraft.merges) {
      const r = decodeRange(m);
      for (let i = r.top; i <= r.bottom; i++) for (let j = r.left; j <= r.right; j++) sheetcraft.cell(i, j);
    }
  }

  get name(): string {
    return this.sheetcraft.name;
  }
  set name(n: string) {
    if (this.workbook.sheetcraft.sheets.some((s) => s !== this.sheetcraft && s.name.toLowerCase() === n.toLowerCase())) throw new Error(`duplicate sheet name: "${n}"`);
    validateSheetName(n);
    this.sheetcraft.name = n;
  }
  get state(): "visible" | "hidden" | "veryHidden" {
    return this.sheetcraft.state ?? "visible";
  }
  set state(s: "visible" | "hidden" | "veryHidden") {
    this.sheetcraft.state = s === "visible" ? undefined : s;
  }

  /** @internal */
  wrap(c: core.Cell): Cell {
    let w = cellWrappers.get(c);
    if (!w) cellWrappers.set(c, (w = new Cell(this, c)));
    return w;
  }

  /** A cell by address ("B3") or by row and column (number or letter). Creates it if needed. */
  getCell(ref: string): Cell;
  getCell(row: number, col: number | string): Cell;
  getCell(a: string | number, b?: number | string): Cell {
    const { row, col } = typeof a === "string" ? decodeAddress(a) : { row: a, col: this.columnNumber(b!) };
    const known = this.sheetcraft.getCell(row, col);
    const cell = this.wrap(known ?? this.sheetcraft.cell(row, col));
    if (!known) {
      // a new cell takes the style of its row, or else of its column
      const rs = this.rowStyles.get(row), cs = this.columnStyles.get(col);
      if (rs || cs)
        for (const k of ["numFmt", "font", "fill", "border", "alignment", "protection"] as const) {
          const v = rs?.[k] ?? cs?.[k];
          if (v !== undefined) (cell as Style)[k] = v as never;
        }
    }
    return cell;
  }

  /** @internal Column number from a number, a letter name or a column key. */
  columnNumber(col: number | string): number {
    if (typeof col === "number") return col;
    const k = this.#keys.get(col);
    if (k !== undefined) return k;
    return nameToCol(col);
  }
  /** @internal */
  keyColumn(key: string): number | undefined {
    return this.#keys.get(key);
  }
  /** @internal */
  columnKey(col: number): string | undefined {
    for (const [k, n] of this.#keys) if (n === col) return k;
    return undefined;
  }
  /** @internal */
  setColumnKey(col: number, key: string | undefined) {
    for (const [k, n] of this.#keys) if (n === col) this.#keys.delete(k);
    if (key !== undefined) this.#keys.set(key, col);
  }

  getRow(n: number): Row {
    if (!Number.isInteger(n) || n < 1 || n > 1048576) throw new RangeError(`row out of range: ${n}`);
    let r = this.#rows.get(n);
    if (!r) this.#rows.set(n, (r = new Row(this, n)));
    return r;
  }
  findRow(n: number): Row | undefined {
    return cellsByRow(this.sheetcraft).has(n) ? this.getRow(n) : undefined;
  }
  getRows(start: number, length: number): Row[] | undefined {
    if (length < 1) return undefined;
    return Array.from({ length }, (_, i) => this.getRow(start + i));
  }
  get lastRow(): Row | undefined {
    const n = this.rowCount;
    return n ? this.getRow(n) : undefined;
  }

  /** Add a row after the last one: an array of values from column A, or an object by column key. */
  addRow(values: CellValue[] | Record<string, CellValue>): Row {
    const row = this.getRow(this.rowCount + 1);
    row.values = values;
    return row;
  }
  addRows(rows: (CellValue[] | Record<string, CellValue>)[]): Row[] {
    return rows.map((r) => this.addRow(r));
  }

  eachRow(cb: (row: Row, rowNumber: number) => void): void;
  eachRow(opt: EachOptions, cb: (row: Row, rowNumber: number) => void): void;
  eachRow(a: EachOptions | ((row: Row, rowNumber: number) => void), b?: (row: Row, rowNumber: number) => void): void {
    const [opt, cb] = typeof a === "function" ? [{}, a] : [a, b!];
    if (opt.includeEmpty) {
      const n = this.rowCount;
      for (let r = 1; r <= n; r++) cb(this.getRow(r), r);
      return;
    }
    const f = filled(this.sheetcraft);
    for (const [n, cells] of [...cellsByRow(this.sheetcraft)]) if (cells.some(f)) cb(this.getRow(n), n);
  }

  /** Row values by row number (index 0 is unused), each as Row.values gives them. */
  getSheetValues(): CellValue[][] {
    const out: CellValue[][] = [];
    const f = filled(this.sheetcraft);
    for (const [n, cells] of cellsByRow(this.sheetcraft)) if (cells.some(f)) out[n] = this.getRow(n).values;
    return out;
  }

  /** The last row with a cell or row settings. */
  get rowCount(): number {
    let n = this.sheetcraft.lastRow;
    for (const r of this.sheetcraft.rows.keys()) if (r > n) n = r;
    return n;
  }
  /** Rows holding a value. */
  get actualRowCount(): number {
    let n = 0;
    const f = filled(this.sheetcraft);
    for (const cells of cellsByRow(this.sheetcraft).values()) if (cells.some(f)) n++;
    return n;
  }
  /** The last column with a cell. */
  get columnCount(): number {
    let n = 0;
    for (const cells of cellsByRow(this.sheetcraft).values()) n = Math.max(n, cells[cells.length - 1].col);
    return n;
  }
  /** Columns holding a value. */
  get actualColumnCount(): number {
    const cols = new Set<number>();
    const f = filled(this.sheetcraft);
    for (const cells of cellsByRow(this.sheetcraft).values()) for (const c of cells) if (f(c)) cols.add(c.col);
    return cols.size;
  }

  getColumn(col: number | string): Column {
    const n = this.columnNumber(col);
    colToName(n); // checks the range
    let c = this.#columns.get(n);
    if (!c) this.#columns.set(n, (c = new Column(this, n)));
    return c;
  }
  /** Column definitions: header (written to row 1), key (for addRow with objects), width, hidden, outlineLevel. */
  get columns(): Column[] {
    let n = this.columnCount;
    for (const c of this.sheetcraft.columns.keys()) n = Math.max(n, c);
    for (const c of this.#keys.values()) n = Math.max(n, c);
    return Array.from({ length: n }, (_, i) => this.getColumn(i + 1));
  }
  set columns(defs: Column$Definition[]) {
    this.#keys.clear();
    this.headers.clear();
    defs.forEach((d, i) => {
      const col = this.getColumn(i + 1);
      if (d.key !== undefined) col.key = d.key;
      if (d.width !== undefined) col.width = d.width;
      if (d.hidden !== undefined) col.hidden = d.hidden;
      if (d.outlineLevel !== undefined) col.outlineLevel = d.outlineLevel;
      if (d.header !== undefined) col.header = d.header;
      if (d.style) {
        const { font, fill, border, alignment, numFmt } = d.style;
        col.eachCell((c) => Object.assign(c, defined({ font, fill, border, alignment, numFmt })));
      }
    });
  }

  /** Merge a range: mergeCells("A1:B2"), mergeCells("A1", "B2") or mergeCells(top, left, bottom, right). */
  mergeCells(...args: (string | number)[]): void {
    const ref = rangeOf(args);
    this.sheetcraft.merge(ref);
    // as in exceljs, the other cells lose their values and take the top-left cell's style
    const r = decodeRange(ref);
    const master = this.getCell(r.top, r.left).sheetcraft;
    for (let i = r.top; i <= r.bottom; i++)
      for (let j = r.left; j <= r.right; j++) {
        if (i === r.top && j === r.left) continue;
        const c = this.getCell(i, j).sheetcraft;
        c.formula = c.arrayRange = c.hyperlink = c.hyperlinkTooltip = c.hyperlinkRange = undefined;
        c.value = null;
        c.style = master.style;
        c.numFmt = master.numFmt;
      }
  }
  unMergeCells(...args: (string | number)[]): void {
    const r = decodeRange(rangeOf(args));
    for (let i = this.sheetcraft.merges.length - 1; i >= 0; i--)
      if (rangesOverlap(r, decodeRange(this.sheetcraft.merges[i]))) this.sheetcraft.merges.splice(i, 1);
  }

  /** Sheet views; the first one's frozen panes are kept (`{ state: "frozen", xSplit, ySplit }`). */
  get views(): WorksheetView[] {
    const f = this.sheetcraft.freeze;
    if (!f || (f.rows === 0 && f.cols === 0)) return [];
    return [{ state: "frozen", xSplit: f.cols, ySplit: f.rows, topLeftCell: encodeAddress(f.rows + 1, f.cols + 1) }];
  }
  set views(views: WorksheetView[]) {
    const v = views?.[0];
    this.sheetcraft.freeze = v?.state === "frozen" && (v.xSplit || v.ySplit) ? { rows: v.ySplit ?? 0, cols: v.xSplit ?? 0 } : undefined;
  }
}

function rangeOf(args: (string | number)[]): string {
  if (args.length === 1 && typeof args[0] === "string") return args[0];
  if (args.length === 2) return `${args[0]}:${args[1]}`;
  if (args.length === 4 && args.every((a) => typeof a === "number")) {
    const [t, l, b, r] = args as number[];
    return encodeRange({ top: Math.min(t, b), left: Math.min(l, r), bottom: Math.max(t, b), right: Math.max(l, r) });
  }
  throw new TypeError(`bad range: ${args.join(", ")}`);
}

// ---------------------------------------------------------------- workbooks

/** Something to read bytes from: a Node stream or any async iterable of chunks. */
type ChunkSource = AsyncIterable<Uint8Array | string>;
/** Something to write bytes to, such as a Node writable stream or an HTTP response. */
interface ChunkSink {
  write(chunk: Uint8Array, cb?: (err?: Error | null) => void): unknown;
}

const toBytes = (data: ArrayBuffer | Uint8Array): Uint8Array => (data instanceof Uint8Array ? data : new Uint8Array(data));
function asBuffer(bytes: Uint8Array): Uint8Array {
  const B = (globalThis as { Buffer?: { from(b: ArrayBuffer, o: number, l: number): Uint8Array } }).Buffer;
  return B ? B.from(bytes.buffer as ArrayBuffer, bytes.byteOffset, bytes.byteLength) : bytes;
}

class Xlsx {
  constructor(readonly workbook: Workbook) {}
  /** Read a file's bytes into this workbook, replacing what it held. */
  async load(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
    this.workbook.replace(await core.read(toBytes(data)));
    return this.workbook;
  }
  /** The workbook as .xlsx bytes (a Buffer in Node). */
  async writeBuffer(): Promise<Uint8Array> {
    return asBuffer(await core.write(this.workbook.sheetcraft));
  }
  async readFile(path: string): Promise<Workbook> {
    const fs = await import("node:fs/promises");
    return this.load(await fs.readFile(path));
  }
  async writeFile(path: string): Promise<void> {
    const fs = await import("node:fs/promises");
    await fs.writeFile(path, await core.write(this.workbook.sheetcraft));
  }
  /** Read from a stream. */
  async read(stream: ChunkSource): Promise<Workbook> {
    const parts: Uint8Array[] = [];
    for await (const ch of stream) parts.push(typeof ch === "string" ? new TextEncoder().encode(ch) : ch);
    const all = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
    let at = 0;
    for (const p of parts) {
      all.set(p, at);
      at += p.length;
    }
    return this.load(all);
  }
  /** Write to a stream (it is not ended, as with exceljs). */
  async write(stream: ChunkSink): Promise<void> {
    const bytes = await this.writeBuffer();
    await new Promise<void>((resolve, reject) => stream.write(bytes, (err) => (err ? reject(err) : resolve())));
  }
}

export class Workbook {
  #core = new core.Workbook();
  #sheets = new Map<core.Worksheet, Worksheet>();
  #nextId = 1;
  readonly xlsx = new Xlsx(this);
  // Document properties: accepted for compatibility, not written yet.
  creator?: string;
  lastModifiedBy?: string;
  created?: Date;
  modified?: Date;
  lastPrinted?: Date;
  title?: string;
  subject?: string;
  keywords?: string;
  category?: string;
  description?: string;
  company?: string;
  manager?: string;

  /** The sheetcraft workbook underneath. */
  get sheetcraft(): core.Workbook {
    return this.#core;
  }
  /** @internal */
  replace(wb: core.Workbook) {
    this.#core = wb;
    this.#sheets = new Map();
    this.#nextId = 1;
    for (const s of wb.sheets) this.#wrap(s);
  }
  #wrap(s: core.Worksheet): Worksheet {
    let w = this.#sheets.get(s);
    if (!w) this.#sheets.set(s, (w = new Worksheet(this, this.#nextId++, s)));
    return w;
  }

  addWorksheet(name?: string, options: AddWorksheetOptions = {}): Worksheet {
    const ws = this.#wrap(this.#core.addSheet(name ?? `sheet${this.#nextId}`));
    if (options.state) ws.state = options.state;
    if (options.views) ws.views = options.views;
    return ws;
  }
  /** A sheet by name, or by id (1, 2, … in the order they were added or read); the first sheet with no argument. */
  getWorksheet(nameOrId?: string | number): Worksheet | undefined {
    if (nameOrId === undefined) return this.worksheets[0];
    if (typeof nameOrId === "number") return this.worksheets.find((w) => w.id === nameOrId);
    const s = this.#core.sheets.find((x) => x.name === nameOrId);
    return s && this.#wrap(s);
  }
  get worksheets(): Worksheet[] {
    return this.#core.sheets.map((s) => this.#wrap(s));
  }
  eachSheet(cb: (ws: Worksheet, id: number) => void): void {
    for (const ws of this.worksheets) cb(ws, ws.id);
  }
  removeWorksheet(nameOrId: string | number): void {
    const ws = this.getWorksheet(nameOrId);
    if (ws) this.#core.removeSheet(ws.name);
  }
}

const ExcelJS = { Workbook, ValueType, FormulaType };
export default ExcelJS;
