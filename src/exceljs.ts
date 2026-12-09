// An exceljs-shaped API over sheetcraft, so code written for exceljs can move over by changing its
// import: `import ExcelJS from "sheetcraft/exceljs"`. It covers the parts most code uses: reading and
// writing files, sheets, cells and their values, styles, rows, columns, merges and frozen panes.
// Everything here reads and writes the sheetcraft model underneath (`.sheetcraft` on each object),
// so the two APIs can be mixed.

import * as core from "./index.js";
import { cellsByRow, putCells, validateSheetName } from "./workbook.js";
import { colToName, decodeAddress, decodeRange, encodeAddress, encodeRange, MAX_COLS, MAX_ROWS, nameToCol, rangesOverlap } from "./address.js";
import { translateFormula } from "./formula.js";
import { totalsFormula } from "./table.js";
import * as sheetSettings from "./exceljs-sheet.js";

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
  rightToLeft?: boolean;
  tabSelected?: boolean;
  showRuler?: boolean;
  showRowColHeaders?: boolean;
  showGridLines?: boolean;
  zoomScale?: number;
  zoomScaleNormal?: number;
  /** "pageBreakPreview" or "pageLayout". */
  style?: "pageBreakPreview" | "pageLayout";
  [other: string]: unknown;
}

export interface PageSetupSettings {
  margins?: { left?: number; right?: number; top?: number; bottom?: number; header?: number; footer?: number };
  orientation?: "portrait" | "landscape";
  paperSize?: number;
  scale?: number;
  fitToPage?: boolean;
  fitToWidth?: number;
  fitToHeight?: number;
  pageOrder?: "downThenOver" | "overThenDown";
  blackAndWhite?: boolean;
  draft?: boolean;
  cellComments?: "None" | "atEnd" | "asDisplayed";
  errors?: "displayed" | "blank" | "dash" | "NA";
  firstPageNumber?: number;
  copies?: number;
  horizontalDpi?: number;
  verticalDpi?: number;
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
  showRowColHeaders?: boolean;
  showGridLines?: boolean;
  /** "A1:G20", several joined with "&". */
  printArea?: string;
  /** "1:3" */
  printTitlesRow?: string;
  /** "A:C" */
  printTitlesColumn?: string;
}

export interface HeaderFooterSettings {
  differentFirst?: boolean;
  differentOddEven?: boolean;
  oddHeader?: string | null;
  oddFooter?: string | null;
  evenHeader?: string | null;
  evenFooter?: string | null;
  firstHeader?: string | null;
  firstFooter?: string | null;
}

export interface WorksheetProperties {
  tabColor?: Color;
  outlineProperties?: { summaryBelow?: boolean; summaryRight?: boolean };
  outlineLevelRow?: number;
  outlineLevelCol?: number;
  defaultRowHeight?: number;
  defaultColWidth?: number;
  dyDescent?: number;
}

/** exceljs's flags: true means the action is allowed on the protected sheet. */
export interface SheetProtectionSettings {
  sheet?: boolean;
  objects?: boolean;
  scenarios?: boolean;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  algorithmName?: string;
  hashValue?: string;
  saltValue?: string;
  spinCount?: number;
}

export interface Column$Definition {
  header?: string | string[];
  key?: string;
  width?: number;
  hidden?: boolean;
  outlineLevel?: number;
  style?: Style;
}

/** A corner of an autoFilter range: "A1" or { row, column }. */
export type AutoFilterCorner = string | { row: number; column: number };
/** exceljs's autoFilter: "A1:C1", or { from, to }. Only the range; criteria are kept from a file read. */
export type AutoFilterValue = string | { from: AutoFilterCorner; to: AutoFilterCorner };

export interface AddWorksheetOptions {
  state?: "visible" | "hidden" | "veryHidden";
  views?: WorksheetView[];
  properties?: WorksheetProperties;
  pageSetup?: PageSetupSettings;
  headerFooter?: HeaderFooterSettings;
  autoFilter?: AutoFilterValue | null;
  [other: string]: unknown;
}

interface EachOptions {
  includeEmpty?: boolean;
}

/** A row's values: an array from column A (or sparse, by column number), or an object by column key. */
export type RowValues = CellValue[] | Record<string, CellValue>;
/**
 * How a new row takes its style, as exceljs: "n" not at all, "i" from the row above, "o" from the
 * row below; with "+" the styles of empty cells are copied too.
 */
export type RowStyleOption = "n" | "i" | "i+" | "o" | "o+";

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

  /** The validation covering this cell; setting one replaces it for this cell only. */
  get dataValidation(): DataValidation | undefined {
    return this.worksheet.dataValidations.find(this.address);
  }
  set dataValidation(v: DataValidation | undefined) {
    this.worksheet.dataValidations.add(this.address, v);
  }

  /** The first workbook-wide name covering this cell; setting it replaces all of the cell's names. */
  get name(): string | undefined {
    return this.names[0];
  }
  set name(n: string) {
    this.names = [n];
  }
  get names(): string[] {
    return this.worksheet.workbook.definedNames.getNames(this.#location());
  }
  set names(names: string[]) {
    const dn = this.worksheet.workbook.definedNames;
    dn.removeAllNames(this.#location());
    for (const n of names) dn.add(this.#location(), n);
  }
  addName(name: string): void {
    this.worksheet.workbook.definedNames.add(this.#location(), name);
  }
  removeName(name: string): void {
    this.worksheet.workbook.definedNames.remove(this.#location(), name);
  }
  #location(): string {
    return `${quoteSheet(this.worksheet.name)}!${this.address}`;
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
    // a copy: cells made while going through these join the index's own list
    return cellsByRow(this.worksheet.sheetcraft).get(this.number)?.slice() ?? [];
  }

  /** A page break after this row (exceljs's addPageBreak; the column arguments are ignored). */
  addPageBreak(_left?: number, _right?: number): void {
    const b = this.worksheet.sheetcraft.rowBreaks;
    if (!b.includes(this.number)) {
      b.push(this.number);
      b.sort((x, y) => x - y);
    }
  }

  /**
   * In a streaming writer, write this row and the ones before it out: they can no longer be
   * changed. Does nothing on a workbook held in memory, as with exceljs.
   */
  commit(): void {
    (this.worksheet as Worksheet & { commitRow?(n: number): void }).commitRow?.(this.number);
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

/**
 * Styles of rows or columns, kept on the sheetcraft row or column so they are written to the file
 * (and read from it), as exceljs does. Reads give exceljs-shaped copies.
 */
class LineStyles {
  constructor(private readonly lines: () => Map<number, core.RowInfo | core.ColumnInfo>, private readonly line: (n: number) => core.RowInfo | core.ColumnInfo) {}
  get(n: number): Style | undefined {
    const i = this.lines().get(n);
    if (!i || (i.numFmt === undefined && i.style === undefined)) return undefined;
    const st = i.style;
    const p = st?.protection;
    return defined({ numFmt: i.numFmt, font: fromFont(st?.font), fill: fromFill(st?.fill), border: fromBorder(st?.border), alignment: fromAlignment(st?.alignment), protection: p ? { ...p } : undefined });
  }
  set(n: number, s: Style): this {
    const st = defined({
      font: toFont(s.font), fill: toFill(s.fill), border: toBorder(s.border), alignment: toAlignment(s.alignment),
      protection: s.protection ? defined({ locked: s.protection.locked, hidden: s.protection.hidden }) : undefined,
    });
    if (s.numFmt === undefined && !Object.keys(st).length) {
      this.delete(n);
      return this;
    }
    const i = this.line(n);
    delete i.styleName;
    if (s.numFmt !== undefined) i.numFmt = s.numFmt;
    else delete i.numFmt;
    if (Object.keys(st).length) i.style = st;
    else delete i.style;
    return this;
  }
  delete(n: number): boolean {
    const lines = this.lines(), i = lines.get(n);
    if (!i) return false;
    const had = i.numFmt !== undefined || i.style !== undefined || i.styleName !== undefined;
    delete i.numFmt;
    delete i.style;
    delete i.styleName;
    if (Object.values(i).every((v) => v === undefined)) lines.delete(n);
    return had;
  }
  keys(): number[] {
    return [...this.lines()].filter(([, i]) => i.numFmt !== undefined || i.style !== undefined).map(([n]) => n);
  }
}

export class Worksheet {
  readonly #rows = new Map<number, Row>();
  readonly #columns = new Map<number, Column>();
  readonly #keys = new Map<string, number>();
  /** @internal Header texts given through `columns`. */
  readonly headers = new Map<number, string | string[]>();
  /** @internal Styles set on rows and columns, given to cells made in them; written to the file. */
  readonly rowStyles = new LineStyles(() => this.sheetcraft.rows, (n) => this.sheetcraft.row(n));
  /** @internal */
  readonly columnStyles = new LineStyles(() => this.sheetcraft.columns, (n) => this.sheetcraft.column(n));

  /** Validations by address or range (`cell.dataValidation` for one cell). */
  readonly dataValidations = new DataValidations(this);

  /** @internal */
  constructor(
    readonly workbook: Workbook,
    readonly id: number,
    /** The sheetcraft sheet underneath. */
    readonly sheetcraft: core.Worksheet,
  ) {
    this.cf = new ConditionalFormattings(sheetcraft);
    this.#fillMerges();
    this.#inheritLineStyles();
  }

  /** As exceljs loads a file: a cell with no format of its own takes its row's and column's, part by part, the row's first. */
  #inheritLineStyles() {
    const rows = this.rowStyles.keys(), cols = this.columnStyles.keys();
    if (!rows.length && !cols.length) return;
    for (const c of this.sheetcraft.cells()) {
      if (c.numFmt !== undefined || c.style !== undefined || c.styleName !== undefined) continue;
      const rs = this.rowStyles.get(c.row), cs = this.columnStyles.get(c.col);
      if (!rs && !cs) continue;
      const cell = this.wrap(c);
      for (const k of ["numFmt", "font", "fill", "border", "alignment", "protection"] as const) {
        const v = rs?.[k] ?? cs?.[k];
        if (v !== undefined) (cell as Style)[k] = v as never;
      }
    }
  }

  /** exceljs has a cell for every position of a merge. */
  #fillMerges() {
    for (const m of this.sheetcraft.merges) {
      const r = decodeRange(m);
      for (let i = r.top; i <= r.bottom; i++) for (let j = r.left; j <= r.right; j++) this.sheetcraft.cell(i, j);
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

  /** @internal Drop what is kept for rows up to `upTo`, once a streaming writer has written them. */
  forgetRows(upTo: number) {
    for (const n of this.#rows.keys()) if (n <= upTo) this.#rows.delete(n);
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
  addRow(values: RowValues, style: RowStyleOption = "n"): Row {
    const row = this.getRow(this.rowCount + 1);
    row.values = values;
    this.#styleOption(row.number, style);
    return row;
  }
  addRows(rows: RowValues[], style: RowStyleOption = "n"): Row[] {
    return rows.map((r) => this.addRow(r, style));
  }

  // ---- inserting and removing rows

  /**
   * As exceljs: remove `count` rows at `start` and put a row for each of `inserts` there. Rows below
   * move up or down as with Excel's Insert and Delete, so formulas, names, merges, rules, tables
   * and pictures follow them (exceljs moves only values, styles and names). Rows given values are
   * replaced whole: their old cells and row style go.
   */
  spliceRows(start: number, count: number, ...inserts: RowValues[]): void {
    if (!Number.isInteger(start) || start < 1 || start > MAX_ROWS) throw new RangeError(`row out of range: ${start}`);
    if (!Number.isInteger(count) || count < 0) throw new RangeError(`row count must be a whole number ≥ 0: ${count}`);
    const kept = Math.min(count, inserts.length);
    // move first: it throws, changing nothing, where Excel would refuse
    this.workbook.shiftRows(this, start + kept, inserts.length - count);
    inserts.forEach((v, i) => this.#replaceRow(start + i, v));
  }
  /**
   * As exceljs: remove `count` columns at `start` and put a column for each of `inserts` there; each
   * insert is an array of values by row (index 0 is row 1). Columns to the right move as with
   * Excel's Insert and Delete, so formulas, names, merges, rules, tables and pictures follow them,
   * as do column widths, styles, keys and headers. Columns given values are replaced whole. Unlike
   * exceljs, a value of 0 or "" is kept and values below the last row are written.
   */
  spliceColumns(start: number, count: number, ...inserts: CellValue[][]): void {
    if (!Number.isInteger(start) || start < 1 || start > MAX_COLS) throw new RangeError(`column out of range: ${start}`);
    if (!Number.isInteger(count) || count < 0) throw new RangeError(`column count must be a whole number ≥ 0: ${count}`);
    const kept = Math.min(count, inserts.length);
    this.workbook.shiftRows(this, start + kept, inserts.length - count, true);
    inserts.forEach((v, i) => this.#replaceColumn(start + i, v));
  }
  /** Clear column `n` (cells, definition) and give it these values by row. */
  #replaceColumn(n: number, values: CellValue[]) {
    for (const cells of [...cellsByRow(this.sheetcraft).values()]) for (const c of [...cells]) if (c.col === n) this.sheetcraft.deleteCell(c.address);
    this.sheetcraft.columns.delete(n);
    this.headers.delete(n);
    this.setColumnKey(n, undefined);
    this.#fillMerges();
    values.forEach((v, i) => {
      if (v !== undefined && v !== null) this.getCell(i + 1, n).value = v;
    });
  }
  /** @internal After columns moved underneath: keys and headers go with them. */
  columnsShifted(at: number, count: number) {
    const to = (n: number) => (n < at ? n : count < 0 && n < at - count ? undefined : n + count);
    const keys = [...this.#keys];
    this.#keys.clear();
    for (const [k, n] of keys) {
      const m = to(n);
      if (m !== undefined) this.#keys.set(k, m);
    }
    const heads = [...this.headers];
    this.headers.clear();
    for (const [n, h] of heads) {
      const m = to(n);
      if (m !== undefined) this.headers.set(m, h);
    }
  }
  /** Insert a row of values before row `pos`. `style`: "i" copies the style of the row above, "o" of the row below; "+" also styles empty cells. */
  insertRow(pos: number, values: RowValues, style: RowStyleOption = "n"): Row {
    this.spliceRows(pos, 0, values);
    this.#styleOption(pos, style);
    return this.getRow(pos);
  }
  insertRows(pos: number, values: RowValues[], style: RowStyleOption = "n"): Row[] | undefined {
    this.spliceRows(pos, 0, ...values);
    if (style[0] === "o" || style[0] === "i")
      for (let i = 0; i < values.length; i++) {
        // as exceljs: "o" takes the row now below the inserted ones, the one that was at pos + i
        const src = style[0] === "o" ? values.length + pos + i : pos - 1;
        if (src >= 1 && this.findRow(src)) this.#copyStyle(src, pos + i, style[1] === "+");
      }
    return this.getRows(pos, values.length);
  }
  /** Copy row `rowNum` `count` times below it, inserting new rows or (insert false) writing over the ones there. */
  duplicateRow(rowNum: number, count: number, insert = false): void {
    const values = this.getRow(rowNum).values;
    this.spliceRows(rowNum + 1, insert ? 0 : count, ...Array.from({ length: count }, () => values));
    for (let i = 1; i <= count; i++) this.#copyStyle(rowNum, rowNum + i, true);
  }

  #styleOption(pos: number, style: RowStyleOption) {
    if (style[0] === "o" && this.findRow(pos + 1)) this.#copyStyle(pos + 1, pos, style[1] === "+");
    else if (style[0] === "i" && pos > 1 && this.findRow(pos - 1)) this.#copyStyle(pos - 1, pos, style[1] === "+");
  }
  /** Row `dest` takes row `src`'s style, its cells' styles (with `empty`, those of empty cells too) and its height. */
  #copyStyle(src: number, dest: number, empty: boolean) {
    const s = this.rowStyles.get(src);
    if (s) this.rowStyles.set(dest, s);
    else this.rowStyles.delete(dest);
    const to = this.getRow(dest);
    this.getRow(src).eachCell({ includeEmpty: empty }, (c, col) => {
      to.getCell(col).style = c.style;
    });
    const h = this.getRow(src).height;
    if (h !== to.height) to.height = h;
  }
  /** Clear row `n` (cells and row style) and give it these values. */
  #replaceRow(n: number, values: RowValues) {
    for (const c of [...(cellsByRow(this.sheetcraft).get(n) ?? [])]) this.sheetcraft.deleteCell(c.address);
    this.rowStyles.delete(n);
    this.#fillMerges();
    this.getRow(n).values = values;
  }

  /** @internal After rows moved underneath (row styles moved with them): follow the filter. */
  rowsShifted() {
    // a filter set through autoFilter that moved gives its new range; one deleted gives null
    if (this.#autoFilter && autoFilterRef(this.#autoFilter.value) !== this.sheetcraft.autoFilter?.ref) this.#autoFilter = this.sheetcraft.autoFilter ? undefined : { value: null };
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
        // as exceljs: the cells there and those made later in the column take the style
        const { font, fill, border, alignment, numFmt } = d.style;
        col.style = defined({ font, fill, border, alignment, numFmt });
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

  /**
   * Place an image from workbook.addImage: over a range ("B2:D6"), from a corner to a corner
   * ({ tl, br, editAs }) or at a corner with a size in pixels ({ tl, ext }). Corners count from 0,
   * with the fraction into the cell: { col: 1.5, row: 0 } is halfway into B1.
   */
  addImage(imageId: number, range: string | ImageRange): void {
    const data = this.workbook.imageData(imageId);
    const type = this.workbook.getImage(imageId)!.extension;
    let anchor: core.PictureAnchor;
    if (typeof range === "string") {
      const r = parseArea(range);
      anchor = { type: "twoCell", from: { col: r.left, row: r.top }, to: { col: r.right + 1, row: r.bottom + 1 }, editAs: "oneCell" };
    } else {
      if (range.hyperlinks) throw new TypeError("image hyperlinks are not supported");
      const tl = new Anchor(this, range.tl);
      if (range.br) anchor = { type: "twoCell", from: pointOf(tl), to: pointOf(new Anchor(this, range.br)), editAs: range.editAs ?? "oneCell" };
      else if (range.ext) {
        anchor = { type: "oneCell", from: pointOf(tl), width: Math.floor(range.ext.width * core.EMU_PER_PIXEL), height: Math.floor(range.ext.height * core.EMU_PER_PIXEL) };
        if (range.editAs === undefined) unsetEditAs.add(anchor);
      }
      else throw new TypeError("an image needs a range, br or ext");
    }
    const pic: core.Picture = { data, type, anchor };
    pictureImage.set(pic, imageId);
    this.sheetcraft.pictures.push(pic);
  }

  /** The sheet's images, with their workbook image ids and corners. Pictures placed by absolute position are left out. */
  getImages(): { type: "image"; imageId: number; range: { tl: Anchor; br?: Anchor; ext?: { width: number; height: number }; editAs?: string } }[] {
    const out = [];
    for (const p of this.sheetcraft.pictures) {
      const a = p.anchor;
      if (a.type === "absolute") continue;
      const imageId = this.workbook.imageIdOf(p);
      if (a.type === "twoCell") out.push({ type: "image" as const, imageId, range: { tl: anchorOf(this, a.from), br: anchorOf(this, a.to), editAs: a.editAs ?? "twoCell" } });
      else out.push({ type: "image" as const, imageId, range: { tl: anchorOf(this, a.from), ext: { width: a.width / core.EMU_PER_PIXEL, height: a.height / core.EMU_PER_PIXEL }, editAs: unsetEditAs.has(a) ? undefined : "oneCell" } });
    }
    return out;
  }


  // ---- tables

  /**
   * Add a table at `ref` (its top-left cell), writing its header, rows and totals into the cells.
   * Defaults as in exceljs: a header row, no totals row, TableStyleMedium2 without stripes, filter
   * buttons hidden unless a column has `filterButton: true`.
   */
  addTable(model: TableProperties): Table {
    for (const t of this.sheetcraft.tables) if (t.name.toLowerCase() === String(model.name).toLowerCase()) throw new Error(`duplicate table name: "${model.name}"`);
    const t = new Table(this, model);
    t.store();
    this.sheetcraft.tables.push(t.sheetcraft);
    return t;
  }
  getTable(name: string): Table | undefined {
    const t = this.sheetcraft.tables.find((x) => x.name === name);
    return t && this.tableOf(t);
  }
  getTables(): Table[] {
    return this.sheetcraft.tables.map((t) => this.tableOf(t));
  }
  /** Remove a table; its cells stay. */
  removeTable(name: string): void {
    const i = this.sheetcraft.tables.findIndex((x) => x.name === name);
    if (i >= 0) this.sheetcraft.tables.splice(i, 1);
  }
  /** @internal */
  tableOf(t: core.Table): Table {
    let w = tableWrappers.get(t);
    if (!w) tableWrappers.set(t, (w = Table.fromCore(this, t)));
    return w;
  }

  // ---- conditional formatting

  /** @internal */
  readonly cf: ConditionalFormattings;

  /** The sheet's conditional formatting: `{ ref, rules }` entries, a plain array to change as you like. */
  get conditionalFormattings(): ConditionalFormattingOptions[] {
    return this.cf.list;
  }
  set conditionalFormattings(v: ConditionalFormattingOptions[]) {
    this.cf.list = v;
  }
  /** Add `{ ref: "A1:E7", rules: [{ type: "expression", formulae: ["MOD(ROW()+COLUMN(),2)=0"], style: {…} }] }`. */
  addConditionalFormatting(cf: ConditionalFormattingOptions): void {
    this.cf.list.push(cf);
  }
  /**
   * As exceljs: a number removes that entry; a function keeps the entries it returns true for (it is
   * passed to Array.filter); nothing removes all.
   */
  removeConditionalFormatting(filter?: number | ((cf: ConditionalFormattingOptions, i: number) => boolean)): void {
    if (typeof filter === "number") this.cf.list.splice(filter, 1);
    else if (typeof filter === "function") this.cf.list = this.cf.list.filter(filter);
    else this.cf.list = [];
  }

  // ---- autoFilter

  #autoFilter?: { value: AutoFilterValue | null | undefined };

  /**
   * The filter buttons' range, as exceljs: what was set (a string or { from, to }), or the range read
   * ("A1:C10"); null on a new sheet, undefined on a sheet read without one. Filter criteria in a file
   * read are kept while the range stays the same.
   */
  get autoFilter(): AutoFilterValue | null | undefined {
    if (this.#autoFilter) return this.#autoFilter.value;
    return this.sheetcraft.autoFilter?.ref;
  }
  set autoFilter(v: AutoFilterValue | null | undefined) {
    this.#autoFilter = { value: v };
    const ref = autoFilterRef(v);
    if (ref === undefined) this.sheetcraft.autoFilter = undefined;
    else if (this.sheetcraft.autoFilter?.ref !== ref) this.sheetcraft.autoFilter = { ref };
  }

  /** Sheet views; the first one's frozen panes are kept (`{ state: "frozen", xSplit, ySplit }`). */
  get views(): WorksheetView[] {
    const f = this.sheetcraft.freeze;
    const frozen = f && (f.rows !== 0 || f.cols !== 0);
    const sv = this.sheetcraft.view;
    if (!frozen && !sv) return [];
    const v: WorksheetView = { state: frozen ? "frozen" : "normal" };
    if (frozen) Object.assign(v, { xSplit: f.cols, ySplit: f.rows, topLeftCell: encodeAddress(f.rows + 1, f.cols + 1) });
    if (sv) {
      if (sv.rightToLeft !== undefined) v.rightToLeft = sv.rightToLeft;
      if (sv.tabSelected !== undefined) v.tabSelected = sv.tabSelected;
      if (sv.showRuler !== undefined) v.showRuler = sv.showRuler;
      if (sv.showRowColHeaders !== undefined) v.showRowColHeaders = sv.showRowColHeaders;
      if (sv.showGridLines !== undefined) v.showGridLines = sv.showGridLines;
      if (sv.zoomScale !== undefined) v.zoomScale = sv.zoomScale;
      if (sv.zoomScaleNormal !== undefined) v.zoomScaleNormal = sv.zoomScaleNormal;
      if (sv.view !== undefined && sv.view !== "normal") v.style = sv.view;
      if (!frozen && sv.topLeftCell !== undefined) v.topLeftCell = sv.topLeftCell;
    }
    return [v];
  }
  set views(views: WorksheetView[]) {
    const v = views?.[0];
    this.sheetcraft.freeze = v?.state === "frozen" && (v.xSplit || v.ySplit) ? { rows: v.ySplit ?? 0, cols: v.xSplit ?? 0 } : undefined;
    // what exceljs writes: only the settings that differ from Excel's defaults
    const sv: core.SheetView = {};
    if (v) {
      if (v.rightToLeft === true) sv.rightToLeft = true;
      if (v.tabSelected) sv.tabSelected = true;
      if (v.showRuler === false) sv.showRuler = false;
      if (v.showRowColHeaders === false) sv.showRowColHeaders = false;
      if (v.showGridLines === false) sv.showGridLines = false;
      if (typeof v.zoomScale === "number") sv.zoomScale = v.zoomScale;
      if (typeof v.zoomScaleNormal === "number") sv.zoomScaleNormal = v.zoomScaleNormal;
      if (v.style === "pageBreakPreview" || v.style === "pageLayout") sv.view = v.style;
      if (v.state !== "frozen" && typeof v.topLeftCell === "string") sv.topLeftCell = v.topLeftCell;
    }
    this.sheetcraft.view = Object.keys(sv).length ? sv : undefined;
  }

  /** Printing: paper, orientation, scale, margins, print area and titles. Assign an object to replace it all. */
  get pageSetup(): PageSetupSettings {
    return sheetSettings.pageSetupObject(this.sheetcraft) as PageSetupSettings;
  }
  set pageSetup(v: PageSetupSettings | undefined) {
    sheetSettings.assignPageSetup(this.sheetcraft, v);
  }
  /** @internal */
  setPageSetupOption(v: PageSetupSettings | undefined) {
    sheetSettings.assignPageSetup(this.sheetcraft, v, true);
  }
  /** Header and footer text with Excel's codes (&L &C &R &P &N …); missing text is null. */
  get headerFooter(): HeaderFooterSettings {
    return sheetSettings.headerFooterObject(this.sheetcraft) as HeaderFooterSettings;
  }
  set headerFooter(v: HeaderFooterSettings | undefined) {
    sheetSettings.assignHeaderFooter(this.sheetcraft, v);
  }
  readonly #local: sheetSettings.PropertiesLocal = { defaultRowHeight: 15, dyDescent: 55 };
  /** tabColor, outlineProperties and the outline depths; defaultRowHeight, defaultColWidth and dyDescent are remembered but not written. */
  get properties(): WorksheetProperties {
    return sheetSettings.propertiesObject(this.sheetcraft, this.#local, toColor, fromColor) as WorksheetProperties;
  }
  set properties(v: WorksheetProperties | undefined) {
    sheetSettings.assignProperties(this.sheetcraft, v, this.properties as Record<string, unknown>);
  }
  /** Row page breaks as exceljs lists them: a break after row `id`. */
  get rowBreaks(): { id: number; max: number; man: number }[] {
    return this.sheetcraft.rowBreaks.map((id) => ({ id, max: MAX_COLS, man: 1 }));
  }
  /** Sheet protection in exceljs's terms (true = the action is allowed), or null. */
  get sheetProtection(): SheetProtectionSettings | null {
    return sheetSettings.fromSheetProtection(this.sheetcraft.protection) as SheetProtectionSettings | null;
  }
  set sheetProtection(v: SheetProtectionSettings | null | undefined) {
    this.sheetcraft.protection = sheetSettings.toSheetProtection(v as Record<string, unknown> | null | undefined);
  }
  /**
   * Protects the sheet. With a password it stores Excel's SHA-512 hash (salted, `spinCount` rounds,
   * 100000 by default), which takes a moment, so this returns a promise. `options` are exceljs's:
   * `{ formatCells: true }` allows that action.
   */
  async protect(password?: string, options: SheetProtectionSettings & { spinCount?: number } = {}): Promise<void> {
    const { spinCount, ...flags } = options;
    const prot = sheetSettings.toSheetProtection({ sheet: true, ...flags }) ?? {};
    if (password) {
      const n = spinCount === undefined ? undefined : Number.isFinite(spinCount) ? Math.round(Math.max(0, spinCount)) : 100000;
      Object.assign(prot, await core.sheetPasswordSha512(password, { spinCount: n }));
    }
    this.sheetcraft.protection = prot;
  }
  unprotect(): void {
    this.sheetcraft.protection = undefined;
  }
}

/** The range an exceljs autoFilter value stands for ("A1:C1"); undefined for none (as exceljs writes none). */
function autoFilterRef(v: AutoFilterValue | null | undefined): string | undefined {
  if (!v) return undefined;
  const corner = (c: AutoFilterCorner | undefined) =>
    typeof c === "string" ? c.replace(/\$/g, "") : c && c.row && c.column ? encodeAddress(c.row, c.column) : undefined;
  if (typeof v === "string") {
    const s = v.replace(/\$/g, "");
    try {
      return encodeRange(decodeRange(s));
    } catch {
      return s; // refused when writing
    }
  }
  const a = corner(v.from), b = corner(v.to);
  if (!a || !b) return undefined;
  try {
    return encodeRange(decodeRange(`${a}:${b}`));
  } catch {
    return `${a}:${b}`;
  }
}

// ---------------------------------------------------------------- sets of cells as rectangles

/** One area: "B2:D5", "B2", "A:C" (whole columns) or "2:4" (whole rows); "$" allowed. */
function parseArea(s: string): core.Range {
  const a = s.replace(/\$/g, "");
  let m = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(a);
  if (m) {
    const [l, r] = [nameToCol(m[1]), nameToCol(m[2])];
    return { top: 1, bottom: MAX_ROWS, left: Math.min(l, r), right: Math.max(l, r) };
  }
  m = /^(\d+):(\d+)$/.exec(a);
  if (m) {
    const [t, b] = [Number(m[1]), Number(m[2])];
    return { top: Math.min(t, b), bottom: Math.max(t, b), left: 1, right: MAX_COLS };
  }
  return decodeRange(a);
}
const parseAreas = (ref: string): core.Range[] => ref.trim().split(/\s+/).filter(Boolean).map(parseArea);
const covers = (r: core.Range, row: number, col: number) => row >= r.top && row <= r.bottom && col >= r.left && col <= r.right;
const contains = (outer: core.Range, inner: core.Range) =>
  inner.top >= outer.top && inner.bottom <= outer.bottom && inner.left >= outer.left && inner.right <= outer.right;

/** The rectangles with `cut` taken out of them. */
function subtractArea(rects: core.Range[], cut: core.Range): core.Range[] {
  const out: core.Range[] = [];
  for (const r of rects) {
    if (!rangesOverlap(r, cut)) {
      out.push(r);
      continue;
    }
    const top = Math.max(r.top, cut.top), bottom = Math.min(r.bottom, cut.bottom);
    if (r.top < cut.top) out.push({ ...r, bottom: cut.top - 1 });
    if (r.bottom > cut.bottom) out.push({ ...r, top: cut.bottom + 1 });
    if (r.left < cut.left) out.push({ top, bottom, left: r.left, right: cut.left - 1 });
    if (r.right > cut.right) out.push({ top, bottom, left: cut.right + 1, right: r.right });
  }
  return out.sort((a, b) => a.top - b.top || a.left - b.left);
}

/** The rectangles with `add` put in, joining rectangles that line up into one. */
function addArea(rects: core.Range[], add: core.Range): core.Range[] {
  const out = [...subtractArea(rects, add), add];
  for (let joined = true; joined; ) {
    joined = false;
    for (let i = 0; i < out.length && !joined; i++)
      for (let j = i + 1; j < out.length && !joined; j++) {
        const a = out[i], b = out[j];
        let u: core.Range | undefined;
        if (a.left === b.left && a.right === b.right && (a.bottom + 1 === b.top || b.bottom + 1 === a.top))
          u = { left: a.left, right: a.right, top: Math.min(a.top, b.top), bottom: Math.max(a.bottom, b.bottom) };
        else if (a.top === b.top && a.bottom === b.bottom && (a.right + 1 === b.left || b.right + 1 === a.left))
          u = { top: a.top, bottom: a.bottom, left: Math.min(a.left, b.left), right: Math.max(a.right, b.right) };
        if (u) {
          out.splice(j, 1);
          out[i] = u;
          joined = true;
        }
      }
  }
  return out.sort((a, b) => a.top - b.top || a.left - b.left);
}

/** Deep equality of plain values, as exceljs uses to join alike validations. */
function same(a: unknown, b: unknown): boolean {
  if (a === b) return true;
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
  if (!a || !b || typeof a !== "object" || typeof b !== "object") return false;
  if (Array.isArray(a) !== Array.isArray(b)) return false;
  const ka = Object.keys(a).filter((k) => (a as Record<string, unknown>)[k] !== undefined);
  const kb = Object.keys(b).filter((k) => (b as Record<string, unknown>)[k] !== undefined);
  return ka.length === kb.length && ka.every((k) => same((a as Record<string, unknown>)[k], (b as Record<string, unknown>)[k]));
}

// ---------------------------------------------------------------- data validation

export type DataValidationOperator =
  | "between" | "notBetween" | "equal" | "notEqual" | "greaterThan" | "lessThan" | "greaterThanOrEqual" | "lessThanOrEqual";

export interface DataValidation {
  type: "any" | "list" | "whole" | "decimal" | "date" | "time" | "textLength" | "custom";
  /** Formulas or values: list items as '"a,b,c"' or a range "$D$1:$D$9", numbers, dates. */
  formulae?: unknown[];
  allowBlank?: boolean;
  operator?: DataValidationOperator;
  error?: string;
  errorTitle?: string;
  errorStyle?: "stop" | "warning" | "information";
  prompt?: string;
  promptTitle?: string;
  showErrorMessage?: boolean;
  showInputMessage?: boolean;
}

/** The exceljs-shaped object each sheetcraft validation was made from, given back as set. */
const validationSource = new WeakMap<core.DataValidation, DataValidation>();

/** Excel's serial number of a date in the 1900 system, as exceljs writes date validations. */
const dateSerial = (d: Date) => d.getTime() / 86400000 + 25569;

function validationIn(v: DataValidation, ref: string): core.DataValidation {
  const f = (v.formulae ?? []).map((x) => (v.type === "date" ? String(dateSerial(x instanceof Date ? x : new Date(x as string))) : String(x)));
  const out: core.DataValidation = { ref, type: v.type ?? "any" };
  if (f[0] !== undefined) out.formula1 = f[0];
  if (f[1] !== undefined) out.formula2 = f[1];
  if (v.operator && v.operator !== "between" && v.type !== "list") out.operator = v.operator;
  if (v.allowBlank && out.type !== "any") out.allowBlank = true;
  if (v.showInputMessage) out.showInputMessage = true;
  if (v.showErrorMessage) out.showErrorMessage = true;
  if (v.errorStyle && v.errorStyle !== "stop") out.errorStyle = v.errorStyle;
  for (const k of ["promptTitle", "prompt", "errorTitle", "error"] as const) if (v[k]) out[k] = v[k];
  return out;
}

function validationOut(v: core.DataValidation): DataValidation {
  const known = validationSource.get(v);
  if (known) return known;
  const out: DataValidation = { type: v.type };
  const parse = (s: string): unknown => {
    switch (v.type) {
      case "whole":
      case "textLength": {
        const n = Number(s);
        return Number.isInteger(n) ? n : s;
      }
      case "decimal": {
        const n = Number(s);
        return s.trim() !== "" && Number.isFinite(n) ? n : s;
      }
      case "date": {
        const n = Number(s);
        return s.trim() !== "" && Number.isFinite(n) ? new Date(Math.round((n - 25569) * 86400000)) : s;
      }
      default:
        return s;
    }
  };
  const formulae = [v.formula1, v.formula2].filter((x): x is string => x !== undefined).map(parse);
  if (formulae.length) {
    out.formulae = formulae;
    if (!["any", "list", "custom"].includes(v.type)) out.operator = v.operator ?? "between";
  }
  if (v.type !== "any" && v.allowBlank) out.allowBlank = true;
  if (v.showInputMessage) out.showInputMessage = true;
  if (v.showErrorMessage) out.showErrorMessage = true;
  if (v.errorStyle) out.errorStyle = v.errorStyle;
  for (const k of ["promptTitle", "prompt", "errorTitle", "error"] as const) if (v[k] !== undefined) out[k] = v[k];
  return out;
}

/** A sheet's validations, by address or range, as exceljs's `worksheet.dataValidations`. */
export class DataValidations {
  /** @internal */
  constructor(readonly worksheet: Worksheet) {}

  #list(): core.DataValidation[] {
    return this.worksheet.sheetcraft.validations;
  }

  /** Give a cell or range a validation, replacing what it had there; alike validations share one entry. */
  add(address: string, validation: DataValidation | undefined | null): DataValidation | undefined | null {
    const area = parseArea(address);
    this.remove(address);
    if (!validation) return validation;
    const list = this.#list();
    const alike = list.find((v) => same(validationOut(v), validation));
    if (alike) {
      const src = validationSource.get(alike);
      const next = validationIn(validation, refOf(addArea(parseAreas(alike.ref), area)));
      Object.assign(alike, next);
      if (src) validationSource.set(alike, src);
    } else {
      const v = validationIn(validation, encodeRange(area));
      validationSource.set(v, validation);
      list.push(v);
    }
    return validation;
  }

  /** The validation covering a cell (or the whole of a range). */
  find(address: string): DataValidation | undefined {
    const area = parseArea(address);
    const v = this.#list().find((x) => parseAreas(x.ref).some((r) => contains(r, area)));
    return v && validationOut(v);
  }

  /** Take a cell or range out of every validation. */
  remove(address: string): void {
    const area = parseArea(address);
    const list = this.#list();
    for (let i = list.length - 1; i >= 0; i--) {
      const v = list[i];
      const areas = parseAreas(v.ref);
      if (!areas.some((r) => rangesOverlap(r, area))) continue;
      const left = subtractArea(areas, area);
      if (left.length) v.ref = refOf(left);
      else list.splice(i, 1);
    }
  }

  /** Validations by address or range, as exceljs reads them (a range written as its cells is given per range here). */
  get model(): Record<string, DataValidation> {
    const out: Record<string, DataValidation> = {};
    for (const v of this.#list()) for (const r of parseAreas(v.ref)) out[encodeRange(r)] = validationOut(v);
    return out;
  }
}

const refOf = (rects: core.Range[]) => rects.map(encodeRange).join(" ");

// ---------------------------------------------------------------- defined names

/** "Sheet1!$A$1:$B$2" or "'My sheet'!A1" → sheet and area. */
function decodeLocation(loc: string): { sheet: string; area: core.Range } {
  const i = loc.lastIndexOf("!");
  if (i < 0) throw new RangeError(`a name's location needs a sheet: "${loc}"`);
  let sheet = loc.slice(0, i);
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
  return { sheet, area: parseArea(loc.slice(i + 1)) };
}
const quoteSheet = (s: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(s) && !/^[A-Za-z]{1,3}\d+$/.test(s) ? s : `'${s.replace(/'/g, "''")}'`);
const absArea = (r: core.Range) => {
  const a = (row: number, col: number) => `$${colToName(col)}$${row}`;
  return r.top === r.bottom && r.left === r.right ? a(r.top, r.left) : `${a(r.top, r.left)}:${a(r.bottom, r.right)}`;
};

/** A name's areas by sheet, when its formula is only cell ranges; undefined for constants and formulas. */
function nameAreas(ref: string): Map<string, core.Range[]> | undefined {
  const out = new Map<string, core.Range[]>();
  // split on commas outside quotes
  const parts: string[] = [];
  let cur = "", q = false;
  for (const ch of ref.replace(/^=/, "")) {
    if (ch === "'") q = !q;
    if (ch === "," && !q) {
      parts.push(cur);
      cur = "";
    } else cur += ch;
  }
  parts.push(cur);
  try {
    for (const p of parts) {
      const { sheet, area } = decodeLocation(p.trim());
      out.set(sheet, [...(out.get(sheet) ?? []), area]);
    }
  } catch {
    return undefined;
  }
  return out;
}
function nameRef(areas: Map<string, core.Range[]>): string {
  const parts: string[] = [];
  for (const [sheet, rects] of areas) for (const r of rects) parts.push(`${quoteSheet(sheet)}!${absArea(r)}`);
  return parts.join(",");
}

/**
 * Workbook-wide names of cells and ranges, as exceljs's `workbook.definedNames`. Names local to a
 * sheet, built-in names (print areas, …) and names of constants or formulas are left alone; use
 * `workbook.sheetcraft.names` for those.
 */
export class DefinedNames {
  /** @internal */
  constructor(readonly workbook: Workbook) {}

  #names(): core.DefinedName[] {
    return this.workbook.sheetcraft.names.filter((n) => n.sheet === undefined && !n.name.startsWith("_xlnm.") && nameAreas(n.ref));
  }
  #change(name: string, f: (areas: Map<string, core.Range[]>) => void) {
    const names = this.workbook.sheetcraft.names;
    let n = names.find((x) => x.sheet === undefined && x.name.toLowerCase() === name.toLowerCase());
    const areas = n ? nameAreas(n.ref) : new Map<string, core.Range[]>();
    if (!areas) throw new Error(`defined name "${name}" is not a range`);
    f(areas);
    for (const [s, r] of areas) if (!r.length) areas.delete(s);
    if (!areas.size) {
      if (n) names.splice(names.indexOf(n), 1);
      return;
    }
    if (!n) names.push((n = { name, ref: "" }));
    n.ref = nameRef(areas);
  }

  /** Name a cell or range: add("Sheet1!$A$1:$B$2", "prices"). */
  add(location: string, name: string): void {
    const { sheet, area } = decodeLocation(location);
    this.#change(name, (m) => m.set(sheet, addArea(m.get(sheet) ?? [], area)));
  }
  addEx(location: { sheetName: string; address?: string; row?: number; col?: number }, name: string): void {
    this.add(`${quoteSheet(location.sheetName)}!${location.address ?? encodeAddress(location.row!, location.col!)}`, name);
  }
  /** Take a cell or range out of a name; the name goes when nothing is left. */
  remove(location: string, name: string): void {
    const { sheet, area } = decodeLocation(location);
    if (!this.#names().some((n) => n.name.toLowerCase() === name.toLowerCase())) return;
    this.#change(name, (m) => m.set(sheet, subtractArea(m.get(sheet) ?? [], area)));
  }
  removeEx(location: { sheetName: string; address?: string; row?: number; col?: number }, name: string): void {
    this.remove(`${quoteSheet(location.sheetName)}!${location.address ?? encodeAddress(location.row!, location.col!)}`, name);
  }
  /** Take a cell out of every name. */
  removeAllNames(location: string | { sheetName: string; address?: string; row?: number; col?: number }): void {
    const loc = typeof location === "string" ? location : `${quoteSheet(location.sheetName)}!${location.address ?? encodeAddress(location.row!, location.col!)}`;
    for (const n of this.#names()) this.remove(loc, n.name);
  }
  /** Names covering a cell: getNames("Sheet1!A1"). */
  getNames(location: string): string[] {
    const { sheet, area } = decodeLocation(location);
    return this.#names()
      .filter((n) => (nameAreas(n.ref)!.get(sheet) ?? []).some((r) => contains(r, area)))
      .map((n) => n.name);
  }
  getNamesEx(location: { sheetName: string; address?: string; row?: number; col?: number }): string[] {
    return this.getNames(`${quoteSheet(location.sheetName)}!${location.address ?? encodeAddress(location.row!, location.col!)}`);
  }
  /** A name's ranges, as "Sheet1!$A$1:$B$2". */
  getRanges(name: string): { name: string; ranges: string[] } {
    const n = this.#names().find((x) => x.name.toLowerCase() === name.toLowerCase());
    if (!n) return { name, ranges: [] };
    const ranges: string[] = [];
    for (const [s, rects] of nameAreas(n.ref)!) for (const r of rects) ranges.push(`${quoteSheet(s)}!${absArea(r)}`);
    return { name: n.name, ranges };
  }
  /** Each name with each cell it covers that exists. */
  forEach(cb: (name: string, cell: Cell) => void): void {
    for (const n of this.#names())
      for (const [s, rects] of nameAreas(n.ref)!) {
        const ws = this.workbook.getWorksheet(s);
        if (!ws) continue;
        for (const c of ws.sheetcraft.cells()) if (rects.some((r) => covers(r, c.row, c.col))) cb(n.name, ws.wrap(c));
      }
  }
  get model(): { name: string; ranges: string[] }[] {
    return this.#names().map((n) => this.getRanges(n.name));
  }
  set model(value: { name: string; ranges: string[] }[]) {
    const names = this.workbook.sheetcraft.names;
    for (const n of this.#names()) names.splice(names.indexOf(n), 1);
    for (const d of value) for (const r of d.ranges) this.add(r, d.name);
  }
}

// ---------------------------------------------------------------- images

export interface Image {
  extension: "jpeg" | "png" | "gif" | string;
  base64?: string;
  filename?: string;
  buffer?: Uint8Array;
}

export interface AnchorModel {
  nativeCol: number;
  nativeColOff: number;
  nativeRow: number;
  nativeRowOff: number;
}

/** A corner of an image, 0-based as exceljs counts: `col` and `row` with the fraction into the cell. */
export class Anchor implements AnchorModel {
  nativeCol = 0;
  nativeColOff = 0;
  nativeRow = 0;
  nativeRowOff = 0;
  /** @internal */
  constructor(
    readonly worksheet?: Worksheet,
    at?: Partial<AnchorModel> & { col?: number; row?: number },
  ) {
    if (at?.nativeCol !== undefined) {
      this.nativeCol = at.nativeCol || 0;
      this.nativeColOff = at.nativeColOff || 0;
      this.nativeRow = at.nativeRow || 0;
      this.nativeRowOff = at.nativeRowOff || 0;
    } else if (at?.col !== undefined) {
      this.col = at.col;
      this.row = at.row ?? 0;
    }
  }
  // exceljs's cell sizes in EMU: a set column width × 10000 (else 640000), a set row height × 10000 (else 180000)
  get colWidth(): number {
    const w = this.worksheet?.sheetcraft.columns.get(this.nativeCol + 1)?.width;
    return w !== undefined && w !== 9 ? Math.floor(w * 10000) : 640000;
  }
  get rowHeight(): number {
    const h = this.worksheet?.sheetcraft.rows.get(this.nativeRow + 1)?.height;
    return h ? Math.floor(h * 10000) : 180000;
  }
  get col(): number {
    return this.nativeCol + Math.min(this.colWidth - 1, this.nativeColOff) / this.colWidth;
  }
  set col(v: number) {
    this.nativeCol = Math.floor(v);
    this.nativeColOff = Math.floor((v - this.nativeCol) * this.colWidth);
  }
  get row(): number {
    return this.nativeRow + Math.min(this.rowHeight - 1, this.nativeRowOff) / this.rowHeight;
  }
  set row(v: number) {
    this.nativeRow = Math.floor(v);
    this.nativeRowOff = Math.floor((v - this.nativeRow) * this.rowHeight);
  }
  get model(): AnchorModel {
    return { nativeCol: this.nativeCol, nativeColOff: this.nativeColOff, nativeRow: this.nativeRow, nativeRowOff: this.nativeRowOff };
  }
}

type AnchorInput = Partial<AnchorModel> & { col?: number; row?: number };
export interface ImageRange {
  tl: AnchorInput;
  br?: AnchorInput;
  ext?: { width: number; height: number };
  editAs?: "oneCell" | "twoCell" | "absolute";
  hyperlinks?: unknown;
}

const pointOf = (a: Anchor): core.PicturePoint => ({ col: a.nativeCol + 1, row: a.nativeRow + 1, colOffset: a.nativeColOff, rowOffset: a.nativeRowOff });
const anchorOf = (ws: Worksheet, p: core.PicturePoint) =>
  new Anchor(ws, { nativeCol: p.col - 1, nativeColOff: p.colOffset ?? 0, nativeRow: p.row - 1, nativeRowOff: p.rowOffset ?? 0 });

/** Each picture's image id in its workbook's media list. */
const pictureImage = new WeakMap<core.Picture, number>();
/** One-cell anchors made without an editAs, which exceljs leaves unset until the file is read back. */
const unsetEditAs = new WeakSet<core.PictureAnchor>();
/** Bytes still to be read from a file before writing, by the placeholder pictures hold. */
// ---------------------------------------------------------------- tables

export type TableTotalsFunction = "none" | "average" | "countNums" | "count" | "max" | "min" | "stdDev" | "var" | "sum" | "custom";

export interface TableColumnProperties {
  name: string;
  /** Show this column's filter button. */
  filterButton?: boolean;
  totalsRowLabel?: string;
  totalsRowFunction?: TableTotalsFunction;
  /** The formula of a "custom" totals function, without "="; validate() fills it in for the others. */
  totalsRowFormula?: string | null;
  /** The value shown in the totals cell until Excel calculates it. */
  totalsRowResult?: CellFormulaValue["result"];
  /** A style given to the column's cells when the table is stored. */
  style?: Style;
}

export interface TableStyleProperties {
  theme?: string | null;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
}

export interface TableProperties {
  name: string;
  displayName?: string;
  /** The top-left cell. */
  ref: string;
  headerRow?: boolean;
  totalsRow?: boolean;
  style?: TableStyleProperties;
  columns: TableColumnProperties[];
  rows: CellValue[][];
}

/** The table model as exceljs keeps it, with the ranges worked out by validate(). */
export interface TableModel extends TableProperties {
  tableRef?: string;
  autoFilterRef?: string;
}

const tableWrappers = new WeakMap<core.Table, Table>();

export class TableColumn {
  /** @internal */
  constructor(
    readonly table: Table,
    readonly column: TableColumnProperties,
    readonly index: number,
  ) {}
  #set<K extends keyof TableColumnProperties>(k: K, v: TableColumnProperties[K]) {
    this.table.cacheState();
    this.column[k] = v;
  }
  get name() {
    return this.column.name;
  }
  set name(v: string) {
    this.#set("name", v);
  }
  get filterButton() {
    return this.column.filterButton;
  }
  set filterButton(v: boolean | undefined) {
    this.column.filterButton = v;
    this.table.dirty = true;
  }
  get style() {
    return this.column.style;
  }
  set style(v: Style | undefined) {
    this.column.style = v;
  }
  get totalsRowLabel() {
    return this.column.totalsRowLabel;
  }
  set totalsRowLabel(v: string | undefined) {
    this.#set("totalsRowLabel", v);
  }
  get totalsRowFunction() {
    return this.column.totalsRowFunction;
  }
  set totalsRowFunction(v: TableTotalsFunction | undefined) {
    this.#set("totalsRowFunction", v);
  }
  get totalsRowResult() {
    return this.column.totalsRowResult;
  }
  set totalsRowResult(v: CellFormulaValue["result"]) {
    this.#set("totalsRowResult", v);
  }
  get totalsRowFormula() {
    return this.column.totalsRowFormula;
  }
  set totalsRowFormula(v: string | null | undefined) {
    this.#set("totalsRowFormula", v);
  }
}

const TOTALS = new Set(["none", "average", "countNums", "count", "max", "min", "stdDev", "var", "sum", "custom"]);

/**
 * A table: a sheetcraft table (`.sheetcraft`) with the exceljs model and methods. Changes to rows,
 * columns, ref, header and totals rows reach the cells on commit(), as in exceljs.
 */
export class Table {
  /** @internal */
  table: TableModel;
  /** The sheetcraft table underneath. */
  readonly sheetcraft: core.Table;
  /** @internal The model has changes the sheetcraft table has not had yet. */
  dirty = false;
  #cache?: { ref: string; width: number; tableHeight: number };

  /** @internal */
  constructor(
    readonly worksheet: Worksheet,
    model: TableProperties,
    t?: core.Table,
  ) {
    this.table = model;
    // A table read from a file is taken as it is, as exceljs does; a new one gets defaults.
    if (!t) this.validate();
    this.sheetcraft = t ?? { name: model.name, ref: this.table.tableRef!, columns: [] };
    tableWrappers.set(this.sheetcraft, this);
    if (!t) this.sync();
  }

  /** @internal A table read from a file or made with the sheetcraft API. */
  static fromCore(ws: Worksheet, t: core.Table): Table {
    const r = decodeRange(t.ref);
    const header = t.headerRow !== false;
    const totals = t.totalsRow === true;
    const buttons = header && t.autoFilter !== false;
    const model: TableModel = {
      name: t.name,
      displayName: t.name,
      ref: encodeAddress(r.top, r.left),
      headerRow: header,
      totalsRow: totals,
      style: {
        theme: t.style?.name ?? null,
        showFirstColumn: !!t.style?.showFirstColumn,
        showLastColumn: !!t.style?.showLastColumn,
        showRowStripes: !!t.style?.showRowStripes,
        showColumnStripes: !!t.style?.showColumnStripes,
      },
      columns: t.columns.map((c) =>
        defined({
          name: c.name,
          filterButton: buttons && !c.hiddenButton,
          totalsRowLabel: c.totalsRowLabel,
          totalsRowFunction: c.totalsRowFunction,
          totalsRowFormula: c.totalsRowFunction === "custom" ? c.totalsRowFormula : undefined,
        }),
      ),
      rows: [],
      tableRef: encodeRange(r),
    };
    if (buttons) model.autoFilterRef = encodeRange({ ...r, bottom: r.bottom - (totals ? 1 : 0) });
    const w = new Table(ws, model, t);
    w.table.rows = w.#cellRows(r.top + (header ? 1 : 0), r.bottom - (totals ? 1 : 0), r.left);
    return w;
  }

  #cellRows(top: number, bottom: number, left: number): CellValue[][] {
    const rows: CellValue[][] = [];
    for (let i = top; i <= bottom; i++)
      rows.push(this.table.columns.map((_, j) => (this.worksheet.sheetcraft.getCell(i, left + j) ? this.worksheet.getCell(i, left + j).value : null)));
    return rows;
  }

  /** The formula of a column's totals cell, or null. */
  getFormula(column: TableColumnProperties): string | null {
    if (column.totalsRowFunction === "none" || column.totalsRowFunction === undefined) return null;
    if (!TOTALS.has(column.totalsRowFunction)) throw new Error(`Invalid Totals Row Function: ${column.totalsRowFunction}`);
    return totalsFormula(this.table.name, { name: column.name, totalsRowFunction: column.totalsRowFunction, totalsRowFormula: column.totalsRowFormula ?? undefined }) ?? null;
  }

  get width(): number {
    return this.table.columns.length;
  }
  get height(): number {
    return this.table.rows.length;
  }
  get filterHeight(): number {
    return this.height + (this.table.headerRow ? 1 : 0);
  }
  get tableHeight(): number {
    return this.filterHeight + (this.table.totalsRow ? 1 : 0);
  }

  /** Fill in defaults and work out the ranges; throws if the model is incomplete. */
  validate(): void {
    const t = this.table;
    const assign = <O extends object, K extends keyof O>(o: O, k: K, v: O[K]) => {
      if (o[k] === undefined) o[k] = v;
    };
    assign(t, "headerRow", true);
    assign(t, "totalsRow", false);
    assign(t, "style", {});
    assign(t.style!, "theme", "TableStyleMedium2");
    assign(t.style!, "showFirstColumn", false);
    assign(t.style!, "showLastColumn", false);
    assign(t.style!, "showRowStripes", false);
    assign(t.style!, "showColumnStripes", false);
    if (!t.ref) throw new Error("Table must have ref");
    if (!t.columns) throw new Error("Table must have column definitions");
    if (!t.rows) throw new Error("Table must have row definitions");
    const { row, col } = decodeAddress(t.ref.replace(/\$/g, ""));
    const { width, filterHeight, tableHeight } = this;
    t.autoFilterRef = encodeRange({ top: row, left: col, bottom: row + filterHeight - 1, right: col + width - 1 });
    t.tableRef = encodeRange({ top: row, left: col, bottom: row + tableHeight - 1, right: col + width - 1 });
    t.columns.forEach((c, i) => {
      if (!c.name) throw new Error(`Column ${i} must have a name`);
      if (i === 0) assign(c, "totalsRowLabel", "Total");
      else {
        assign(c, "totalsRowFunction", "none");
        c.totalsRowFormula = this.getFormula(c);
      }
    });
  }

  /** @internal Bring the sheetcraft table up to date with the model. */
  sync(): void {
    const t = this.table, c = this.sheetcraft;
    c.name = t.name;
    c.ref = t.tableRef!;
    if (t.headerRow) delete c.headerRow;
    else c.headerRow = false;
    if (t.totalsRow) c.totalsRow = true;
    else delete c.totalsRow;
    // No column shows a button: no filter at all, rather than one with every button hidden.
    if (t.columns.some((m) => m.filterButton)) delete c.autoFilter;
    else c.autoFilter = false;
    const old = c.columns;
    c.columns = t.columns.map((m, i) => {
      // keep what the model does not hold (a calculated column's formula, …) when the column is the one read
      const prev = old[i]?.name === m.name ? old[i] : undefined;
      const out: core.TableColumn = prev ? { ...prev } : { name: m.name };
      out.name = m.name;
      delete out.totalsRowFunction;
      delete out.totalsRowFormula;
      delete out.totalsRowLabel;
      delete out.hiddenButton;
      if (m.totalsRowFunction && m.totalsRowFunction !== "none") out.totalsRowFunction = m.totalsRowFunction;
      if (m.totalsRowFunction === "custom" && m.totalsRowFormula) out.totalsRowFormula = m.totalsRowFormula;
      if (m.totalsRowLabel !== undefined) out.totalsRowLabel = m.totalsRowLabel;
      if (!m.filterButton && c.autoFilter !== false) out.hiddenButton = true;
      return out;
    });
    const s = t.style ?? {};
    c.style = defined({
      name: s.theme ?? undefined,
      showFirstColumn: !!s.showFirstColumn,
      showLastColumn: !!s.showLastColumn,
      showRowStripes: !!s.showRowStripes,
      showColumnStripes: !!s.showColumnStripes,
    });
    this.dirty = false;
  }

  /** Write the header, rows and totals into the sheet's cells. */
  store(): void {
    const t = this.table, ws = this.worksheet;
    const { row, col } = decodeAddress(t.ref.replace(/\$/g, ""));
    const put = (cell: Cell, style: Style | undefined) => {
      if (style) for (const k of Object.keys(style) as (keyof Style)[]) (cell as Style)[k] = style[k] as never;
    };
    let n = row;
    if (t.headerRow) {
      t.columns.forEach((c, j) => {
        const cell = ws.getCell(n, col + j);
        cell.value = c.name;
        put(cell, c.style);
      });
      n++;
    }
    for (const data of t.rows) {
      data.forEach((v, j) => {
        const cell = ws.getCell(n, col + j);
        cell.value = v;
        put(cell, t.columns[j]?.style);
      });
      n++;
    }
    if (t.totalsRow) {
      t.columns.forEach((c, j) => {
        const cell = ws.getCell(n, col + j);
        if (j === 0) cell.value = c.totalsRowLabel ?? null;
        else {
          const f = this.getFormula(c);
          cell.value = f !== null ? ({ formula: f, result: c.totalsRowResult } as CellFormulaValue) : null;
        }
        put(cell, c.style);
      });
    }
    this.sync();
  }

  get model(): TableModel {
    return this.table;
  }
  set model(m: TableModel) {
    this.table = m;
    this.dirty = true;
  }

  /** @internal A change waits for commit(). */
  get pending(): boolean {
    return this.#cache !== undefined;
  }
  /** @internal After rows moved underneath: take the table's new place and rows from the sheet. */
  refresh(): void {
    const t = this.table;
    const r = decodeRange(this.sheetcraft.ref);
    t.ref = encodeAddress(r.top, r.left);
    t.tableRef = encodeRange(r);
    if (t.autoFilterRef) t.autoFilterRef = encodeRange({ ...r, bottom: r.bottom - (t.totalsRow ? 1 : 0) });
    t.rows = this.#cellRows(r.top + (t.headerRow ? 1 : 0), r.bottom - (t.totalsRow ? 1 : 0), r.left);
  }

  /** @internal Remember the footprint before a change, and the rows as the cells hold them now. */
  cacheState(): void {
    if (this.#cache) return;
    const r = decodeRange(this.sheetcraft.ref);
    this.table.rows = this.#cellRows(r.top + (this.table.headerRow ? 1 : 0), r.bottom - (this.table.totalsRow ? 1 : 0), r.left);
    this.#cache = { ref: this.ref, width: this.width, tableHeight: this.tableHeight };
    this.dirty = true;
  }

  /** Apply changes to rows, columns, ref, header or totals row to the sheet. */
  commit(): void {
    const cache = this.#cache;
    if (!cache) return;
    this.validate();
    const at = decodeAddress(cache.ref.replace(/\$/g, ""));
    const clear = (i: number, j: number) => {
      if (this.worksheet.sheetcraft.getCell(at.row + i, at.col + j)) this.worksheet.getCell(at.row + i, at.col + j).value = null;
    };
    if (this.ref !== cache.ref) {
      for (let i = 0; i < cache.tableHeight; i++) for (let j = 0; j < cache.width; j++) clear(i, j);
    } else {
      for (let i = this.tableHeight; i < cache.tableHeight; i++) for (let j = 0; j < cache.width; j++) clear(i, j);
      for (let i = 0; i < this.tableHeight; i++) for (let j = this.width; j < cache.width; j++) clear(i, j);
    }
    this.#cache = undefined;
    this.store();
  }

  /** Add a row of values, at the end or before data row `rowNumber` (0-based). */
  addRow(values: CellValue[], rowNumber?: number): void {
    this.cacheState();
    if (rowNumber === undefined) this.table.rows.push(values);
    else this.table.rows.splice(rowNumber, 0, values);
  }
  removeRows(rowIndex: number, count = 1): void {
    this.cacheState();
    this.table.rows.splice(rowIndex, count);
  }
  getColumn(colIndex: number): TableColumn {
    return new TableColumn(this, this.table.columns[colIndex], colIndex);
  }
  /** Add a column with its values, at the right or at `colIndex`. */
  addColumn(column: TableColumnProperties, values: CellValue[], colIndex?: number): void {
    this.cacheState();
    if (colIndex === undefined) {
      this.table.columns.push(column);
      this.table.rows.forEach((r, i) => r.push(values[i]));
    } else {
      this.table.columns.splice(colIndex, 0, column);
      this.table.rows.forEach((r, i) => r.splice(colIndex, 0, values[i]));
    }
  }
  removeColumns(colIndex: number, count = 1): void {
    this.cacheState();
    this.table.columns.splice(colIndex, count);
    this.table.rows.forEach((r) => r.splice(colIndex, count));
  }

  get ref(): string {
    return this.table.ref;
  }
  set ref(v: string) {
    this.cacheState();
    this.table.ref = v;
  }
  get name(): string {
    return this.table.name;
  }
  set name(v: string) {
    this.table.name = v;
    this.dirty = true;
  }
  get displayName(): string {
    return this.table.displayName ?? this.table.name;
  }
  get headerRow(): boolean {
    return !!this.table.headerRow;
  }
  set headerRow(v: boolean) {
    this.cacheState();
    this.table.headerRow = v;
  }
  get totalsRow(): boolean {
    return !!this.table.totalsRow;
  }
  set totalsRow(v: boolean) {
    this.cacheState();
    this.table.totalsRow = v;
  }
  get theme(): string | null | undefined {
    return this.table.style?.theme;
  }
  set theme(v: string | null | undefined) {
    this.#style().theme = v;
  }
  get showFirstColumn(): boolean {
    return !!this.table.style?.showFirstColumn;
  }
  set showFirstColumn(v: boolean) {
    this.#style().showFirstColumn = v;
  }
  get showLastColumn(): boolean {
    return !!this.table.style?.showLastColumn;
  }
  set showLastColumn(v: boolean) {
    this.#style().showLastColumn = v;
  }
  get showRowStripes(): boolean {
    return !!this.table.style?.showRowStripes;
  }
  set showRowStripes(v: boolean) {
    this.#style().showRowStripes = v;
  }
  get showColumnStripes(): boolean {
    return !!this.table.style?.showColumnStripes;
  }
  set showColumnStripes(v: boolean) {
    this.#style().showColumnStripes = v;
  }
  #style(): TableStyleProperties {
    this.dirty = true;
    return (this.table.style ??= {});
  }
}

const pendingFiles = new WeakMap<Uint8Array, string>();

function rangeOf(args: (string | number)[]): string {
  if (args.length === 1 && typeof args[0] === "string") return args[0];
  if (args.length === 2) return `${args[0]}:${args[1]}`;
  if (args.length === 4 && args.every((a) => typeof a === "number")) {
    const [t, l, b, r] = args as number[];
    return encodeRange({ top: Math.min(t, b), left: Math.min(l, r), bottom: Math.max(t, b), right: Math.max(l, r) });
  }
  throw new TypeError(`bad range: ${args.join(", ")}`);
}

// ---------------------------------------------------------------- conditional formatting

export interface ConditionalFormattingValue {
  type: "min" | "max" | "num" | "percent" | "percentile" | "formula";
  /** A number, or a formula for type "formula". */
  value?: number | string;
}

/**
 * One rule, as exceljs takes it. Text, blank and error rules are `{ type: "containsText", operator }`
 * with operator "containsText", "containsBlanks", "notContainsBlanks", "containsErrors" or
 * "notContainsErrors"; sheetcraft also takes "notContainsText", "beginsWith" and "endsWith".
 */
export interface ConditionalFormattingRule {
  type:
    | "expression" | "cellIs" | "top10" | "aboveAverage" | "colorScale" | "dataBar" | "iconSet" | "containsText"
    | "timePeriod" | "duplicateValues" | "uniqueValues" | "beginsWith" | "endsWith" | "notContainsText"
    | "containsBlanks" | "notContainsBlanks" | "containsErrors" | "notContainsErrors";
  priority?: number;
  /** For highlighting rules: what a matching cell looks like (font, fill, border, numFmt). */
  style?: Style;
  formulae?: (string | number)[];
  operator?: string;
  /** Text rules: the text; the formula is made from it when `formulae` is left out. */
  text?: string;
  timePeriod?: core.TimePeriod;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  equalAverage?: boolean;
  stdDev?: number;
  stopIfTrue?: boolean;
  /** Color scales, data bars and icon sets: the thresholds. */
  cfvo?: ConditionalFormattingValue[];
  /** A color scale's colors (one per threshold), or a data bar's color. */
  color?: Color | Color[];
  iconSet?: string;
  reverse?: boolean;
  showValue?: boolean;
  minLength?: number;
  maxLength?: number;
  [other: string]: unknown;
}

export interface ConditionalFormattingOptions {
  ref: string;
  rules: ConditionalFormattingRule[];
}

const TEXT_RULES = new Set(["containsText", "containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors", "notContainsText", "beginsWith", "endsWith"]);
// Icon sets exceljs writes only in Excel 2010's extension, which sheetcraft does not write.
const EXT_ICONS = new Set(["3Triangles", "3Stars", "5Boxes"]);

function cfvoIn(v: ConditionalFormattingValue): core.CfValue {
  const out: core.CfValue = { type: v?.type };
  if (v?.value !== undefined && v.value !== null) out.value = String(v.value);
  return out;
}
function cfvoOut(v: core.CfValue): ConditionalFormattingValue {
  const out: ConditionalFormattingValue = { type: v.type };
  if (v.value !== undefined) out.value = /^-?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(v.value) ? Number(v.value) : v.value;
  return out;
}

function cfStyleIn(s: Style): core.CfStyle {
  const out: core.CfStyle = {};
  if (s.font) out.font = toFont(s.font);
  if (s.fill) {
    const f = s.fill;
    out.fill = f.type === "pattern" ? defined({ type: "pattern" as const, pattern: f.pattern, fgColor: toColor(f.fgColor), bgColor: toColor(f.bgColor) }) : (toFill(f) as core.GradientFill);
  }
  if (s.border) out.border = toBorder(s.border);
  if (s.alignment) out.alignment = toAlignment(s.alignment);
  if (s.protection) out.protection = defined({ ...s.protection });
  const nf = s.numFmt as string | { formatCode?: string } | undefined;
  if (nf !== undefined) out.numFmt = typeof nf === "string" ? nf : nf.formatCode;
  return defined(out);
}
function cfStyleOut(s: core.CfStyle): Style {
  return defined({
    font: fromFont(s.font),
    fill: s.fill && (s.fill.type === "pattern" ? (defined({ type: "pattern", pattern: s.fill.pattern, fgColor: fromColor(s.fill.fgColor), bgColor: fromColor(s.fill.bgColor) }) as FillPattern) : fromFill(s.fill)),
    border: fromBorder(s.border),
    alignment: fromAlignment(s.alignment),
    protection: s.protection && { ...s.protection },
    numFmt: s.numFmt,
  });
}

function periodFormula(p: string, tl: string): string | undefined {
  switch (p) {
    case "thisWeek": return `AND(TODAY()-ROUNDDOWN(${tl},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${tl},0)-TODAY()<=7-WEEKDAY(TODAY()))`;
    case "lastWeek": return `AND(TODAY()-ROUNDDOWN(${tl},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${tl},0)<(WEEKDAY(TODAY())+7))`;
    case "nextWeek": return `AND(ROUNDDOWN(${tl},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${tl},0)-TODAY()<(15-WEEKDAY(TODAY())))`;
    case "yesterday": return `FLOOR(${tl},1)=TODAY()-1`;
    case "today": return `FLOOR(${tl},1)=TODAY()`;
    case "tomorrow": return `FLOOR(${tl},1)=TODAY()+1`;
    case "last7Days": return `AND(TODAY()-FLOOR(${tl},1)<=6,FLOOR(${tl},1)<=TODAY())`;
    case "lastMonth": return `AND(MONTH(${tl})=MONTH(EDATE(TODAY(),0-1)),YEAR(${tl})=YEAR(EDATE(TODAY(),0-1)))`;
    case "thisMonth": return `AND(MONTH(${tl})=MONTH(TODAY()),YEAR(${tl})=YEAR(TODAY()))`;
    case "nextMonth": return `AND(MONTH(${tl})=MONTH(EDATE(TODAY(),0+1)),YEAR(${tl})=YEAR(EDATE(TODAY(),0+1)))`;
  }
  return undefined;
}

/** An exceljs rule as a sheetcraft rule; `at` is the first range of the formatting. */
function cfRuleIn(r: ConditionalFormattingRule, where: string, at: string): core.CfRule {
  if (!r || typeof r !== "object") throw new TypeError(`${where}: a rule must be an object`);
  let type = r.type as string;
  let operator = r.operator;
  if (type === "containsText") {
    // exceljs: the operator says which text rule; the file's type is the operator
    if (operator === "notContains") operator = "notContainsText";
    if (operator !== undefined && TEXT_RULES.has(operator)) type = operator;
    operator = undefined;
  } else if (TEXT_RULES.has(type)) operator = undefined;
  const out: core.CfRule = { type: type as core.CfRuleType };
  if (r.priority !== undefined) out.priority = r.priority;
  if (r.stopIfTrue) out.stopIfTrue = true;
  if (r.style && !["colorScale", "dataBar", "iconSet"].includes(type)) out.style = cfStyleIn(r.style);
  if (type === "cellIs" && operator !== undefined) out.operator = operator as core.CfOperator;
  if (r.formulae?.length) out.formulas = r.formulae.map((f) => String(f));
  if (r.text !== undefined) out.text = String(r.text);
  if (r.timePeriod !== undefined) {
    out.timePeriod = r.timePeriod;
    if (!out.formulas) {
      // the formula exceljs (and Excel) writes for the period, from the range's top-left cell
      const first = decodeRange(at.replace(/\$/g, ""));
      const f = periodFormula(r.timePeriod, encodeAddress(first.top, first.left));
      if (f) out.formulas = [f];
    }
  }
  if (type === "top10") {
    if (r.rank !== undefined) out.rank = r.rank;
    if (r.percent) out.percent = true;
    if (r.bottom) out.bottom = true;
  }
  if (type === "aboveAverage") {
    if (r.aboveAverage === false) out.aboveAverage = false;
    if (r.equalAverage) out.equalAverage = true;
    if (r.stdDev !== undefined) out.stdDev = r.stdDev;
  }
  const cfvo = r.cfvo ?? [];
  if (type === "colorScale") {
    const colors = Array.isArray(r.color) ? r.color : [];
    out.colorScale = { values: cfvo.map(cfvoIn), colors: colors.map((c) => toColor(c) ?? {}) };
  } else if (type === "dataBar") {
    const color = Array.isArray(r.color) ? r.color[0] : r.color;
    if (cfvo.length !== 2 || !color) throw new Error(`${where}: a data bar needs 2 cfvo and a color`);
    const bar: core.DataBar = { values: [cfvoIn(cfvo[0]), cfvoIn(cfvo[1])], color: toColor(color)! };
    if (r.minLength !== undefined) bar.minLength = r.minLength;
    if (r.maxLength !== undefined) bar.maxLength = r.maxLength;
    if (r.showValue === false) bar.showValue = false;
    out.dataBar = bar;
  } else if (type === "iconSet") {
    if (r.custom || r.icons || (r.iconSet !== undefined && EXT_ICONS.has(r.iconSet)))
      throw new Error(`${where}: icon set "${r.iconSet}"${r.icons ? " with custom icons" : ""} needs Excel 2010's extension, which sheetcraft does not write`);
    // exceljs's default name "3TrafficLights" is not one Excel knows; it means "3TrafficLights1"
    const set: core.IconSet = { iconSet: r.iconSet === undefined || r.iconSet === "3TrafficLights" ? "3TrafficLights1" : r.iconSet, values: cfvo.map(cfvoIn) };
    if (r.reverse) set.reverse = true;
    if (r.showValue === false) set.showValue = false;
    out.iconSet = set;
  }
  return out;
}

/** A sheetcraft rule in exceljs's shape, as exceljs reads it from a file. */
function cfRuleOut(r: core.CfRule): ConditionalFormattingRule {
  const t = r.type;
  const out: ConditionalFormattingRule = t === "containsBlanks" || t === "notContainsBlanks" || t === "containsErrors" || t === "notContainsErrors" || t === "containsText"
    ? { type: "containsText", operator: t }
    : { type: t };
  if (r.operator !== undefined && out.operator === undefined) out.operator = r.operator;
  if (r.priority !== undefined) out.priority = r.priority;
  if (r.stopIfTrue) out.stopIfTrue = true;
  if (r.style) out.style = cfStyleOut(r.style);
  if (r.formulas?.length) out.formulae = [...r.formulas];
  if (r.text !== undefined) out.text = r.text;
  if (r.timePeriod !== undefined) out.timePeriod = r.timePeriod;
  if (r.rank !== undefined) out.rank = r.rank;
  if (r.percent) out.percent = true;
  if (r.bottom) out.bottom = true;
  if (r.aboveAverage === false) out.aboveAverage = false;
  if (r.equalAverage) out.equalAverage = true;
  if (r.stdDev !== undefined) out.stdDev = r.stdDev;
  if (r.colorScale) {
    out.cfvo = r.colorScale.values.map(cfvoOut);
    out.color = r.colorScale.colors.map((c) => fromColor(c) ?? {});
  } else if (r.dataBar) {
    const d = r.dataBar;
    out.cfvo = d.values.map(cfvoOut);
    out.color = fromColor(d.color) ?? {};
    if (d.minLength !== undefined) out.minLength = d.minLength;
    if (d.maxLength !== undefined) out.maxLength = d.maxLength;
    if (d.showValue === false) out.showValue = false;
  } else if (r.iconSet) {
    const s = r.iconSet;
    out.iconSet = s.iconSet ?? "3TrafficLights1";
    out.cfvo = s.values.map(cfvoOut);
    if (s.reverse) out.reverse = true;
    if (s.showValue === false) out.showValue = false;
  }
  return out;
}

/** Deep copy of plain data, to tell later whether a rule was changed. */
const snapshot = <T>(v: T): T => structuredClone(v);

/**
 * A sheet's conditional formatting in exceljs's shape: a plain array, read from the sheetcraft
 * model when first asked for and written back to it before the file is written. Rules left as read
 * keep what sheetcraft keeps of them (their Excel 2010 extension link, a pivot flag).
 */
export class ConditionalFormattings {
  #list: ConditionalFormattingOptions[] | undefined;
  #from = new WeakMap<object, { core: object; snap: unknown }>();

  constructor(private readonly ws: core.Worksheet) {}

  get list(): ConditionalFormattingOptions[] {
    if (!this.#list) {
      this.#list = this.ws.conditionalFormats.map((f) => {
        const o: ConditionalFormattingOptions = { ref: f.ref, rules: f.rules.map((r) => {
          const e = cfRuleOut(r);
          this.#from.set(e, { core: r, snap: snapshot(e) });
          return e;
        }) };
        this.#from.set(o, { core: f, snap: f.ref });
        return o;
      });
    }
    return this.#list;
  }
  set list(v: ConditionalFormattingOptions[]) {
    this.#list = v ?? [];
  }
  /** Forget the exceljs list, to make it again from the sheetcraft model. */
  reset(): void {
    this.#list = undefined;
  }

  /** Write the exceljs list into the sheetcraft model, if it was used. */
  sync(): void {
    if (!this.#list) return;
    const sheet = this.ws.name;
    const formats = this.#list.map((f) => {
      if (!f || typeof f.ref !== "string") throw new TypeError(`${sheet}: a conditional formatting needs a ref`);
      const where = `${sheet}!${f.ref} conditional formatting`;
      if (!Array.isArray(f.rules)) throw new TypeError(`${where}: rules must be an array`);
      const first = f.ref.trim().split(/\s+/)[0];
      const rules = f.rules.map((r) => {
        const known = this.#from.get(r);
        return known && same(r, known.snap) ? (known.core as core.CfRule) : cfRuleIn(r, where, first);
      });
      const out: core.ConditionalFormat = { ref: f.ref.trim().split(/\s+/).map((p) => p.replace(/\$/g, "")).join(" "), rules };
      const known = this.#from.get(f);
      if (known && known.snap === f.ref && (known.core as core.ConditionalFormat).pivot) out.pivot = true;
      return out;
    });
    this.ws.conditionalFormats.splice(0, this.ws.conditionalFormats.length, ...formats);
  }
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
    await this.workbook.beforeWrite();
    return asBuffer(await core.write(this.workbook.sheetcraft));
  }
  async readFile(path: string): Promise<Workbook> {
    const fs = await import("node:fs/promises");
    return this.load(await fs.readFile(path));
  }
  async writeFile(path: string): Promise<void> {
    const fs = await import("node:fs/promises");
    await this.workbook.beforeWrite();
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

  constructor() {
    // As exceljs: the text properties start empty and both dates at now.
    const now = new Date();
    Object.assign(this.#core.properties, { category: "", company: "", created: now, description: "", keywords: "", manager: "", modified: now, subject: "", title: "" });
  }

  // Document properties, kept in the sheetcraft workbook's `properties`.
  get creator() { return this.#core.properties.creator; }
  set creator(v: string | undefined) { this.#prop("creator", v); }
  get lastModifiedBy() { return this.#core.properties.lastModifiedBy; }
  set lastModifiedBy(v: string | undefined) { this.#prop("lastModifiedBy", v); }
  get created() { return this.#core.properties.created; }
  set created(v: Date | undefined) { this.#prop("created", v); }
  get modified() { return this.#core.properties.modified; }
  set modified(v: Date | undefined) { this.#prop("modified", v); }
  get lastPrinted() { return this.#core.properties.lastPrinted; }
  set lastPrinted(v: Date | undefined) { this.#prop("lastPrinted", v); }
  get title() { return this.#core.properties.title; }
  set title(v: string | undefined) { this.#prop("title", v); }
  get subject() { return this.#core.properties.subject; }
  set subject(v: string | undefined) { this.#prop("subject", v); }
  get keywords() { return this.#core.properties.keywords; }
  set keywords(v: string | undefined) { this.#prop("keywords", v); }
  get category() { return this.#core.properties.category; }
  set category(v: string | undefined) { this.#prop("category", v); }
  get description() { return this.#core.properties.description; }
  set description(v: string | undefined) { this.#prop("description", v); }
  get company() { return this.#core.properties.company; }
  set company(v: string | undefined) { this.#prop("company", v); }
  get manager() { return this.#core.properties.manager; }
  set manager(v: string | undefined) { this.#prop("manager", v); }
  get language() { return this.#core.properties.language; }
  set language(v: string | undefined) { this.#prop("language", v); }
  get contentStatus() { return this.#core.properties.contentStatus; }
  set contentStatus(v: string | undefined) { this.#prop("contentStatus", v); }
  /** A number, as in exceljs; stored as text. */
  get revision(): number | undefined {
    const r = this.#core.properties.revision;
    const n = r === undefined ? NaN : Number.parseInt(r, 10);
    return Number.isNaN(n) ? undefined : n;
  }
  set revision(v: number | undefined) { this.#prop("revision", v === undefined || v === null ? undefined : String(v)); }
  #prop<K extends keyof core.DocumentProperties>(k: K, v: core.DocumentProperties[K] | null | undefined) {
    if (v === undefined || v === null) delete this.#core.properties[k];
    else this.#core.properties[k] = v;
  }

  /** Workbook-wide names of cells and ranges (`cell.name` for one cell). */
  readonly definedNames = new DefinedNames(this);
  #media: { image: Image & { type: "image"; name?: string }; data?: Uint8Array }[] = [];

  /** The sheetcraft workbook underneath. */
  get sheetcraft(): core.Workbook {
    return this.#core;
  }
  /** @internal */
  replace(wb: core.Workbook) {
    this.#core = wb;
    this.#sheets = new Map();
    this.#nextId = 1;
    this.#media = [];
    for (const s of wb.sheets) {
      this.#wrap(s);
      for (const p of s.pictures) this.imageIdOf(p);
    }
  }

  /** Add an image to place with worksheet.addImage: { buffer | base64 | filename, extension }. Returns its id. */
  addImage(image: Image): number {
    if (!image || (image.buffer === undefined && image.base64 === undefined && image.filename === undefined)) throw new TypeError("an image needs a buffer, base64 or filename");
    this.#media.push({ image: { ...image, type: "image" } });
    return this.#media.length - 1;
  }
  getImage(id: number): (Image & { type: "image"; name?: string }) | undefined {
    return this.#media[id]?.image;
  }
  /** @internal The bytes of an image (a placeholder, read when writing, for a file). */
  imageData(id: number): Uint8Array {
    const m = this.#media[id];
    if (!m) throw new RangeError(`no image with id ${id}`);
    if (!m.data) {
      const { buffer, base64, filename } = m.image;
      if (buffer !== undefined) m.data = toBytes(buffer);
      else if (base64 !== undefined) {
        const bin = atob(base64.slice(base64.indexOf(",") + 1));
        m.data = Uint8Array.from(bin, (ch) => ch.charCodeAt(0));
      } else {
        m.data = new Uint8Array(0);
        pendingFiles.set(m.data, filename!);
      }
    }
    return m.data;
  }
  /** @internal A picture's image id, adding read pictures' bytes to the media list. */
  imageIdOf(p: core.Picture): number {
    const known = pictureImage.get(p);
    if (known !== undefined) return known;
    let id = this.#media.findIndex((m) => m.data === p.data);
    if (id < 0) {
      id = this.#media.push({ image: { type: "image", name: `image${this.#media.length + 1}`, extension: p.type === "jpg" ? "jpeg" : p.type, buffer: asBuffer(p.data) }, data: p.data }) - 1;
    }
    pictureImage.set(p, id);
    return id;
  }
  /** @internal Bring tables and conditional formatting changed through the exceljs model up to date, and read image files. */
  async beforeWrite(): Promise<void> {
    for (const s of this.#core.sheets) for (const t of s.tables) if (tableWrappers.get(t)?.dirty) tableWrappers.get(t)!.sync();
    for (const s of this.#core.sheets) this.#sheets.get(s)?.cf.sync();
    await this.#loadImageFiles();
  }
  /**
   * @internal Insert (count > 0) or delete rows of a sheet through the sheetcraft model. The edit
   * reaches every sheet (formulas, tables, rules), so changes held in exceljs models go into the
   * sheetcraft one first, and the models are made again from it after.
   */
  shiftRows(ws: Worksheet, at: number, count: number, cols = false): void {
    if (count === 0) return;
    for (const s of this.#core.sheets)
      for (const t of s.tables) {
        const w = tableWrappers.get(t);
        if (w?.pending) throw new Error(`${ws.name}: commit() the changes to table ${t.name} before inserting or deleting rows`);
        if (w?.dirty) w.sync();
      }
    for (const s of this.#core.sheets) this.#sheets.get(s)?.cf.sync();
    const before = new Map(this.#core.sheets.map((s) => [s, JSON.stringify(s.conditionalFormats)]));
    if (cols) {
      if (count > 0) ws.sheetcraft.insertColumns(at, count);
      else ws.sheetcraft.deleteColumns(at, -count);
    } else if (count > 0) ws.sheetcraft.insertRows(at, count);
    else ws.sheetcraft.deleteRows(at, -count);
    for (const s of this.#core.sheets) {
      // a list the edit did not touch stays as given
      if (JSON.stringify(s.conditionalFormats) !== before.get(s)) this.#sheets.get(s)?.cf.reset();
      for (const t of s.tables) tableWrappers.get(t)?.refresh();
    }
    ws.rowsShifted();
    if (cols) ws.columnsShifted(at, count);
  }
  /** Read image files added by filename into the pictures that use them. */
  async #loadImageFiles(): Promise<void> {
    const read = new Map<Uint8Array, Uint8Array>();
    for (const s of this.#core.sheets)
      for (const p of s.pictures) {
        const file = pendingFiles.get(p.data);
        if (file === undefined) continue;
        let bytes = read.get(p.data);
        if (!bytes) {
          const fs = await import("node:fs/promises");
          read.set(p.data, (bytes = new Uint8Array(await fs.readFile(file))));
        }
        p.data = bytes;
      }
    for (const m of this.#media) if (m.data && read.has(m.data)) m.data = read.get(m.data);
  }
  #wrap(s: core.Worksheet): Worksheet {
    let w = this.#sheets.get(s);
    if (!w) this.#sheets.set(s, (w = this.makeSheet(s, this.#nextId++)));
    return w;
  }
  /** @internal The wrapper for a sheetcraft sheet. */
  protected makeSheet(s: core.Worksheet, id: number): Worksheet {
    return new Worksheet(this, id, s);
  }

  addWorksheet(name?: string, options: AddWorksheetOptions = {}): Worksheet {
    const ws = this.#wrap(this.#core.addSheet(name ?? `sheet${this.#nextId}`));
    this.sheetOptions(ws, options);
    return ws;
  }
  /** @internal */
  protected sheetOptions(ws: Worksheet, options: AddWorksheetOptions) {
    if (options.state) ws.state = options.state;
    if (options.views) ws.views = options.views;
    if (options.properties) ws.properties = options.properties;
    if (options.pageSetup) ws.setPageSetupOption(options.pageSetup);
    if (options.headerFooter) ws.headerFooter = options.headerFooter;
    ws.autoFilter = options.autoFilter ?? null;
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


// ---------------------------------------------------------------- streaming (stream.xlsx)

/** A Node writable stream, or anything shaped like one. */
interface NodeWritable {
  write(chunk: Uint8Array): boolean;
  end(cb?: () => void): unknown;
  once(event: string, cb: (...args: unknown[]) => void): unknown;
  removeListener?(event: string, cb: (...args: unknown[]) => void): unknown;
}

export interface StreamWorkbookWriterOptions {
  /** Write the file here. */
  filename?: string;
  /** Write to this stream (ended by commit()). With neither, read the bytes from `readable`. */
  stream?: NodeWritable;
  /** Write cell styles. Without it, as with exceljs, cells are written unstyled and dates as mm-dd-yy. */
  useStyles?: boolean;
  /** Keep text in one shared table (smaller files when text repeats; it stays in memory until commit). */
  useSharedStrings?: boolean;
  /** Accepted for exceljs code; the compression is sheetcraft's own. */
  zip?: unknown;
  created?: Date;
  modified?: Date;
  creator?: string;
  lastModifiedBy?: string;
  lastPrinted?: Date;
}

/** Rows a streaming sheet holds after they are committed, before writing them out. */
const STREAM_BATCH = 100;

/**
 * exceljs's `stream.xlsx.WorkbookWriter`: rows are written out as they are committed, so a sheet
 * of any size needs little memory.
 *
 * ```ts
 * const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: "big.xlsx" });
 * const ws = wb.addWorksheet("Data");
 * for (const r of rows) ws.addRow(r).commit();
 * await wb.commit();
 * ```
 *
 * Committed rows go out while the program awaits; a loop that never awaits keeps them in memory
 * until then, as with exceljs. Sheets are written in the order they were added: the rows of a
 * later sheet are held until the sheets before it are committed.
 */
export class StreamWorkbookWriter extends Workbook {
  readonly #writer: core.WorkbookWriter;
  readonly #useStyles: boolean;
  /** Sheets whose sheetcraft part is not finished, in order. */
  readonly #open: StreamWorksheetWriter[] = [];
  #next?: core.SheetWriter;
  #work: Promise<void> = Promise.resolve();
  #waiting = false;
  #error?: unknown;
  readonly #sent: Promise<void>;
  #committed = false;
  /** The file's bytes, when neither `filename` nor `stream` was given. */
  readonly readable?: ReadableStream<Uint8Array>;

  constructor(options: StreamWorkbookWriterOptions = {}) {
    super();
    const writer = (this.#writer = new core.WorkbookWriter({ sharedStrings: !!options.useSharedStrings }));
    this.replace(writer.workbook);
    this.#useStyles = !!options.useStyles;
    // as exceljs: these four always, the other properties only when set
    this.created = options.created ?? new Date();
    this.modified = options.modified ?? this.created;
    this.creator = options.creator ?? "ExcelJS";
    this.lastModifiedBy = options.lastModifiedBy ?? "ExcelJS";
    if (options.lastPrinted) this.lastPrinted = options.lastPrinted;
    if (options.stream || options.filename !== undefined) {
      this.#sent = sendTo(writer.readable, options.stream, options.filename);
      this.#sent.catch((e) => {
        this.#error ??= e;
        writer.abort(e);
      });
    } else {
      this.readable = writer.readable;
      this.#sent = Promise.resolve();
    }
  }

  /** @internal */
  protected makeSheet(s: core.Worksheet, id: number): Worksheet {
    if (!this.#next) throw new Error("add sheets to a streaming workbook with addWorksheet()");
    return new StreamWorksheetWriter(this, id, s, this.#next);
  }

  addWorksheet(name?: string, options: AddWorksheetOptions = {}): StreamWorksheetWriter {
    this.#check();
    this.#next = this.#writer.openSheet(name ?? `sheet${this.worksheets.length + 1}`);
    const ws = this.getWorksheet(this.#next.name) as StreamWorksheetWriter;
    this.#next = undefined;
    this.#open.push(ws);
    this.sheetOptions(ws, options);
    return ws;
  }

  getWorksheet(nameOrId?: string | number): StreamWorksheetWriter | undefined {
    return super.getWorksheet(nameOrId) as StreamWorksheetWriter | undefined;
  }

  removeWorksheet(..._args: unknown[]): void {
    throw new Error("a streaming workbook cannot remove sheets");
  }

  #check() {
    if (this.#error !== undefined) throw this.#error;
    if (this.#committed) throw new Error("the workbook has been committed");
  }

  /** @internal Write out what the sheets have committed, after the work already queued. */
  schedule(): void {
    if (this.#error !== undefined) throw this.#error;
    if (this.#waiting) return;
    this.#waiting = true;
    this.#work = this.#work.then(async () => {
      this.#waiting = false;
      if (this.#error === undefined) await this.#drain();
    }).catch((e) => {
      this.#error ??= e;
      this.#writer.abort(e);
    });
  }

  /**
   * @internal Called as rows are committed: the first open sheet turns them into XML at once,
   * which takes far less memory than the cells while they wait to be sent.
   */
  rowsCommitted(ws: StreamWorksheetWriter): void {
    if (this.#open[0] !== ws || this.#error !== undefined) return;
    const upTo = ws.rowZero - 1;
    if (upTo - ws.flushed < STREAM_BATCH) return;
    this.#render(ws, upTo);
    this.schedule();
  }

  #render(ws: StreamWorksheetWriter, upTo: number) {
    if (!this.#useStyles) this.#unstyle(ws, upTo);
    ws.writer.render(upTo);
    ws.flushed = upTo;
    ws.forgetRows(upTo);
  }

  async #drain(): Promise<void> {
    while (this.#open.length) {
      const ws = this.#open[0];
      // the sheet can be committed while this waits for the writer, so look once
      const done = ws.committed;
      if (done) {
        if (!this.#useStyles) this.#unstyle(ws, Infinity);
        await this.beforeWrite();
        await ws.writer.commit();
        ws.flushed = Infinity;
        this.#open.shift();
        continue;
      }
      if (ws.rowZero - 1 > ws.flushed) this.#render(ws, ws.rowZero - 1);
      // nothing rendered yet: the sheet's columns and views can still change
      if (ws.flushed > 0) await ws.writer.flush(ws.flushed);
      // more may have come in meanwhile
      if (!ws.committed) return;
    }
  }

  /** As exceljs without useStyles: no cell, row or column styles, and dates as mm-dd-yy. */
  #unstyle(ws: StreamWorksheetWriter, upTo: number) {
    for (const n of ws.rowStyles.keys()) if (n <= upTo) ws.rowStyles.delete(n);
    for (const n of ws.columnStyles.keys()) ws.columnStyles.delete(n);
    for (const [n, cells] of cellsByRow(ws.sheetcraft)) {
      if (n > upTo) break;
      for (const c of cells) {
        c.style = undefined;
        c.styleName = undefined;
        c.numFmt = c.value instanceof Date ? "mm-dd-yy" : undefined;
      }
    }
  }

  /** Commit the sheets not yet committed and finish the file. */
  async commit(): Promise<this> {
    this.#check();
    for (const ws of this.#open) ws.commit();
    this.#committed = true;
    this.schedule();
    await this.#work;
    if (this.#error !== undefined) throw this.#error;
    try {
      await this.#writer.close();
      await this.#sent;
    } catch (e) {
      throw (this.#error ??= e);
    }
    if (this.#error !== undefined) throw this.#error;
    return this;
  }
}

/** Copy a web stream into a Node stream or a new file, waiting when the stream is full. */
async function sendTo(readable: ReadableStream<Uint8Array>, stream: NodeWritable | undefined, filename: string | undefined): Promise<void> {
  const out: NodeWritable = stream ?? ((await import("node:fs")).createWriteStream(filename!) as unknown as NodeWritable);
  let failed: unknown;
  let wake: (() => void) | undefined;
  const onError = (e: unknown) => {
    failed ??= e ?? new Error("write failed");
    wake?.();
  };
  out.once("error", onError);
  const wait = (event: string) =>
    new Promise<void>((resolve) => {
      wake = resolve;
      out.once(event, () => resolve());
    });
  const reader = readable.getReader();
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (failed !== undefined) throw failed;
      if (done) break;
      if (out.write(value) === false) await wait("drain");
      if (failed !== undefined) throw failed;
    }
    // a file is done when closed; another stream when all is written
    const ended = wait(stream ? "finish" : "close");
    out.end();
    await ended;
    if (failed !== undefined) throw failed;
  } catch (e) {
    reader.cancel(e).catch(() => {});
    throw e;
  } finally {
    out.removeListener?.("error", onError);
  }
}

/**
 * A sheet of a StreamWorkbookWriter (exceljs's WorksheetWriter). Rows are written out once
 * committed (`row.commit()` commits the rows before it too) and can no longer be read or changed.
 */
export class StreamWorksheetWriter extends Worksheet {
  /** The first row not committed. */
  #rowZero = 1;
  #committed = false;
  /** @internal Rows written out so far. */
  flushed = 0;

  /** @internal */
  constructor(
    workbook: StreamWorkbookWriter,
    id: number,
    sheet: core.Worksheet,
    /** @internal */
    readonly writer: core.SheetWriter,
  ) {
    super(workbook, id, sheet);
  }

  /** @internal */
  get rowZero(): number {
    return this.#rowZero;
  }
  get committed(): boolean {
    return this.#committed;
  }

  #open(n: number) {
    if (n < this.#rowZero) throw new Error("Out of bounds: this row has been committed");
    if (this.#committed) throw new Error(`${this.name}: the sheet has been committed`);
  }

  getRow(n: number): Row {
    this.#open(n);
    return super.getRow(n);
  }
  getCell(ref: string): Cell;
  getCell(row: number, col: number | string): Cell;
  getCell(a: string | number, b?: number | string): Cell {
    this.#open(typeof a === "string" ? decodeAddress(a).row : a);
    return typeof a === "string" ? super.getCell(a) : super.getCell(a, b!);
  }
  findRow(n: number): Row | undefined {
    return n < this.#rowZero ? undefined : super.findRow(n);
  }
  get rowCount(): number {
    return Math.max(super.rowCount, this.#rowZero - 1);
  }
  /** The last row not yet committed. */
  get lastRow(): Row | undefined {
    const n = super.rowCount;
    return n >= this.#rowZero ? this.getRow(n) : undefined;
  }

  /** @internal Row.commit(): rows up to `n` are done. */
  commitRow(n: number): void {
    if (this.#committed || n < this.#rowZero) return;
    this.#rowZero = n + 1;
    (this.workbook as StreamWorkbookWriter).rowsCommitted(this);
  }

  /** Write out the rest of the sheet. Nothing can be added to it after this. */
  commit(): void {
    if (this.#committed) return;
    this.#committed = true;
    (this.workbook as StreamWorkbookWriter).schedule();
  }

  spliceRows(..._args: unknown[]): void {
    throw new Error("rows cannot be inserted or deleted in a streaming sheet");
  }
  spliceColumns(..._args: unknown[]): void {
    throw new Error("columns cannot be inserted or deleted in a streaming sheet");
  }
  insertRow(..._args: unknown[]): Row {
    throw new Error("rows cannot be inserted or deleted in a streaming sheet");
  }
  insertRows(..._args: unknown[]): Row[] | undefined {
    throw new Error("rows cannot be inserted or deleted in a streaming sheet");
  }
  duplicateRow(..._args: unknown[]): void {
    throw new Error("rows cannot be inserted or deleted in a streaming sheet");
  }
  addTable(..._args: unknown[]): Table {
    throw new Error("tables cannot be added to a streaming sheet");
  }
}

// ---------------------------------------------------------------- streaming reads

type Listener = (...args: any[]) => void;

/** The few EventEmitter methods exceljs's readers are used through, without needing node:events. */
class Emitter {
  readonly #listeners = new Map<string, Listener[]>();
  on(event: string, fn: Listener): this {
    const list = this.#listeners.get(event) ?? [];
    list.push(fn);
    this.#listeners.set(event, list);
    return this;
  }
  addListener(event: string, fn: Listener): this {
    return this.on(event, fn);
  }
  once(event: string, fn: Listener): this {
    const once = (...args: unknown[]) => {
      this.off(event, once);
      fn(...args);
    };
    return this.on(event, once);
  }
  off(event: string, fn: Listener): this {
    const list = this.#listeners.get(event);
    if (list) {
      const i = list.indexOf(fn);
      if (i >= 0) list.splice(i, 1);
    }
    return this;
  }
  removeListener(event: string, fn: Listener): this {
    return this.off(event, fn);
  }
  removeAllListeners(event?: string): this {
    if (event === undefined) this.#listeners.clear();
    else this.#listeners.delete(event);
    return this;
  }
  listenerCount(event: string): number {
    return this.#listeners.get(event)?.length ?? 0;
  }
  /** Call the listeners; an "error" nobody listens for is thrown, as with EventEmitter. */
  emit(event: string, ...args: unknown[]): boolean {
    const list = this.#listeners.get(event);
    if (!list?.length) {
      if (event === "error") throw args[0];
      return false;
    }
    for (const fn of list.slice()) fn(...args);
    return true;
  }
}

/** What a streaming reader reads: a file name, a Node stream (any async iterable of chunks), bytes or a Blob. */
export type StreamReaderInput = string | ChunkSource | Uint8Array | ArrayBuffer | Blob;

export interface StreamWorkbookReaderOptions {
  /** "emit" (the default) gives the sheets; "ignore" reads none. */
  worksheets?: "emit" | "ignore";
  /** Only "cache" (the default): shared text is read before the rows. */
  sharedStrings?: "cache";
  /** Only "ignore" (the default): cells do not get their links. */
  hyperlinks?: "ignore";
  /**
   * "ignore" (the default, as in exceljs) leaves cells unstyled and dates as their serial numbers;
   * "cache" gives cells their styles and dates as Dates.
   */
  styles?: "cache" | "ignore";
  /** Only "ignore" (the default). */
  entries?: "ignore";
}

const READER_OPTIONS: Record<string, string[]> = {
  worksheets: ["emit", "ignore"],
  sharedStrings: ["cache"],
  hyperlinks: ["ignore"],
  styles: ["cache", "ignore"],
  entries: ["ignore"],
};

function readerOptions(options: StreamWorkbookReaderOptions): Required<StreamWorkbookReaderOptions> {
  const out = { worksheets: "emit", sharedStrings: "cache", hyperlinks: "ignore", styles: "ignore", entries: "ignore", ...options } as Required<StreamWorkbookReaderOptions>;
  for (const [k, allowed] of Object.entries(READER_OPTIONS)) {
    const v = (out as Record<string, unknown>)[k];
    if (!allowed.includes(v as string)) throw new Error(`stream.xlsx.WorkbookReader: ${k}: "${String(v)}" is not supported (${allowed.map((a) => `"${a}"`).join(" or ")})`);
  }
  return out;
}

async function readerSource(input: StreamReaderInput | undefined): Promise<core.ReadSource> {
  if (input === undefined || input === null) throw new TypeError("stream.xlsx.WorkbookReader: nothing to read");
  if (typeof input === "string") {
    // read by offset from the file, so a big file is not loaded whole
    const fs = await import("node:fs");
    return (await fs.openAsBlob(input)) as Blob;
  }
  if (input instanceof Uint8Array || input instanceof ArrayBuffer) return input;
  if (typeof Blob !== "undefined" && input instanceof Blob) return input;
  if (typeof (input as ChunkSource)[Symbol.asyncIterator] !== "function") throw new TypeError("stream.xlsx.WorkbookReader: cannot read from this input");
  // A stream cannot be read by offset: the ZIP's directory is at its end. Gather it.
  const parts: Uint8Array[] = [];
  for await (const ch of input as ChunkSource) parts.push(typeof ch === "string" ? new TextEncoder().encode(ch) : ch);
  const all = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  let at = 0;
  for (const p of parts) {
    all.set(p, at);
    at += p.length;
  }
  return all;
}

/** One event from parse(). */
export interface StreamReaderEvent<T> {
  eventType: string;
  value: T;
}

/**
 * exceljs's `stream.xlsx.WorkbookReader`: the rows of each sheet come out one at a time, so a sheet
 * of any size needs little memory.
 *
 * ```ts
 * const reader = new ExcelJS.stream.xlsx.WorkbookReader("big.xlsx", {});
 * for await (const ws of reader) {
 *   for await (const row of ws) console.log(row.number, row.values);
 * }
 * ```
 *
 * or with events: `reader.on("worksheet", (ws) => ws.on("row", …))` and `await reader.read()`.
 * A file name is read by offset; a stream is gathered into memory first (a .xlsx file's directory
 * is at its end), but its rows are still parsed one at a time. Sheets come in tab order.
 */
export class StreamWorkbookReader extends Emitter {
  input?: StreamReaderInput;
  options: Required<StreamWorkbookReaderOptions>;
  /** The sheetcraft reader, once reading has started. */
  sheetcraft?: core.WorkbookReader;
  /** @internal Holds the per-row sheets. */
  readonly scratch = new Workbook();

  constructor(input?: StreamReaderInput, options: StreamWorkbookReaderOptions = {}) {
    super();
    this.input = input;
    this.options = readerOptions(options);
  }

  /** Read everything, giving "worksheet" events (each sheet then gives "row" events), then "end" and "finished". */
  async read(input?: StreamReaderInput, options?: StreamWorkbookReaderOptions): Promise<void> {
    try {
      for await (const { eventType, value } of this.parse(input, options)) {
        if (eventType === "worksheet") {
          this.emit(eventType, value);
          await value.read();
        }
      }
      this.emit("end");
      this.emit("finished");
    } catch (error) {
      this.emit("error", error);
    }
  }

  async *[Symbol.asyncIterator](): AsyncGenerator<StreamWorksheetReader> {
    for await (const { eventType, value } of this.parse()) if (eventType === "worksheet") yield value;
  }

  /** The sheets as { eventType: "worksheet", value } events. */
  async *parse(input?: StreamReaderInput, options?: StreamWorkbookReaderOptions): AsyncGenerator<StreamReaderEvent<StreamWorksheetReader>> {
    if (options) this.options = readerOptions(options);
    const book = (this.sheetcraft = await core.WorkbookReader.open(await readerSource(input ?? this.input)));
    if (this.options.worksheets !== "emit") return;
    const sheets = book.workbook.sheets;
    for (let i = 0; i < sheets.length; i++) {
      if (!book.hasRows(i)) continue; // a chartsheet
      yield { eventType: "worksheet", value: new StreamWorksheetReader(this, book, i) };
    }
  }

  /** Workbook settings read from the file (date1904), once reading has started. */
  get properties(): { date1904: boolean } | undefined {
    return this.sheetcraft && { date1904: this.sheetcraft.workbook.date1904 };
  }
}

/** The rows and columns a streaming sheet's rows covered, as exceljs keeps them. */
export interface StreamDimensions {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/**
 * A sheet of a StreamWorkbookReader (exceljs's WorksheetReader). Iterate it, or listen for "row"
 * events and call read(). Each row is a Row of its own (its `worksheet` holds just that row), so
 * rows kept stay readable and rows let go are freed.
 */
export class StreamWorksheetReader extends Emitter {
  /** 1-based tab position. */
  readonly id: number;
  readonly name: string;
  readonly state: "visible" | "hidden" | "veryHidden";
  #dims?: StreamDimensions;

  /** @internal */
  constructor(
    readonly workbook: StreamWorkbookReader,
    private readonly book: core.WorkbookReader,
    private readonly index: number,
  ) {
    super();
    const s = book.workbook.sheets[index];
    this.id = index + 1;
    this.name = s.name;
    this.state = s.state ?? "visible";
  }

  /** The rows and columns seen so far; undefined before the first cell. */
  get dimensions(): StreamDimensions | undefined {
    return this.#dims && { ...this.#dims };
  }

  /** Not possible on a streaming sheet. */
  destroy(): never {
    throw new Error("Invalid Operation: destroy");
  }

  /** Read the rows, giving a "row" event for each, then "finished". */
  async read(): Promise<void> {
    try {
      for await (const events of this.parse()) for (const { eventType, value } of events) this.emit(eventType, value);
      this.emit("finished");
    } catch (error) {
      this.emit("error", error);
    }
  }

  async *[Symbol.asyncIterator](): AsyncGenerator<Row> {
    for await (const events of this.parse()) for (const e of events) if (e.eventType === "row") yield e.value;
  }

  /** The rows, as lists of { eventType: "row", value } events. Each pass reads the sheet anew. */
  async *parse(): AsyncGenerator<StreamReaderEvent<Row>[]> {
    const styled = this.workbook.options.styles === "cache";
    const date1904 = this.book.workbook.date1904;
    for await (const data of this.book.rows(this.index)) {
      const sheet = new core.Worksheet(this.name);
      for (const c of data.cells) {
        // As exceljs's streaming reader: a formula's result is a number even when shown as a date.
        if ((!styled || c.formula !== undefined) && c.value instanceof Date) {
          c.value = core.dateToSerial(c.value, date1904);
        }
        if (!styled) {
          c.numFmt = undefined;
          c.style = undefined;
          c.styleName = undefined;
        }
        this.#grow(data.number, c.col);
      }
      putCells(sheet, data.cells);
      if (data.info) {
        const info = { ...data.info };
        if (!styled) {
          delete info.numFmt;
          delete info.style;
          delete info.styleName;
        }
        sheet.rows.set(data.number, info);
      }
      const ws = new Worksheet(this.workbook.scratch, this.id, sheet);
      yield [{ eventType: "row", value: ws.getRow(data.number) }];
    }
  }

  #grow(row: number, col: number) {
    const d = this.#dims;
    if (!d) this.#dims = { top: row, left: col, bottom: row, right: col };
    else {
      d.top = Math.min(d.top, row);
      d.bottom = Math.max(d.bottom, row);
      d.left = Math.min(d.left, col);
      d.right = Math.max(d.right, col);
    }
  }
}

/** exceljs's streaming classes. */
export const stream = { xlsx: { WorkbookWriter: StreamWorkbookWriter, WorkbookReader: StreamWorkbookReader } };

const ExcelJS = { Workbook, ValueType, FormulaType, Anchor, stream };
export default ExcelJS;
