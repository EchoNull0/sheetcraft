import { kid, kids, escapeAttr, escapeText, type XmlElement } from "./xml.js";
import { colorXml, readColor, type Color } from "./styles.js";
import { MAX_COLS, MAX_ROWS } from "./address.js";

/** How the sheet is shown on screen (View tab). Unset properties take Excel's defaults. */
export interface SheetView {
  /** Gridlines shown (default true). */
  showGridLines?: boolean;
  /** Row numbers and column letters shown (default true). */
  showRowColHeaders?: boolean;
  /** Zeros shown as 0 rather than blank (default true). */
  showZeros?: boolean;
  /** Columns run right to left. */
  rightToLeft?: boolean;
  showRuler?: boolean;
  showOutlineSymbols?: boolean;
  showWhiteSpace?: boolean;
  /** The sheet's tab is selected when the file opens. */
  tabSelected?: boolean;
  /** Zoom in percent, 10 to 400. */
  zoomScale?: number;
  zoomScaleNormal?: number;
  zoomScalePageLayoutView?: number;
  zoomScaleSheetLayoutView?: number;
  view?: "normal" | "pageBreakPreview" | "pageLayout";
  /** The cell shown at the top left of the window, e.g. "C10". */
  topLeftCell?: string;
}

/** Page margins in inches. Missing values are filled with Excel's Normal margins when writing. */
export interface PageMargins {
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  header?: number;
  footer?: number;
}

export interface PrintOptions {
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
  /** Row numbers and column letters printed. */
  headings?: boolean;
  gridLines?: boolean;
}

export interface PageSetup {
  /** Excel's paper size number: 1 Letter, 9 A4, … */
  paperSize?: number;
  orientation?: "portrait" | "landscape";
  /** Print scale in percent, 10 to 400 (ignored when fitToPage is set). */
  scale?: number;
  /** Fit to fitToWidth × fitToHeight pages instead of scaling. 0 means any number of pages. */
  fitToPage?: boolean;
  fitToWidth?: number;
  fitToHeight?: number;
  pageOrder?: "downThenOver" | "overThenDown";
  firstPageNumber?: number;
  useFirstPageNumber?: boolean;
  blackAndWhite?: boolean;
  draft?: boolean;
  cellComments?: "none" | "asDisplayed" | "atEnd";
  errors?: "displayed" | "blank" | "dash" | "NA";
  copies?: number;
  horizontalDpi?: number;
  verticalDpi?: number;
}

/**
 * Header and footer text with Excel's codes: &L &C &R for the three parts, &P page number,
 * &N page count, &D date, &T time, &F file name, &A sheet name, &"font,style" &nn size.
 */
export interface HeaderFooter {
  oddHeader?: string;
  oddFooter?: string;
  evenHeader?: string;
  evenFooter?: string;
  firstHeader?: string;
  firstFooter?: string;
  differentOddEven?: boolean;
  differentFirst?: boolean;
  scaleWithDoc?: boolean;
  alignWithMargins?: boolean;
}

/** Where the outline's summary rows and columns sit (Data ▸ Outline settings). Both default to true. */
export interface OutlineSummary {
  below?: boolean;
  right?: boolean;
}

/**
 * Sheet protection (Review ▸ Protect Sheet). Attributes keep the file's meaning: for every action
 * flag, true means the action is still PREVENTED while the sheet is protected, false means it is
 * allowed. Excel's defaults when unset: formatCells, formatColumns, formatRows, insertColumns,
 * insertRows, insertHyperlinks, deleteColumns, deleteRows, sort, autoFilter, pivotTables are
 * prevented (true); selectLockedCells and selectUnlockedCells are allowed (false); objects and
 * scenarios are not protected (false).
 */
export interface SheetProtection {
  /** The sheet is protected (the other flags only apply then). */
  sheet?: boolean;
  objects?: boolean;
  scenarios?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  selectLockedCells?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  selectUnlockedCells?: boolean;
  /** Old 16-bit password hash as 4 hex digits; see sheetPasswordHash. */
  password?: string;
  /** Modern password hash (e.g. "SHA-512"), with hashValue, saltValue (base64) and spinCount as stored in the file. */
  algorithmName?: string;
  hashValue?: string;
  saltValue?: string;
  spinCount?: number;
}

/** Excel's old sheet password hash (the `password` attribute): 4 uppercase hex digits. Not secure; it only deters casual edits. */
export function sheetPasswordHash(password: string): string {
  let h = 0;
  const rot = (x: number) => ((x >> 14) & 1) | ((x << 1) & 0x7fff);
  for (let i = password.length - 1; i >= 0; i--) h = rot(h) ^ (password.charCodeAt(i) & 0xffff);
  h = rot(h) ^ password.length ^ 0xce4b;
  return h.toString(16).toUpperCase().padStart(4, "0");
}

/**
 * Excel's modern sheet password hash (SHA-512 with a salt and spin count), as the attributes
 * sheetProtection stores: { algorithmName, hashValue, saltValue, spinCount }. Uses Web Crypto, so
 * it is async and needs `globalThis.crypto` (Node 20+, browsers). `salt` is random unless given.
 */
export async function sheetPasswordSha512(
  password: string,
  options: { salt?: Uint8Array; spinCount?: number } = {},
): Promise<{ algorithmName: "SHA-512"; hashValue: string; saltValue: string; spinCount: number }> {
  const spinCount = options.spinCount ?? 100000;
  if (!Number.isInteger(spinCount) || spinCount < 0 || spinCount > 10_000_000) throw new Error(`invalid spinCount: ${spinCount}`);
  const salt = options.salt ?? globalThis.crypto.getRandomValues(new Uint8Array(16));
  const pw = new Uint8Array(password.length * 2);
  for (let i = 0; i < password.length; i++) {
    const c = password.charCodeAt(i);
    pw[2 * i] = c & 0xff;
    pw[2 * i + 1] = c >> 8;
  }
  const sha = async (data: Uint8Array) => new Uint8Array(await globalThis.crypto.subtle.digest("SHA-512", data as BufferSource));
  const cat = (a: Uint8Array, b: Uint8Array) => {
    const out = new Uint8Array(a.length + b.length);
    out.set(a);
    out.set(b, a.length);
    return out;
  };
  let key = await sha(cat(salt, pw));
  const it = new Uint8Array(4);
  const dv = new DataView(it.buffer);
  for (let i = 0; i < spinCount; i++) {
    dv.setUint32(0, i, true);
    key = await sha(cat(key, it));
  }
  const b64 = (b: Uint8Array) => {
    let s = "";
    for (const x of b) s += String.fromCharCode(x);
    return btoa(s);
  };
  return { algorithmName: "SHA-512", hashValue: b64(key), saltValue: b64(salt), spinCount };
}

type Kind = "b" | "n" | "s";
type Spec = Record<string, Kind>;

const VIEW: Spec = {
  showGridLines: "b", showRowColHeaders: "b", showZeros: "b", rightToLeft: "b", showRuler: "b", showOutlineSymbols: "b",
  showWhiteSpace: "b", tabSelected: "b", zoomScale: "n", zoomScaleNormal: "n", zoomScalePageLayoutView: "n",
  zoomScaleSheetLayoutView: "n", view: "s", topLeftCell: "s",
};
const PROTECTION: Spec = {
  algorithmName: "s", hashValue: "s", saltValue: "s", spinCount: "n", sheet: "b", objects: "b", scenarios: "b", formatCells: "b",
  formatColumns: "b", formatRows: "b", insertColumns: "b", insertRows: "b", insertHyperlinks: "b", deleteColumns: "b", deleteRows: "b",
  selectLockedCells: "b", sort: "b", autoFilter: "b", pivotTables: "b", selectUnlockedCells: "b", password: "s",
};
const MARGINS: Spec = { left: "n", right: "n", top: "n", bottom: "n", header: "n", footer: "n" };
const PRINT: Spec = { horizontalCentered: "b", verticalCentered: "b", headings: "b", gridLines: "b" };
const SETUP: Spec = {
  paperSize: "n", orientation: "s", scale: "n", fitToWidth: "n", fitToHeight: "n", pageOrder: "s", firstPageNumber: "n",
  useFirstPageNumber: "b", blackAndWhite: "b", draft: "b", cellComments: "s", errors: "s", copies: "n", horizontalDpi: "n", verticalDpi: "n",
};
const HF: Spec = { differentOddEven: "b", differentFirst: "b", scaleWithDoc: "b", alignWithMargins: "b" };
const HF_TEXT = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"] as const;

const ENUMS: Record<string, string[]> = {
  view: ["normal", "pageBreakPreview", "pageLayout"],
  orientation: ["portrait", "landscape", "default"],
  pageOrder: ["downThenOver", "overThenDown"],
  cellComments: ["none", "asDisplayed", "atEnd"],
  errors: ["displayed", "blank", "dash", "NA"],
};

const bool = (v: string) => v === "1" || v === "true";

function readAttrs(el: XmlElement | undefined, spec: Spec): Record<string, boolean | number | string> | undefined {
  if (!el) return undefined;
  const out: Record<string, boolean | number | string> = {};
  for (const [k, kind] of Object.entries(spec)) {
    const v = el.attrs[k];
    if (v === undefined) continue;
    if (kind === "b") out[k] = bool(v);
    else if (kind === "n") {
      if (Number.isFinite(Number(v)) && v.trim() !== "") out[k] = Number(v);
    } else out[k] = v;
  }
  return out;
}

/** Checks a model's values against the spec; unknown keys are an error. */
function check(where: string, model: object, spec: Spec, extra: string[] = []) {
  for (const [k, v] of Object.entries(model)) {
    if (v === undefined) continue;
    const kind = spec[k];
    if (!kind) {
      if (extra.includes(k)) continue;
      throw new Error(`${where}: unknown setting ${k}`);
    }
    if (kind === "b" && typeof v !== "boolean") throw new Error(`${where}: ${k} must be true or false`);
    if (kind === "n" && (typeof v !== "number" || !Number.isFinite(v))) throw new Error(`${where}: ${k} must be a number`);
    if (kind === "s" && typeof v !== "string") throw new Error(`${where}: ${k} must be text`);
    if (ENUMS[k] && !ENUMS[k].includes(v as string)) throw new Error(`${where}: ${k} must be one of ${ENUMS[k].join(", ")}`);
  }
}

function intIn(where: string, k: string, v: unknown, min: number, max: number) {
  if (v === undefined) return;
  if (typeof v !== "number" || !Number.isInteger(v) || v < min || v > max) throw new Error(`${where}: ${k} must be a whole number from ${min} to ${max}`);
}

/**
 * Attributes of an element we model: the source element's other attributes stay (but never an
 * r:id, whose printer settings we do not keep), then the model's, in spec order.
 */
function attrsXml(model: object, spec: Spec, src: XmlElement | undefined, drop: string[] = []): string {
  let a = "";
  if (src) for (const k in src.attrs) if (!(k in spec) && !drop.includes(k) && k !== "r:id") a += ` ${k}="${escapeAttr(src.attrs[k])}"`;
  const m = model as Record<string, boolean | number | string | undefined>;
  for (const k of Object.keys(spec)) {
    const v = m[k];
    if (v === undefined || drop.includes(k)) continue;
    a += ` ${k}="${typeof v === "boolean" ? (v ? 1 : 0) : escapeAttr(String(v))}"`;
  }
  return a;
}

// ---------- reading ----------

export interface SheetSettings {
  tabColor?: Color;
  outlineSummary?: OutlineSummary;
  view?: SheetView;
  margins?: PageMargins;
  printOptions?: PrintOptions;
  pageSetup?: PageSetup;
  headerFooter?: HeaderFooter;
  protection?: SheetProtection;
  rowBreaks: number[];
  colBreaks: number[];
}

function breaks(el: XmlElement | undefined, limit: number): number[] {
  const out: number[] = [];
  for (const b of el ? kids(el, "brk") : []) {
    const id = Number(b.attrs.id);
    if (Number.isInteger(id) && id >= 1 && id <= limit && !out.includes(id)) out.push(id);
  }
  return out.sort((a, b) => a - b);
}

/** The settings stored in a worksheet part around its rows. */
export function readSettings(doc: XmlElement): SheetSettings {
  const s: SheetSettings = { rowBreaks: breaks(kid(doc, "rowBreaks"), MAX_ROWS - 1), colBreaks: breaks(kid(doc, "colBreaks"), MAX_COLS - 1) };
  const pr = kid(doc, "sheetPr");
  const tab = readColor(pr && kid(pr, "tabColor"));
  if (tab) s.tabColor = tab;
  const ol = pr && kid(pr, "outlinePr");
  if (ol) {
    const o: OutlineSummary = {};
    if (ol.attrs.summaryBelow !== undefined) o.below = bool(ol.attrs.summaryBelow);
    if (ol.attrs.summaryRight !== undefined) o.right = bool(ol.attrs.summaryRight);
    if (Object.keys(o).length) s.outlineSummary = o;
  }
  const view = kid(kid(doc, "sheetViews") ?? doc, "sheetView");
  const v = readAttrs(view, VIEW) as SheetView | undefined;
  if (v && Object.keys(v).length) s.view = v;
  const m = readAttrs(kid(doc, "pageMargins"), MARGINS) as PageMargins | undefined;
  if (m && Object.keys(m).length) s.margins = m;
  const po = readAttrs(kid(doc, "printOptions"), PRINT) as PrintOptions | undefined;
  if (po && Object.keys(po).length) s.printOptions = po;
  const ps = (readAttrs(kid(doc, "pageSetup"), SETUP) ?? {}) as PageSetup;
  const fit = pr && kid(pr, "pageSetUpPr");
  if (fit && fit.attrs.fitToPage !== undefined) ps.fitToPage = bool(fit.attrs.fitToPage);
  if (Object.keys(ps).length) s.pageSetup = ps;
  const pr2 = readAttrs(kid(doc, "sheetProtection"), PROTECTION) as SheetProtection | undefined;
  if (kid(doc, "sheetProtection")) s.protection = pr2 ?? {};
  const hfEl = kid(doc, "headerFooter");
  if (hfEl) {
    const hf = (readAttrs(hfEl, HF) ?? {}) as HeaderFooter;
    for (const k of HF_TEXT) {
      const e = kid(hfEl, k);
      if (e) hf[k] = e.children.filter((c): c is string => typeof c === "string").join("");
    }
    if (Object.keys(hf).length) s.headerFooter = hf;
  }
  return s;
}

// ---------- writing ----------

export interface SheetSettingsSource {
  ws: {
    name: string;
    tabColor?: Color;
    outlineSummary?: OutlineSummary;
    view?: SheetView;
    margins?: PageMargins;
    printOptions?: PrintOptions;
    pageSetup?: PageSetup;
    headerFooter?: HeaderFooter;
    protection?: SheetProtection;
    rowBreaks: number[];
    colBreaks: number[];
  };
  /** The worksheet part read, when the sheet came from a file. */
  root?: XmlElement;
}

/** Normal margins, as Excel writes for a new sheet. */
const DEFAULT_MARGINS: Required<PageMargins> = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };

/** Throws for settings Excel would not accept. Called when writing. */
export function checkSettings(ws: SheetSettingsSource["ws"]) {
  const w = ws.name;
  if (ws.tabColor) colorXml("tabColor", ws.tabColor);
  if (ws.view) {
    check(w, ws.view, VIEW);
    for (const k of ["zoomScale", "zoomScaleNormal", "zoomScalePageLayoutView", "zoomScaleSheetLayoutView"] as const) intIn(`${w}: view`, k, ws.view[k], 10, 400);
  }
  if (ws.margins) {
    check(w, ws.margins, MARGINS);
    for (const [k, v] of Object.entries(ws.margins)) if (v !== undefined && v < 0) throw new Error(`${w}: margin ${k} cannot be negative`);
  }
  if (ws.printOptions) check(w, ws.printOptions, PRINT);
  if (ws.pageSetup) {
    check(w, ws.pageSetup, SETUP, ["fitToPage"]);
    if (ws.pageSetup.fitToPage !== undefined && typeof ws.pageSetup.fitToPage !== "boolean") throw new Error(`${w}: fitToPage must be true or false`);
    const p = ws.pageSetup;
    intIn(`${w}: pageSetup`, "scale", p.scale, 10, 400);
    intIn(`${w}: pageSetup`, "fitToWidth", p.fitToWidth, 0, 32767);
    intIn(`${w}: pageSetup`, "fitToHeight", p.fitToHeight, 0, 32767);
    intIn(`${w}: pageSetup`, "paperSize", p.paperSize, 0, 255);
    intIn(`${w}: pageSetup`, "copies", p.copies, 1, 32767);
    intIn(`${w}: pageSetup`, "horizontalDpi", p.horizontalDpi, 1, 65535);
    intIn(`${w}: pageSetup`, "verticalDpi", p.verticalDpi, 1, 65535);
    if (p.firstPageNumber !== undefined && (!Number.isInteger(p.firstPageNumber) || p.firstPageNumber < -32767 || p.firstPageNumber > 32767))
      throw new Error(`${w}: pageSetup: firstPageNumber must be a whole number`);
  }
  if (ws.protection) {
    check(w, ws.protection, PROTECTION);
    const p = ws.protection;
    if (p.password !== undefined && !/^[0-9A-Fa-f]{1,4}$/.test(p.password)) throw new Error(`${w}: protection.password must be 1 to 4 hex digits (use sheetPasswordHash)`);
    intIn(`${w}: protection`, "spinCount", p.spinCount, 0, 10000000);
  }
  if (ws.headerFooter) {
    check(w, ws.headerFooter, HF, [...HF_TEXT]);
    for (const k of HF_TEXT) {
      const t = ws.headerFooter[k];
      if (t !== undefined && typeof t !== "string") throw new Error(`${w}: ${k} must be text`);
      if (t !== undefined && t.length > 255) throw new Error(`${w}: ${k} is longer than Excel's 255 characters`);
    }
  }
  for (const [name, list, limit] of [["rowBreaks", ws.rowBreaks, MAX_ROWS - 1], ["colBreaks", ws.colBreaks, MAX_COLS - 1]] as const) {
    for (const n of list) if (!Number.isInteger(n) || n < 1 || n > limit) throw new Error(`${w}: ${name} must hold whole numbers from 1 to ${limit} (the break goes after that ${name === "rowBreaks" ? "row" : "column"})`);
  }
}

function stripUndefined<T extends object>(o: T): T {
  return Object.fromEntries(Object.entries(o).filter(([, v]) => v !== undefined)) as T;
}

function el(name: string, attrs: string, inner = ""): string {
  return inner ? `<${name}${attrs}>${inner}</${name}>` : `<${name}${attrs}/>`;
}

/** The sheet's attributes for <sheetView>: source attributes we do not model, then the model's. */
export function viewAttrs(ws: SheetSettingsSource["ws"], src: XmlElement | undefined): string {
  // workbookViewId always comes last, so a sheet written twice gives the same bytes.
  const a = attrsXml(ws.view ?? {}, VIEW, src, ["workbookViewId"]) + ` workbookViewId="${escapeAttr(src?.attrs.workbookViewId ?? "0")}"`;
  return a;
}

/** <sheetPr>: the source's own attributes and children we do not model, plus tab color, outline and fit to page. */
function sheetPrXml(ws: SheetSettingsSource["ws"], src: XmlElement | undefined, ns: (e: XmlElement) => string): string {
  const old = src && kid(src, "sheetPr");
  const fit = ws.pageSetup?.fitToPage;
  const o = ws.outlineSummary;
  let attrs = "";
  if (old) for (const k in old.attrs) attrs += ` ${k}="${escapeAttr(old.attrs[k])}"`;
  let inner = colorXml("tabColor", ws.tabColor);
  const oldOl = old && kid(old, "outlinePr");
  const olA = oldOl ? Object.entries(oldOl.attrs).filter(([k]) => k !== "summaryBelow" && k !== "summaryRight").map(([k, v]) => ` ${k}="${escapeAttr(v)}"`).join("") : "";
  const olM = (o?.below !== undefined ? ` summaryBelow="${o.below ? 1 : 0}"` : "") + (o?.right !== undefined ? ` summaryRight="${o.right ? 1 : 0}"` : "");
  if (olA + olM) inner += `<outlinePr${olA}${olM}/>`;
  const oldPs = old && kid(old, "pageSetUpPr");
  const psA = oldPs ? Object.entries(oldPs.attrs).filter(([k]) => k !== "fitToPage").map(([k, v]) => ` ${k}="${escapeAttr(v)}"`).join("") : "";
  const psM = fit !== undefined ? ` fitToPage="${fit ? 1 : 0}"` : "";
  if (psA + psM) inner += `<pageSetUpPr${psA}${psM}/>`;
  // Children of the old element we do not model stay after ours (none exist in the schema today).
  for (const c of old ? kids(old) : []) if (!["tabColor", "outlinePr", "pageSetUpPr"].includes(c.name)) inner += ns(c);
  return inner || attrs ? el("sheetPr", attrs, inner) : "";
}

function breaksXml(tag: string, list: number[], max: number): string {
  if (!list.length) return "";
  const sorted = [...new Set(list)].sort((a, b) => a - b);
  return `<${tag} count="${sorted.length}" manualBreakCount="${sorted.length}">${sorted.map((n) => `<brk id="${n}" max="${max}" man="1"/>`).join("")}</${tag}>`;
}

/** The generated parts of a worksheet that carry sheet settings, keyed by schema element name. */
export function settingsXml(s: SheetSettingsSource, serializeEl: (e: XmlElement) => string): Record<string, string> {
  const { ws, root } = s;
  checkSettings(ws);
  const gen: Record<string, string> = {};
  gen.sheetPr = sheetPrXml(ws, root, serializeEl);
  if (ws.printOptions && Object.keys(ws.printOptions).length) gen.printOptions = el("printOptions", attrsXml(ws.printOptions, PRINT, root && kid(root, "printOptions")));
  if (ws.margins) gen.pageMargins = el("pageMargins", attrsXml({ ...DEFAULT_MARGINS, ...stripUndefined(ws.margins) }, MARGINS, root && kid(root, "pageMargins")));
  const { fitToPage: _f, ...setup } = ws.pageSetup ?? {};
  void _f;
  const oldS = root && kid(root, "pageSetup");
  if (Object.keys(setup).length) gen.pageSetup = el("pageSetup", attrsXml(setup, SETUP, oldS));
  if (ws.protection) gen.sheetProtection = el("sheetProtection", attrsXml(ws.protection, PROTECTION, root && kid(root, "sheetProtection")));
  if (ws.headerFooter) {
    const hf = ws.headerFooter;
    const text = HF_TEXT.filter((k) => hf[k] !== undefined && hf[k] !== "").map((k) => `<${k}>${escapeText(hf[k]!)}</${k}>`).join("");
    const a = attrsXml(hf, HF, root && kid(root, "headerFooter"));
    if (text || a) gen.headerFooter = el("headerFooter", a, text);
  }
  gen.rowBreaks = breaksXml("rowBreaks", ws.rowBreaks, 16383);
  gen.colBreaks = breaksXml("colBreaks", ws.colBreaks, 1048575);
  return gen;
}

/** Elements settingsXml writes, so the carried copies are dropped. */
export const SETTINGS_ELEMENTS = ["sheetPr", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "sheetProtection"];
