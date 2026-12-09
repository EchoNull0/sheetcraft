// exceljs's per-sheet settings (worksheet.pageSetup, headerFooter, properties, views,
// sheetProtection) as live objects over the sheetcraft model: reading a property reads the model,
// assigning one writes it, as with exceljs's plain objects. Used by sheetcraft/exceljs.

import type * as core from "./index.js";
import type { HeaderFooter, PageSetup, SheetProtection } from "./page.js";
import type { Color } from "./styles.js";

type Section = "pageSetup" | "printOptions" | "headerFooter" | "margins";
// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Bag = Record<string, any>;

/** Change some keys of one settings object; undefined removes a key, and an empty object removes the object. */
function edit(ws: core.Worksheet, section: Section, set: Bag) {
  const cur: Bag = { ...((ws[section] as Bag | undefined) ?? {}) };
  for (const [k, v] of Object.entries(set)) {
    if (v === undefined) delete cur[k];
    else cur[k] = v;
  }
  (ws as unknown as Record<string, unknown>)[section] = Object.keys(cur).length ? cur : undefined;
}
const get = (ws: core.Worksheet, section: Section, key: string): unknown => (ws[section] as Bag | undefined)?.[key];

interface Prop {
  /** What exceljs shows when the sheet has nothing set. */
  fallback?: unknown;
  read?(ws: core.Worksheet): unknown;
  write(ws: core.Worksheet, v: unknown): void;
}

function section(name: Section, key: string, o: { fallback?: unknown; to?: (v: unknown) => unknown; from?: (v: unknown) => unknown; extra?: (v: unknown) => Bag } = {}): Prop {
  return {
    fallback: o.fallback,
    read: (ws) => {
      const v = get(ws, name, key);
      return v === undefined ? o.fallback : o.from ? o.from(v) : v;
    },
    write: (ws, v) => {
      const x = v === undefined || v === null ? undefined : o.to ? o.to(v) : v;
      edit(ws, name, { [key]: x, ...(o.extra ? o.extra(x) : {}) });
    },
  };
}

/** A DPI exceljs's own default (4294967295) does not fit Excel's field; leave it out. */
const dpi = (v: unknown) => (typeof v === "number" && v >= 1 && v <= 65535 ? v : undefined);
const bool = (v: unknown) => (v === undefined || v === null ? undefined : !!v);

const PAGE_SETUP: Record<string, Prop> = {
  paperSize: section("pageSetup", "paperSize"),
  orientation: section("pageSetup", "orientation", { fallback: "portrait" }),
  horizontalDpi: section("pageSetup", "horizontalDpi", { fallback: 4294967295, to: dpi }),
  verticalDpi: section("pageSetup", "verticalDpi", { fallback: 4294967295, to: dpi }),
  fitToPage: section("pageSetup", "fitToPage", { fallback: false, to: bool }),
  pageOrder: section("pageSetup", "pageOrder", { fallback: "downThenOver" }),
  blackAndWhite: section("pageSetup", "blackAndWhite", { fallback: false, to: bool }),
  draft: section("pageSetup", "draft", { fallback: false, to: bool }),
  cellComments: section("pageSetup", "cellComments", {
    fallback: "None",
    to: (v) => (v === "None" || v === "none" ? "none" : v === "asDisplyed" || v === "asDisplayed" ? "asDisplayed" : v),
    from: (v) => (v === "none" ? "None" : v),
  }),
  errors: section("pageSetup", "errors", { fallback: "displayed" }),
  scale: section("pageSetup", "scale", { fallback: 100 }),
  fitToWidth: section("pageSetup", "fitToWidth", { fallback: 1 }),
  fitToHeight: section("pageSetup", "fitToHeight", { fallback: 1 }),
  firstPageNumber: section("pageSetup", "firstPageNumber", { extra: (v) => ({ useFirstPageNumber: v === undefined ? undefined : true }) }),
  copies: section("pageSetup", "copies"),
  horizontalCentered: section("printOptions", "horizontalCentered", { fallback: false, to: bool }),
  verticalCentered: section("printOptions", "verticalCentered", { fallback: false, to: bool }),
  showRowColHeaders: section("printOptions", "headings", { fallback: false, to: bool }),
  showGridLines: section("printOptions", "gridLines", { fallback: false, to: bool }),
};

const MARGIN_DEFAULTS = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };

/** Settings in a plain-looking object whose properties read and write through `props`. */
function liveObject(ws: core.Worksheet, props: Record<string, Prop>): Bag {
  const o: Bag = {};
  for (const [k, p] of Object.entries(props)) {
    Object.defineProperty(o, k, {
      enumerable: true,
      configurable: true,
      get: () => (p.read ? p.read(ws) : p.fallback),
      set: (v) => p.write(ws, v),
    });
  }
  return o;
}

function marginsObject(ws: core.Worksheet): Bag {
  const props: Record<string, Prop> = {};
  for (const k of Object.keys(MARGIN_DEFAULTS) as (keyof typeof MARGIN_DEFAULTS)[]) props[k] = section("margins", k, { fallback: MARGIN_DEFAULTS[k] });
  return liveObject(ws, props);
}

/** Page ranges in exceljs's text form: areas joined with "&". */
const joinAreas = (a: string[] | undefined) => (a?.length ? a.join("&") : undefined);

export function pageSetupObject(ws: core.Worksheet): Bag {
  const props: Record<string, Prop> = { ...PAGE_SETUP };
  props.margins = {
    fallback: undefined,
    read: () => marginsObject(ws),
    write: (_w, v) => {
      ws.margins = undefined;
      if (v && typeof v === "object") for (const [k, x] of Object.entries(v)) if (k in MARGIN_DEFAULTS) edit(ws, "margins", { [k]: x as number });
    },
  };
  props.printArea = {
    read: () => joinAreas(ws.printArea),
    write: (_w, v) => {
      ws.printArea = v ? String(v).split("&").map((s) => s.trim()).filter(Boolean) : undefined;
    },
  };
  props.printTitlesRow = {
    read: () => ws.printTitles?.rows,
    write: (_w, v) => setTitles(ws, "rows", v),
  };
  props.printTitlesColumn = {
    read: () => ws.printTitles?.columns,
    write: (_w, v) => setTitles(ws, "columns", v),
  };
  return liveObject(ws, props);
}

function setTitles(ws: core.Worksheet, k: "rows" | "columns", v: unknown) {
  const t = { ...(ws.printTitles ?? {}) };
  if (v) t[k] = String(v);
  else delete t[k];
  ws.printTitles = t.rows || t.columns ? t : undefined;
}

/** `ws.pageSetup = {...}`: replaces everything about printing set so far, as assigning an object does in exceljs. */
export function assignPageSetup(ws: core.Worksheet, v: Bag | undefined | null, fromOptions = false) {
  ws.pageSetup = undefined;
  ws.printOptions = undefined;
  ws.margins = undefined;
  ws.printArea = undefined;
  ws.printTitles = undefined;
  if (!v) return;
  const live = pageSetupObject(ws);
  // as exceljs's addWorksheet works fitToPage out when a page count is given and no scale (assigning does not)
  const fit = v.fitToPage !== undefined ? v.fitToPage : fromOptions ? !!((v.fitToWidth || v.fitToHeight) && !v.scale) : undefined;
  for (const [k, x] of Object.entries({ ...v, fitToPage: fit })) if (k in live) live[k] = x;
}

const HF_KEYS = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"] as const;

export function headerFooterObject(ws: core.Worksheet): Bag {
  const props: Record<string, Prop> = {
    differentFirst: section("headerFooter", "differentFirst", { fallback: false, to: bool }),
    differentOddEven: section("headerFooter", "differentOddEven", { fallback: false, to: bool }),
    scaleWithDoc: section("headerFooter", "scaleWithDoc", { fallback: undefined, to: bool }),
    alignWithMargins: section("headerFooter", "alignWithMargins", { fallback: undefined, to: bool }),
  };
  for (const k of HF_KEYS) {
    props[k] = {
      read: () => ws.headerFooter?.[k] ?? null,
      write: (_w, v) => edit(ws, "headerFooter", { [k]: typeof v === "string" && v !== "" ? v : undefined }),
    };
  }
  return liveObject(ws, props);
}

export function assignHeaderFooter(ws: core.Worksheet, v: Bag | undefined | null) {
  ws.headerFooter = undefined;
  if (!v) return;
  const live = headerFooterObject(ws);
  for (const [k, x] of Object.entries(v)) if (k in live) live[k] = x;
}

// ---------------------------------------------------------------- worksheet.properties

export interface PropertiesLocal {
  defaultRowHeight: number;
  defaultColWidth?: number;
  dyDescent: number;
}

const maxLevel = (m: Map<number, { outlineLevel?: number }>) => {
  let n = 0;
  for (const r of m.values()) n = Math.max(n, r.outlineLevel ?? 0);
  return n;
};

export function propertiesObject(
  ws: core.Worksheet,
  local: PropertiesLocal,
  toColor: (c: Color | undefined) => core.Color | undefined,
  fromColor: (c: core.Color | undefined) => unknown,
): Bag {
  const props: Record<string, Prop> = {
    tabColor: { read: () => fromColor(ws.tabColor), write: (_w, v) => void (ws.tabColor = toColor(v as never)) },
    outlineProperties: {
      read: () => (ws.outlineSummary ? { summaryBelow: ws.outlineSummary.below ?? true, summaryRight: ws.outlineSummary.right ?? true } : undefined),
      write: (_w, v) => {
        const o = v as { summaryBelow?: boolean; summaryRight?: boolean } | undefined;
        ws.outlineSummary = o ? { below: o.summaryBelow, right: o.summaryRight } : undefined;
      },
    },
    // the depth of the sheet's outline, worked out from its rows and columns
    outlineLevelRow: { read: () => maxLevel(ws.rows), write: () => {} },
    outlineLevelCol: { read: () => maxLevel(ws.columns), write: () => {} },
    // exceljs keeps these in the model; here they are remembered but not written to the file
    defaultRowHeight: { read: () => local.defaultRowHeight, write: (_w, v) => void (local.defaultRowHeight = v as number) },
    defaultColWidth: { read: () => local.defaultColWidth, write: (_w, v) => void (local.defaultColWidth = v as number | undefined) },
    dyDescent: { read: () => local.dyDescent, write: (_w, v) => void (local.dyDescent = v as number) },
  };
  return liveObject(ws, props);
}

export function assignProperties(ws: core.Worksheet, v: Bag | undefined | null, p: Bag) {
  ws.tabColor = undefined;
  ws.outlineSummary = undefined;
  if (!v) return;
  for (const [k, x] of Object.entries(v)) if (k in p) p[k] = x;
}

// ---------------------------------------------------------------- worksheet.sheetProtection

/**
 * exceljs's sheetProtection flags mean "allowed" (true → the file gets "0"), the file's mean
 * "prevented"; the cell-selection and object flags run the other way round.
 */
const ACTIONS = ["formatCells", "formatColumns", "formatRows", "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows", "sort", "autoFilter", "pivotTables"] as const;

export function toSheetProtection(m: Bag | null | undefined): SheetProtection | undefined {
  if (!m) return undefined;
  const p: SheetProtection = {};
  if (m.sheet) p.sheet = true;
  for (const k of ACTIONS) if (m[k] === true) p[k] = false;
  for (const k of ["selectLockedCells", "selectUnlockedCells", "objects", "scenarios"] as const) if (m[k] === false) p[k] = true;
  for (const k of ["algorithmName", "hashValue", "saltValue", "spinCount"] as const) if (m[k] !== undefined) (p as Bag)[k] = m[k];
  return p;
}

export function fromSheetProtection(p: SheetProtection | undefined): Bag | null {
  if (!p) return null;
  const m: Bag = {};
  if (p.sheet) m.sheet = true;
  for (const k of ["objects", "scenarios", "selectLockedCells", "selectUnlockedCells"] as const) if (p[k]) m[k] = false;
  for (const k of ACTIONS) if (p[k] === false) m[k] = true;
  for (const k of ["algorithmName", "hashValue", "saltValue", "spinCount"] as const) if (p[k] !== undefined) m[k] = p[k];
  return m;
}

export type { HeaderFooter, PageSetup };
