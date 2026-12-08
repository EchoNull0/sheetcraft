// AutoFilter (Data ▸ Filter in Excel): drop-down buttons on a header row that hide the rows not
// matching each column's criteria. The file stores the criteria and, separately, which rows are
// hidden (row.hidden); Excel does not re-apply the criteria when it opens a file, and neither do we.
import { decodeRange, encodeAddress, encodeRange, rangesOverlap, type Range } from "./address.js";
import { escapeAttr, kid, kids, type XmlElement } from "./xml.js";
import { serialize } from "./carry.js";

/** One date or time period a values filter lets through (2023, or March 2023, or 2023-03-05 14h, …). */
export interface DateGroup {
  year: number;
  month?: number;
  day?: number;
  hour?: number;
  minute?: number;
  second?: number;
  /** The level the group stands for. */
  grouping: "year" | "month" | "day" | "hour" | "minute" | "second";
}

export type CustomFilterOperator = "equal" | "lessThan" | "lessThanOrEqual" | "notEqual" | "greaterThanOrEqual" | "greaterThan";

/** A comparison; text values may use the wildcards * and ? (escape them with ~). */
export interface CustomFilter {
  /** Undefined means "equal". */
  operator?: CustomFilterOperator;
  val: string;
}

export type DynamicFilterType =
  | "null" | "aboveAverage" | "belowAverage" | "tomorrow" | "today" | "yesterday" | "nextWeek" | "thisWeek" | "lastWeek"
  | "nextMonth" | "thisMonth" | "lastMonth" | "nextQuarter" | "thisQuarter" | "lastQuarter" | "nextYear" | "thisYear"
  | "lastYear" | "yearToDate" | "Q1" | "Q2" | "Q3" | "Q4" | "M1" | "M2" | "M3" | "M4" | "M5" | "M6" | "M7" | "M8" | "M9"
  | "M10" | "M11" | "M12";

export type FilterCriteria =
  /** Show rows whose (formatted) text is one of `values`; `blank` also shows empty cells. */
  | { type: "values"; values: string[]; blank?: boolean; dateGroups?: DateGroup[]; calendarType?: string }
  /** Top or bottom N items or percent. `filterVal` is the cut-off Excel worked out; optional. */
  | { type: "top10"; bottom?: boolean; percent?: boolean; val: number; filterVal?: number }
  /** One or two comparisons, joined by OR unless `and`. */
  | { type: "custom"; and?: boolean; filters: CustomFilter[] }
  /** A filter Excel works out when it runs: above average, this month, … `val`/`maxVal` are its results then. */
  | { type: "dynamic"; dynamicType: DynamicFilterType; val?: number; maxVal?: number; valIso?: string; maxValIso?: string };

export interface FilterColumn {
  /** Column within the filter range, 0 = its first column. */
  colId: number;
  /** No drop-down button on this column. */
  hiddenButton?: boolean;
  /** false: the button is not shown (Excel uses this for merged header cells). */
  showButton?: boolean;
  /** Undefined: no criteria (colour and icon filters read from a file are kept as they are). */
  criteria?: FilterCriteria;
}

export interface AutoFilter {
  /** The header row and the rows under it, e.g. "A1:D20". */
  ref: string;
  /** Criteria and button settings, by column. Columns not listed have a button and no criteria. */
  columns?: FilterColumn[];
}

/** What we read but do not model: a column's colour or icon filter and extensions; the sort state. */
const columnSources = new WeakMap<FilterColumn, XmlElement>();
const filterSources = new WeakMap<AutoFilter, { ref: string; rest: XmlElement[] }>();

const bool = (v: string | undefined) => v === "1" || v === "true";
const num = (v: string | undefined) => (v === undefined || v === "" || isNaN(Number(v)) ? undefined : Number(v));
const GROUPS = ["year", "month", "day", "hour", "minute", "second"] as const;
const OPERATORS = new Set(["equal", "lessThan", "lessThanOrEqual", "notEqual", "greaterThanOrEqual", "greaterThan"]);
const DYNAMIC = new Set<string>([
  "null", "aboveAverage", "belowAverage", "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth",
  "thisMonth", "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear", "yearToDate",
  "Q1", "Q2", "Q3", "Q4", ...Array.from({ length: 12 }, (_, i) => `M${i + 1}`),
]);

// ---------- reading ----------

/** The <autoFilter> of a worksheet, or undefined. */
export function readAutoFilter(doc: XmlElement): AutoFilter | undefined {
  const el = kid(doc, "autoFilter");
  if (!el?.attrs.ref) return undefined;
  let ref: string;
  try {
    ref = encodeRange(decodeRange(el.attrs.ref.replace(/\$/g, "")));
  } catch {
    return undefined;
  }
  const af: AutoFilter = { ref };
  const columns: FilterColumn[] = [];
  for (const fc of kids(el, "filterColumn")) {
    const colId = Number(fc.attrs.colId);
    if (!Number.isInteger(colId) || colId < 0) continue;
    const col: FilterColumn = { colId };
    if (bool(fc.attrs.hiddenButton)) col.hiddenButton = true;
    if (fc.attrs.showButton !== undefined && !bool(fc.attrs.showButton)) col.showButton = false;
    const criteria = readCriteria(fc);
    if (criteria) col.criteria = criteria;
    // Anything else (colorFilter, iconFilter, extLst, unknown attributes) rides along with the column.
    const rest = kids(fc).filter((e) => !criteria || !["filters", "top10", "customFilters", "dynamicFilter"].includes(e.name));
    const attrs: Record<string, string> = {};
    for (const k in fc.attrs) if (!["colId", "hiddenButton", "showButton"].includes(k)) attrs[k] = fc.attrs[k];
    if (rest.length || Object.keys(attrs).length) columnSources.set(col, { ...fc, attrs, children: rest });
    columns.push(col);
  }
  if (columns.length) af.columns = columns;
  const rest = kids(el).filter((e) => e.name !== "filterColumn");
  if (rest.length) filterSources.set(af, { ref, rest });
  return af;
}

function readCriteria(fc: XmlElement): FilterCriteria | undefined {
  const f = kid(fc, "filters");
  if (f) {
    const c: FilterCriteria = { type: "values", values: kids(f, "filter").map((e) => e.attrs.val ?? "") };
    if (bool(f.attrs.blank)) c.blank = true;
    if (f.attrs.calendarType !== undefined) c.calendarType = f.attrs.calendarType;
    const groups: DateGroup[] = [];
    for (const g of kids(f, "dateGroupItem")) {
      const grouping = g.attrs.dateTimeGrouping as DateGroup["grouping"];
      const year = num(g.attrs.year);
      if (!GROUPS.includes(grouping) || year === undefined) continue;
      const d: DateGroup = { year, grouping };
      for (const k of GROUPS.slice(1)) {
        const v = num(g.attrs[k]);
        if (v !== undefined) d[k] = v;
      }
      groups.push(d);
    }
    if (groups.length) c.dateGroups = groups;
    return c;
  }
  const t = kid(fc, "top10");
  if (t) {
    const val = num(t.attrs.val);
    if (val === undefined) return undefined;
    const c: FilterCriteria = { type: "top10", val };
    if (t.attrs.top !== undefined && !bool(t.attrs.top)) c.bottom = true;
    if (bool(t.attrs.percent)) c.percent = true;
    const fv = num(t.attrs.filterVal);
    if (fv !== undefined) c.filterVal = fv;
    return c;
  }
  const cf = kid(fc, "customFilters");
  if (cf) {
    const c: FilterCriteria = { type: "custom", filters: [] };
    if (bool(cf.attrs.and)) c.and = true;
    for (const e of kids(cf, "customFilter")) {
      const x: CustomFilter = { val: e.attrs.val ?? "" };
      if (e.attrs.operator && e.attrs.operator !== "equal") x.operator = e.attrs.operator as CustomFilterOperator;
      c.filters.push(x);
    }
    return c;
  }
  const d = kid(fc, "dynamicFilter");
  if (d?.attrs.type) {
    const c: FilterCriteria = { type: "dynamic", dynamicType: d.attrs.type as DynamicFilterType };
    const v = num(d.attrs.val), m = num(d.attrs.maxVal);
    if (v !== undefined) c.val = v;
    if (m !== undefined) c.maxVal = m;
    if (d.attrs.valIso !== undefined) c.valIso = d.attrs.valIso;
    if (d.attrs.maxValIso !== undefined) c.maxValIso = d.attrs.maxValIso;
    return c;
  }
  return undefined;
}

// ---------- checking ----------

/** Throws if the filter cannot be written, or overlaps one of the sheet's tables. Returns its range. */
export function checkAutoFilter(sheet: string, af: AutoFilter, tables: { name: string; ref: string }[] = []): Range {
  let r: Range;
  try {
    r = decodeRange(af.ref);
  } catch {
    throw new Error(`${sheet}: bad autoFilter range "${af.ref}"`);
  }
  for (const t of tables) if (rangesOverlap(r, decodeRange(t.ref))) throw new Error(`${sheet}: autoFilter ${af.ref} overlaps table ${t.name}`);
  const width = r.right - r.left + 1;
  const seen = new Set<number>();
  for (const c of af.columns ?? []) {
    const where = `${sheet}: autoFilter column ${c.colId}`;
    if (!Number.isInteger(c.colId) || c.colId < 0 || c.colId >= width) throw new Error(`${where}: outside ${af.ref}`);
    if (seen.has(c.colId)) throw new Error(`${where}: listed twice`);
    seen.add(c.colId);
    const k = c.criteria;
    if (!k) continue;
    if (k.type === "values") {
      if (!Array.isArray(k.values) || k.values.some((v) => typeof v !== "string")) throw new Error(`${where}: values must be strings`);
      if (!k.values.length && !k.blank && !k.dateGroups?.length) throw new Error(`${where}: a values filter needs values, blank or dateGroups`);
      for (const g of k.dateGroups ?? []) {
        const depth = GROUPS.indexOf(g.grouping);
        if (depth < 0) throw new Error(`${where}: bad date grouping "${g.grouping}"`);
        GROUPS.forEach((p, i) => {
          const v = p === "year" ? g.year : g[p];
          if (i <= depth && (v === undefined || !Number.isInteger(v))) throw new Error(`${where}: a ${g.grouping} group needs ${p}`);
        });
      }
    } else if (k.type === "top10") {
      if (!Number.isFinite(k.val) || k.val <= 0) throw new Error(`${where}: top10 val must be a positive number`);
      if (k.percent ? k.val > 100 : !Number.isInteger(k.val) || k.val > 500) throw new Error(`${where}: top10 val out of range`);
    } else if (k.type === "custom") {
      if (!Array.isArray(k.filters) || k.filters.length < 1 || k.filters.length > 2) throw new Error(`${where}: custom filters take one or two comparisons`);
      for (const f of k.filters) {
        if (f.operator !== undefined && !OPERATORS.has(f.operator)) throw new Error(`${where}: bad operator "${f.operator}"`);
        if (typeof f.val !== "string") throw new Error(`${where}: custom filter val must be a string`);
      }
    } else if (k.type === "dynamic") {
      if (!DYNAMIC.has(k.dynamicType)) throw new Error(`${where}: bad dynamic filter "${k.dynamicType}"`);
    } else throw new Error(`${where}: bad criteria type "${(k as { type: string }).type}"`);
  }
  return r;
}

// ---------- writing ----------

const numAttr = (v: number) => String(v);

/** The <autoFilter> element. Call checkAutoFilter first. */
export function autoFilterXml(af: AutoFilter, ns: Map<string, string>): string {
  const ref = encodeRange(decodeRange(af.ref));
  let inner = "";
  for (const c of [...(af.columns ?? [])].sort((a, b) => a.colId - b.colId)) {
    const src = columnSources.get(c);
    let a = ` colId="${c.colId}"`;
    if (c.hiddenButton) a += ` hiddenButton="1"`;
    if (c.showButton === false) a += ` showButton="0"`;
    if (src) for (const k in src.attrs) a += ` ${k}="${escapeAttr(src.attrs[k])}"`;
    let body = c.criteria ? criteriaXml(c.criteria) : "";
    // A kept colour or icon filter only stands when no criteria were given (one kind per column).
    for (const e of src?.children ?? []) {
      if (typeof e === "string") continue;
      if (c.criteria && (e.name === "colorFilter" || e.name === "iconFilter")) continue;
      body += serialize(e, ns);
    }
    inner += body ? `<filterColumn${a}>${body}</filterColumn>` : `<filterColumn${a}/>`;
  }
  // The sort state refers to cells; kept while the range is the one read.
  const kept = filterSources.get(af);
  if (kept && kept.ref === ref) inner += kept.rest.map((e) => serialize(e, ns)).join("");
  return inner ? `<autoFilter ref="${ref}">${inner}</autoFilter>` : `<autoFilter ref="${ref}"/>`;
}

function criteriaXml(k: FilterCriteria): string {
  switch (k.type) {
    case "values": {
      let a = k.blank ? ` blank="1"` : "";
      if (k.calendarType !== undefined) a += ` calendarType="${escapeAttr(k.calendarType)}"`;
      let s = k.values.map((v) => `<filter val="${escapeAttr(v)}"/>`).join("");
      for (const g of k.dateGroups ?? []) {
        let ga = "";
        for (const p of GROUPS) {
          const v = p === "year" ? g.year : g[p];
          if (v !== undefined) ga += ` ${p}="${v}"`;
        }
        s += `<dateGroupItem${ga} dateTimeGrouping="${g.grouping}"/>`;
      }
      return s ? `<filters${a}>${s}</filters>` : `<filters${a}/>`;
    }
    case "top10": {
      let a = "";
      if (k.bottom) a += ` top="0"`;
      if (k.percent) a += ` percent="1"`;
      a += ` val="${numAttr(k.val)}"`;
      if (k.filterVal !== undefined) a += ` filterVal="${numAttr(k.filterVal)}"`;
      return `<top10${a}/>`;
    }
    case "custom": {
      const s = k.filters
        .map((f) => `<customFilter${f.operator && f.operator !== "equal" ? ` operator="${f.operator}"` : ""} val="${escapeAttr(f.val)}"/>`)
        .join("");
      return `<customFilters${k.and ? ` and="1"` : ""}>${s}</customFilters>`;
    }
    case "dynamic": {
      let a = ` type="${k.dynamicType}"`;
      if (k.val !== undefined) a += ` val="${numAttr(k.val)}"`;
      if (k.valIso !== undefined) a += ` valIso="${escapeAttr(k.valIso)}"`;
      if (k.maxVal !== undefined) a += ` maxVal="${numAttr(k.maxVal)}"`;
      if (k.maxValIso !== undefined) a += ` maxValIso="${escapeAttr(k.maxValIso)}"`;
      return `<dynamicFilter${a}/>`;
    }
  }
}

/** The hidden name Excel keeps for a sheet's filter range: 'Sheet 1'!$A$1:$D$20. */
export function filterDatabaseRef(sheet: string, af: AutoFilter): string {
  const r = decodeRange(af.ref);
  const abs = (row: number, col: number) => encodeAddress(row, col).replace(/^([A-Z]+)(\d+)$/, "$$$1$$$2");
  const q = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
  return `${q}!${abs(r.top, r.left)}:${abs(r.bottom, r.right)}`;
}

export const FILTER_DATABASE = "_xlnm._FilterDatabase";
