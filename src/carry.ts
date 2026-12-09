// Lossless round trip: parts of a file we do not model (charts, pictures, tables, Excel 2010
// conditional formatting extensions, page setup, pivot tables, the theme, …) are kept as read and written back.
//
// Reading records, per workbook and per sheet, the XML elements we do not understand and the
// relationships they point at. Writing puts those elements back in schema order, gives their
// relationships new ids, and copies the parts they point at (and everything those parts point at)
// into the new package.
import { kid, kids, parseXml, type XmlElement } from "./xml.js";
import type { Workbook, Worksheet } from "./workbook.js";

export const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const dec = new TextDecoder();

export interface Rel {
  type: string;
  /** Package path for internal parts; the raw target (a URL) for external ones. */
  target: string;
  external: boolean;
}

export const relType = (t: string) => t.slice(t.lastIndexOf("/") + 1);

/** Resolve a relationship target against the folder of the part that owns it. */
export function resolve(base: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/").slice(0, -1);
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop();
    else if (seg !== "." && seg !== "") parts.push(seg);
  }
  return parts.join("/");
}

/** Target of `to` as written in the .rels of `from`. */
export function relative(from: string, to: string): string {
  const a = from.split("/").slice(0, -1);
  const b = to.split("/");
  let i = 0;
  while (i < a.length && i < b.length - 1 && a[i] === b[i]) i++;
  return [...Array(a.length - i).fill(".."), ...b.slice(i)].join("/");
}

export const relsPath = (part: string) => {
  const i = part.lastIndexOf("/");
  return `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
};

export function relsFor(files: Map<string, Uint8Array>, part: string): Map<string, Rel> {
  const out = new Map<string, Rel>();
  const data = files.get(relsPath(part));
  if (!data) return out;
  for (const r of kids(parseXml(dec.decode(data)), "Relationship")) {
    const external = r.attrs.TargetMode === "External";
    out.set(r.attrs.Id, { type: r.attrs.Type, target: external ? r.attrs.Target : resolve(part, r.attrs.Target), external });
  }
  return out;
}

// ---------- XML out ----------

const escT = (s: string) => s.replace(/[&<>]/g, (c) => (c === "&" ? "&amp;" : c === "<" ? "&lt;" : "&gt;"));
export const escA = (s: string) =>
  escT(s).replace(/["\n\r\t]/g, (c) => (c === '"' ? "&quot;" : `&#${c.charCodeAt(0)};`));

/**
 * Write a parsed element back as XML. Attributes in the relationships namespace (r:id, r:embed, …)
 * go through `mapId`, so carried elements can point at renumbered relationships.
 */
export function serialize(el: XmlElement, ns: Map<string, string>, mapId?: (id: string) => string): string {
  let scope = ns;
  for (const k in el.attrs) {
    if (k.startsWith("xmlns:")) {
      if (scope === ns) scope = new Map(ns);
      scope.set(k.slice(6), el.attrs[k]);
    }
  }
  let s = `<${el.qname}`;
  for (const k in el.attrs) {
    let v = el.attrs[k];
    const i = k.indexOf(":");
    if (mapId && i > 0 && !k.startsWith("xmlns:") && scope.get(k.slice(0, i)) === NS_R) v = mapId(v);
    s += ` ${k}="${escA(v)}"`;
  }
  if (!el.children.length) return s + "/>";
  s += ">";
  for (const c of el.children) s += typeof c === "string" ? escT(c) : serialize(c, scope, mapId);
  return s + `</${el.qname}>`;
}

/** Namespace prefixes declared on a root element. */
export function nsOf(root: XmlElement): Map<string, string> {
  const m = new Map<string, string>();
  for (const k in root.attrs) if (k.startsWith("xmlns:")) m.set(k.slice(6), root.attrs[k]);
  return m;
}

/**
 * Root attributes to copy onto the element we write: prefixed namespace declarations (carried
 * elements may use them) and mc:Ignorable (the source may mark extension attributes as ignorable).
 * Our own default namespace and r: are written separately.
 */
export function rootAttrs(root: XmlElement, skip: string[] = ["r"]): string {
  let s = "";
  for (const k in root.attrs) {
    if (k.startsWith("xmlns:") && !skip.includes(k.slice(6))) s += ` ${k}="${escA(root.attrs[k])}"`;
  }
  for (const k in root.attrs) {
    if (k.endsWith(":Ignorable") && root.attrs[`xmlns:${k.slice(0, -10)}`]) s += ` ${k}="${escA(root.attrs[k])}"`;
  }
  return s;
}

// ---------- what we keep ----------

/** A package as read: its files and content types. */
export interface Pkg {
  files: Map<string, Uint8Array>;
  defaults: Map<string, string>;
  overrides: Map<string, string>;
}

export function readPkg(files: Map<string, Uint8Array>): Pkg {
  const pkg: Pkg = { files, defaults: new Map(), overrides: new Map() };
  const ct = files.get("[Content_Types].xml");
  if (ct) {
    const doc = parseXml(dec.decode(ct));
    for (const d of kids(doc, "Default")) pkg.defaults.set(d.attrs.Extension.toLowerCase(), d.attrs.ContentType);
    for (const o of kids(doc, "Override")) pkg.overrides.set(o.attrs.PartName.replace(/^\//, ""), o.attrs.ContentType);
  }
  return pkg;
}

const extOf = (p: string) => (p.includes(".") ? p.slice(p.lastIndexOf(".") + 1).toLowerCase() : "");

export function contentType(pkg: Pkg, part: string): string | undefined {
  return pkg.overrides.get(part) ?? pkg.defaults.get(extOf(part));
}

/** An element we do not model, with the schema slot it belongs after. */
export interface Carried {
  slot: number;
  el: XmlElement;
}

export interface SheetSource {
  pkg: Pkg;
  rels: Map<string, Rel>;
  root: XmlElement;
  ns: Map<string, string>;
  carried: Carried[];
  /** The first <sheetView>, whose settings (zoom, gridlines, …) we keep around our frozen pane. */
  view?: XmlElement;
  /** The source had notes; its VML drawing then holds note boxes that we write afresh. */
  hadNotes: boolean;
  /** A chartsheet: written back as it was. */
  chartsheet?: string;
}

export interface BookSource {
  pkg: Pkg;
  wbPath: string;
  wbRels: Map<string, Rel>;
  root: XmlElement;
  ns: Map<string, string>;
  carried: Carried[];
  workbookPr?: XmlElement;
  rootRels: Map<string, Rel>;
  styles?: { root: XmlElement; parts: Carried[] };
}

export const bookSources = new WeakMap<Workbook, BookSource>();
export const sheetSources = new WeakMap<Worksheet, SheetSource>();

// CT_Worksheet child order (ECMA-376 Part 1, 18.3.1.99).
export const SHEET_ORDER = [
  "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr", "sheetProtection",
  "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews", "mergeCells",
  "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup",
  "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
  "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts",
  "extLst",
];
const SHEET_MODELLED = new Set(["sheetPr", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "sheetProtection", "dimension", "sheetViews", "cols", "sheetData", "autoFilter", "mergeCells", "conditionalFormatting", "dataValidations", "hyperlinks", "tableParts", "drawing"]);

// CT_Workbook child order (18.2.27).
export const BOOK_ORDER = [
  "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups",
  "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
  "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
];
const BOOK_MODELLED = new Set(["workbookPr", "sheets", "definedNames"]);

// CT_Stylesheet child order (18.8.39). We write the first eight; the rest are kept.
export const STYLE_ORDER = [
  "numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst",
];

/** Excel 2010 data validations in <extLst>; we read them into ws.validations and write them in the body. */
const EXT_VALIDATIONS = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";

/** Sort a root's children into modelled (skipped) and carried, each carried one tagged with its slot. */
function carry(root: XmlElement, order: string[], modelled: Set<string>, keep: (el: XmlElement) => XmlElement | undefined = (e) => e): Carried[] {
  const out: Carried[] = [];
  let slot = 0;
  for (const el of kids(root)) {
    const i = order.indexOf(el.name);
    // Unknown elements (mc:AlternateContent and the like) stay right after whatever preceded them.
    if (i >= 0) slot = i;
    if (i >= 0 && modelled.has(el.name)) continue;
    const k = keep(el);
    if (k) out.push({ slot, el: k });
  }
  return out;
}

export function captureSheet(ws: Worksheet, pkg: Pkg, doc: XmlElement, rels: Map<string, Rel>) {
  const carried = carry(doc, SHEET_ORDER, SHEET_MODELLED, (el) => {
    if (el.name !== "extLst") return el;
    const rest = el.children.filter((c) => typeof c === "string" || !(c.name === "ext" && c.attrs.uri === EXT_VALIDATIONS));
    return kids({ ...el, children: rest }).length ? { ...el, children: rest } : undefined;
  });
  const views = kid(doc, "sheetViews");
  const all = views ? kids(views, "sheetView") : [];
  const hadNotes = [...rels.values()].some((r) => relType(r.type) === "comments");
  sheetSources.set(ws, { pkg, rels, root: doc, ns: nsOf(doc), carried, view: all[0], hadNotes });
}

export function captureChartsheet(ws: Worksheet, pkg: Pkg, path: string) {
  sheetSources.set(ws, { pkg, rels: new Map(), root: { name: "", qname: "", attrs: {}, children: [] }, ns: new Map(), carried: [], hadNotes: false, chartsheet: path });
}

export function captureBook(wb: Workbook, pkg: Pkg, wbPath: string, doc: XmlElement, wbRels: Map<string, Rel>, rootRels: Map<string, Rel>, stylesPath?: string) {
  const src: BookSource = {
    pkg, wbPath, wbRels, root: doc, ns: nsOf(doc), rootRels,
    carried: carry(doc, BOOK_ORDER, BOOK_MODELLED),
    workbookPr: kid(doc, "workbookPr"),
  };
  if (stylesPath && pkg.files.has(stylesPath)) {
    const st = parseXml(dec.decode(pkg.files.get(stylesPath)!));
    src.styles = { root: st, parts: carry(st, STYLE_ORDER, new Set(STYLE_ORDER.slice(0, 8))) };
  }
  bookSources.set(wb, src);
}

/** Carried elements, with relationship ids renumbered, grouped by slot. */
export function carriedXml(c: Carried[], ns: Map<string, string>, mapId?: (id: string) => string): Map<number, string> {
  const out = new Map<number, string>();
  for (const { slot, el } of c) out.set(slot, (out.get(slot) ?? "") + serialize(el, ns, mapId));
  return out;
}

/**
 * Gives carried relationships fresh ids in a .rels file we are writing. Only relationships that
 * carried XML actually points at are kept.
 */
export class RelMap {
  readonly used: { id: string; rel: Rel }[] = [];
  private readonly byOld = new Map<string, string>();
  constructor(
    readonly pkg: Pkg,
    private readonly rels: Map<string, Rel>,
    private next: number,
  ) {}
  map = (old: string): string => {
    let id = this.byOld.get(old);
    if (id === undefined) {
      const rel = this.rels.get(old);
      if (!rel) return old; // dangling in the source too; leave it as it was
      id = `rId${this.next++}`;
      this.byOld.set(old, id);
      this.used.push({ id, rel });
    }
    return id;
  };
  /** Keep a relationship nothing in the XML points at (the theme, for example). */
  keep(old: string) {
    this.map(old);
  }
}

/** Copies parts from source packages into the package being written. */
export class PartCopier {
  /** Output path → bytes, and its content type. */
  readonly parts = new Map<string, { data: Uint8Array; type?: string; pkg: Pkg; src: string }>();
  private readonly done = new Map<Pkg, Map<string, string>>();
  private readonly enc = new TextEncoder();
  constructor(private readonly reserved: Set<string>) {}

  /** Copy a part and everything it links to; returns its new path, or undefined if it is missing. */
  copy(pkg: Pkg, src: string): string | undefined {
    let seen = this.done.get(pkg);
    if (!seen) this.done.set(pkg, (seen = new Map()));
    const have = seen.get(src);
    if (have !== undefined) return have;
    const data = pkg.files.get(src);
    if (!data) return undefined;
    let out = src;
    for (let n = 2; this.reserved.has(out.toLowerCase()) || this.parts.has(out); n++) {
      const dot = src.lastIndexOf(".");
      out = dot > src.lastIndexOf("/") ? `${src.slice(0, dot)}_${n}${src.slice(dot)}` : `${src}_${n}`;
    }
    seen.set(src, out);
    this.parts.set(out, { data, type: contentType(pkg, src), pkg, src });
    const rels = relsFor(pkg.files, src);
    if (rels.size) {
      const items: string[] = [];
      for (const [id, r] of rels) {
        if (r.external) {
          items.push(`<Relationship Id="${escA(id)}" Type="${escA(r.type)}" Target="${escA(r.target)}" TargetMode="External"/>`);
          continue;
        }
        const to = this.copy(pkg, r.target);
        // A missing target was broken in the source as well; point it where it pointed before.
        items.push(`<Relationship Id="${escA(id)}" Type="${escA(r.type)}" Target="${escA(relative(out, to ?? r.target))}"/>`);
      }
      const xml = HEAD + `<Relationships xmlns="${NS_PKG_REL}">${items.join("")}</Relationships>`;
      this.parts.set(relsPath(out), { data: this.enc.encode(xml), pkg, src: relsPath(src) });
    }
    return out;
  }

  /** Relationship entries for a .rels file we write ourselves, pointing at copied parts. */
  relsXml(owner: string, map: RelMap): string[] {
    return map.used.map(({ id, rel }) => {
      if (rel.external) return `<Relationship Id="${id}" Type="${escA(rel.type)}" Target="${escA(rel.target)}" TargetMode="External"/>`;
      const to = this.copy(map.pkg, rel.target);
      return `<Relationship Id="${id}" Type="${escA(rel.type)}" Target="${escA(relative(owner, to ?? rel.target))}"/>`;
    });
  }

  /** <Default>/<Override> entries for the copied parts, given the defaults already written. */
  contentTypes(defaults: Map<string, string>): string {
    let out = "";
    for (const [path, p] of this.parts) {
      if (path.endsWith(".rels") || !p.type) continue;
      const ext = extOf(path);
      if (defaults.get(ext) === p.type) continue;
      if (!defaults.has(ext) && p.pkg.defaults.get(ext) === p.type) {
        defaults.set(ext, p.type);
        out = `<Default Extension="${escA(ext)}" ContentType="${escA(p.type)}"/>` + out;
        continue;
      }
      out += `<Override PartName="/${escA(path)}" ContentType="${escA(p.type)}"/>`;
    }
    return out;
  }
}

