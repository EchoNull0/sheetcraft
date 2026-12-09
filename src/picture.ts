// Pictures placed on a sheet (Insert ▸ Pictures). They live in the sheet's drawing part
// (xl/drawings/drawingN.xml), each in an anchor that ties it to cells, with the image bytes in
// xl/media. The same drawing holds charts, shapes and text boxes: those are kept as read and
// written back around the pictures.
import { kid, kids, parseXml, type XmlElement } from "./xml.js";
import { escA, nsOf, relType, relsFor, rootAttrs, serialize, RelMap, type Pkg, type Rel } from "./carry.js";
import { crc32 } from "./zip.js";
import type { Worksheet } from "./workbook.js";
import { lineMax, type RowShift } from "./formula.js";

/** EMU (English Metric Units) per pixel at 96 DPI; drawing positions and sizes are in EMU. */
export const EMU_PER_PIXEL = 9525;

const XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const dec = new TextDecoder();

/** A corner of a picture: the cell it falls in (1-based, as everywhere) and how far into that cell, in EMU. */
export interface PicturePoint {
  row: number;
  col: number;
  rowOffset?: number;
  colOffset?: number;
}

/**
 * Where a picture sits.
 * - twoCell: between two corners. `editAs` says what happens when rows and columns change size:
 *   "twoCell" moves and stretches it, "oneCell" (Excel's default for inserted pictures) only moves it,
 *   "absolute" does neither.
 * - oneCell: top-left corner in a cell, size in EMU; it moves with the cell but keeps its size.
 * - absolute: position and size in EMU from the sheet's top-left corner.
 */
export type PictureAnchor =
  | { type: "twoCell"; from: PicturePoint; to: PicturePoint; editAs?: "twoCell" | "oneCell" | "absolute" }
  | { type: "oneCell"; from: PicturePoint; width: number; height: number }
  | { type: "absolute"; x: number; y: number; width: number; height: number };

export interface Picture {
  /** The image file's bytes. */
  data: Uint8Array;
  /** Image format as a file extension: "png", "jpeg", "gif", "bmp", "tiff", "emf", "wmf", "svg", "webp". */
  type: string;
  anchor: PictureAnchor;
  /** Name shown in Excel's Selection pane; "Picture N" when not given. */
  name?: string;
  /** Alt text. */
  description?: string;
}

export interface AddPictureOptions {
  /** Format; found from the bytes for PNG, JPEG, GIF and BMP. */
  type?: string;
  /** Size in pixels for a picture placed at one cell; defaults to the image's own size. */
  width?: number;
  height?: number;
  name?: string;
  description?: string;
}

const CONTENT_TYPES: Record<string, string> = {
  png: "image/png", jpeg: "image/jpeg", jpg: "image/jpeg", gif: "image/gif", bmp: "image/bmp", tiff: "image/tiff", tif: "image/tiff",
  emf: "image/x-emf", wmf: "image/x-wmf", svg: "image/svg+xml", webp: "image/webp", ico: "image/x-icon",
};

/** The format of PNG, JPEG, GIF and BMP bytes, or undefined. */
export function sniffType(d: Uint8Array): string | undefined {
  if (d.length >= 8 && d[0] === 0x89 && d[1] === 0x50 && d[2] === 0x4e && d[3] === 0x47) return "png";
  if (d.length >= 3 && d[0] === 0xff && d[1] === 0xd8 && d[2] === 0xff) return "jpeg";
  if (d.length >= 6 && d[0] === 0x47 && d[1] === 0x49 && d[2] === 0x46 && d[3] === 0x38) return "gif";
  if (d.length >= 26 && d[0] === 0x42 && d[1] === 0x4d) return "bmp";
  return undefined;
}

/** Width and height in pixels of PNG, JPEG, GIF and BMP bytes, or undefined. */
export function imageSize(d: Uint8Array): { width: number; height: number } | undefined {
  const v = new DataView(d.buffer, d.byteOffset, d.byteLength);
  switch (sniffType(d)) {
    case "png":
      return d.length >= 24 ? { width: v.getUint32(16), height: v.getUint32(20) } : undefined;
    case "gif":
      return d.length >= 10 ? { width: v.getUint16(6, true), height: v.getUint16(8, true) } : undefined;
    case "bmp": {
      const header = v.getUint32(14, true);
      if (header === 12) return { width: v.getUint16(18, true), height: v.getUint16(20, true) };
      return { width: Math.abs(v.getInt32(18, true)), height: Math.abs(v.getInt32(22, true)) };
    }
    case "jpeg": {
      // Walk the segments to the frame header (SOF0-15, but not DHT/JPG/DAC).
      let i = 2;
      while (i + 9 < d.length) {
        if (d[i] !== 0xff) return undefined;
        const m = d[i + 1];
        if (m === 0xff) {
          i++;
          continue;
        }
        if (m === 0xd8 || m === 0x01 || (m >= 0xd0 && m <= 0xd7)) {
          i += 2;
          continue;
        }
        if (m >= 0xc0 && m <= 0xcf && m !== 0xc4 && m !== 0xc8 && m !== 0xcc) return { width: v.getUint16(i + 7), height: v.getUint16(i + 5) };
        i += 2 + v.getUint16(i + 2);
      }
      return undefined;
    }
  }
  return undefined;
}

/**
 * Build a picture for ws.addImage: at one cell ("B2", natural size or the given pixels) or over a
 * range ("B2:E10", stretched to fill it and moving with its top-left cell, as Excel inserts them).
 */
export function buildPicture(data: Uint8Array, at: string, o: AddPictureOptions, decode: (ref: string) => { top: number; left: number; bottom: number; right: number }): Picture {
  if (!(data instanceof Uint8Array) || !data.length) throw new TypeError("addImage needs the image bytes as a Uint8Array");
  const type = (o.type ?? sniffType(data))?.toLowerCase();
  if (!type) throw new Error("unknown image format; pass { type }");
  if (!CONTENT_TYPES[type]) throw new Error(`unsupported image type "${type}"`);
  const r = decode(at);
  let anchor: PictureAnchor;
  if (at.includes(":")) {
    anchor = { type: "twoCell", from: { row: r.top, col: r.left }, to: { row: r.bottom + 1, col: r.right + 1 }, editAs: "oneCell" };
  } else {
    const size = imageSize(data);
    const w = o.width ?? size?.width, h = o.height ?? size?.height;
    if (w === undefined || h === undefined) throw new Error(`cannot tell the size of this ${type} image; pass { width, height }`);
    anchor = { type: "oneCell", from: { row: r.top, col: r.left }, width: Math.round(w * EMU_PER_PIXEL), height: Math.round(h * EMU_PER_PIXEL) };
  }
  const p: Picture = { data, type, anchor };
  if (o.name !== undefined) p.name = o.name;
  if (o.description !== undefined) p.description = o.description;
  return p;
}

// ---------- reading ----------

/** A drawing element we do not model (chart, shape, …), after `before` pictures. */
interface KeptAnchor {
  before: number;
  el: XmlElement;
}

export interface DrawingSource {
  pkg: Pkg;
  rels: Map<string, Rel>;
  root: XmlElement;
  ns: Map<string, string>;
  kept: KeptAnchor[];
}

interface PictureSource {
  drawing: DrawingSource;
  data: Uint8Array;
  anchor: XmlElement;
  pic: XmlElement;
  embed: string;
  contentType?: string;
}

export const drawingSources = new WeakMap<Worksheet, DrawingSource>();
const pictureSources = new WeakMap<Picture, PictureSource>();

const ANCHORS = new Set(["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"]);
const int = (el: XmlElement | undefined, name: string) => {
  const c = el && kid(el, name);
  const n = c ? Number(c.children.join("").trim()) : 0;
  return Number.isFinite(n) ? Math.round(n) : 0;
};
const emu = (v: string | undefined) => {
  const n = Number(v);
  return Number.isFinite(n) ? Math.round(n) : 0;
};

function readPoint(el: XmlElement): PicturePoint {
  const p: PicturePoint = { row: int(el, "row") + 1, col: int(el, "col") + 1 };
  const ro = int(el, "rowOff"), co = int(el, "colOff");
  if (ro) p.rowOffset = ro;
  if (co) p.colOffset = co;
  return p;
}

function readAnchor(a: XmlElement): PictureAnchor | undefined {
  const from = kid(a, "from"), to = kid(a, "to"), ext = kid(a, "ext"), pos = kid(a, "pos");
  if (a.name === "twoCellAnchor" && from && to) {
    const out: PictureAnchor = { type: "twoCell", from: readPoint(from), to: readPoint(to) };
    const e = a.attrs.editAs;
    if (e === "oneCell" || e === "absolute") out.editAs = e;
    return out;
  }
  if (a.name === "oneCellAnchor" && from && ext) return { type: "oneCell", from: readPoint(from), width: emu(ext.attrs.cx), height: emu(ext.attrs.cy) };
  if (a.name === "absoluteAnchor" && pos && ext) return { type: "absolute", x: emu(pos.attrs.x), y: emu(pos.attrs.y), width: emu(ext.attrs.cx), height: emu(ext.attrs.cy) };
  return undefined;
}

const ext = (p: string) => p.slice(p.lastIndexOf(".") + 1).toLowerCase();
const rAttr = (el: XmlElement, local: string, ns: Map<string, string>) => {
  for (const k in el.attrs) {
    const i = k.indexOf(":");
    if (i > 0 && k.slice(i + 1) === local && ns.get(k.slice(0, i)) === NS_R) return el.attrs[k];
  }
  return undefined;
};

/** Namespaces in scope at an element: the root's plus what it and its ancestors declare. */
function scoped(ns: Map<string, string>, el: XmlElement): Map<string, string> {
  let out = ns;
  for (const k in el.attrs)
    if (k.startsWith("xmlns:")) {
      if (out === ns) out = new Map(ns);
      out.set(k.slice(6), el.attrs[k]);
    }
  return out;
}

/**
 * The pictures of a sheet's drawing. `whole`: the package is all there, so the drawing's other
 * contents are remembered and written back.
 */
export function readPictures(
  ws: Worksheet, doc: XmlElement, sheetRels: Map<string, Rel>, pkg: Pkg, file: (path: string) => Uint8Array | undefined, whole: boolean,
): Picture[] {
  const d = kid(doc, "drawing");
  const id = d && rAttr(d, "id", scoped(nsOf(doc), d));
  const rel = id !== undefined ? sheetRels.get(id) : undefined;
  const bytes = rel && !rel.external && relType(rel.type) === "drawing" ? file(rel.target) : undefined;
  if (!rel || !bytes) return [];
  const root = parseXml(dec.decode(bytes));
  const rels = relsFor(pkg.files, rel.target);
  const ns = nsOf(root);
  const src: DrawingSource = { pkg, rels, root, ns, kept: [] };
  const out: Picture[] = [];
  for (const a of kids(root)) {
    const pic = ANCHORS.has(a.name) ? kid(a, "pic") : undefined;
    const blip = pic && kid(kid(pic, "blipFill") ?? pic, "blip");
    const embed = blip && rAttr(blip, "embed", scoped(scoped(scoped(ns, a), pic!), blip));
    const target = embed !== undefined ? rels.get(embed) : undefined;
    const data = target && !target.external ? file(target.target) : undefined;
    const anchor = data && readAnchor(a);
    if (!anchor) {
      src.kept.push({ before: out.length, el: a });
      continue;
    }
    const p: Picture = { data: data!, type: ext(target!.target), anchor };
    const nv = kid(kid(pic!, "nvPicPr") ?? pic!, "cNvPr");
    if (nv?.attrs.name !== undefined) p.name = nv.attrs.name;
    if (nv?.attrs.descr !== undefined) p.description = nv.attrs.descr;
    const ct = pkg.overrides.get(target!.target) ?? pkg.defaults.get(p.type);
    pictureSources.set(p, { drawing: src, data: data!, anchor: a, pic: pic!, embed: embed!, contentType: ct });
    out.push(p);
  }
  if (whole) drawingSources.set(ws, src);
  return out;
}

/** Drawing parts a sheet links to; the streaming reader loads these. */
export function drawingPaths(rels: Map<string, Rel>): string[] {
  return [...rels.values()].filter((r) => !r.external && relType(r.type) === "drawing").map((r) => r.target);
}

// ---------- writing ----------

/** Image parts of the package being written; equal images share one part. */
export class MediaPool {
  /** Path → bytes. */
  readonly parts = new Map<string, Uint8Array>();
  /** Extension → content type. */
  readonly types = new Map<string, string>();
  private readonly byData = new Map<Uint8Array, string>();
  private readonly byHash = new Map<string, string[]>();

  path(p: Picture, where: string): string {
    const known = this.byData.get(p.data);
    if (known) return known;
    if (!(p.data instanceof Uint8Array) || !p.data.length) throw new Error(`${where}: picture data must be a non-empty Uint8Array`);
    const type = typeof p.type === "string" ? p.type.toLowerCase() : "";
    const ct = CONTENT_TYPES[type] ?? pictureSources.get(p)?.contentType;
    if (!ct || !/^[a-z0-9]+$/.test(type)) throw new Error(`${where}: unsupported picture type "${p.type}"`);
    const have = this.types.get(type);
    if (have !== undefined && have !== ct) throw new Error(`${where}: picture type "${type}" has two content types`);
    this.types.set(type, ct);
    const h = `${type}:${p.data.length}:${crc32(p.data)}`;
    const same = this.byHash.get(h)?.find((q) => equal(this.parts.get(q)!, p.data));
    let path = same;
    if (!path) {
      path = `xl/media/image${this.parts.size + 1}.${type}`;
      this.parts.set(path, p.data);
      this.byHash.set(h, [...(this.byHash.get(h) ?? []), path]);
    }
    this.byData.set(p.data, path);
    return path;
  }
}

const equal = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((x, i) => x === b[i]);

const MAX_EMU = 2 ** 31 - 1;
function checkEmu(n: unknown, what: string, min = 0): number {
  if (typeof n !== "number" || !Number.isInteger(n) || n < min || n > MAX_EMU) throw new Error(`bad ${what}: ${n}`);
  return n;
}

function pointXml(p: PicturePoint, tag: string, where: string): string {
  if (!p || typeof p !== "object") throw new Error(`${where}: anchor needs ${tag}`);
  const row = checkEmu(p.row, `${tag} row`, 1), col = checkEmu(p.col, `${tag} col`, 1);
  if (row > 1048576) throw new Error(`${where}: ${tag} row out of range: ${row}`);
  if (col > 16384) throw new Error(`${where}: ${tag} col out of range: ${col}`);
  const ro = checkEmu(p.rowOffset ?? 0, `${tag} rowOffset`), co = checkEmu(p.colOffset ?? 0, `${tag} colOffset`);
  return `<xdr:${tag}><xdr:col>${col - 1}</xdr:col><xdr:colOff>${co}</xdr:colOff><xdr:row>${row - 1}</xdr:row><xdr:rowOff>${ro}</xdr:rowOff></xdr:${tag}>`;
}

/** The anchor element's start and the size of the picture in EMU (for its xfrm), checked. */
function anchorXml(a: PictureAnchor, where: string): { open: string; close: string; size: [number, number] } {
  if (!a || typeof a !== "object") throw new Error(`${where}: picture needs an anchor`);
  if (a.type === "twoCell") {
    const from = pointXml(a.from, "from", where), to = pointXml(a.to, "to", where);
    const before = (x: number, xo: number, y: number, yo: number) => x < y || (x === y && xo < yo);
    if (!before(a.from.row, a.from.rowOffset ?? 0, a.to.row, a.to.rowOffset ?? 0) || !before(a.from.col, a.from.colOffset ?? 0, a.to.col, a.to.colOffset ?? 0))
      throw new Error(`${where}: anchor "to" must be below and right of "from"`);
    if (a.editAs !== undefined && !["twoCell", "oneCell", "absolute"].includes(a.editAs)) throw new Error(`${where}: bad editAs "${a.editAs}"`);
    const e = a.editAs && a.editAs !== "twoCell" ? ` editAs="${a.editAs}"` : "";
    return { open: `<xdr:twoCellAnchor${e}>${from}${to}`, close: `</xdr:twoCellAnchor>`, size: [0, 0] };
  }
  if (a.type === "oneCell") {
    const w = checkEmu(a.width, "picture width", 1), h = checkEmu(a.height, "picture height", 1);
    return { open: `<xdr:oneCellAnchor>${pointXml(a.from, "from", where)}<xdr:ext cx="${w}" cy="${h}"/>`, close: `</xdr:oneCellAnchor>`, size: [w, h] };
  }
  if (a.type === "absolute") {
    const x = checkEmu(a.x, "picture x"), y = checkEmu(a.y, "picture y");
    const w = checkEmu(a.width, "picture width", 1), h = checkEmu(a.height, "picture height", 1);
    return { open: `<xdr:absoluteAnchor><xdr:pos x="${x}" y="${y}"/><xdr:ext cx="${w}" cy="${h}"/>`, close: `</xdr:absoluteAnchor>`, size: [w, h] };
  }
  throw new Error(`${where}: bad anchor type "${(a as { type: unknown }).type}"`);
}

/** Highest shape id (cNvPr id) inside kept elements. */
function maxShapeId(el: XmlElement): number {
  let m = el.name === "cNvPr" ? Number(el.attrs.id) || 0 : 0;
  for (const c of kids(el)) m = Math.max(m, maxShapeId(c));
  return m;
}

/** A copy of `el` with the first descendant named `name` changed. */
function patch(el: XmlElement, name: string, f: (e: XmlElement) => XmlElement): XmlElement {
  let done = false;
  const walk = (e: XmlElement): XmlElement => {
    if (done) return e;
    if (e.name === name) {
      done = true;
      return f(e);
    }
    return { ...e, children: e.children.map((c) => (typeof c === "string" ? c : walk(c))) };
  };
  return walk(el);
}

export interface DrawingOut {
  xml: string;
  /** Our relationships (images), rId1…; kept ones follow in `kept`. */
  rels: string[];
  kept?: RelMap;
}

/**
 * The drawing part of a sheet: its pictures, and what the source drawing held besides them.
 * Undefined when there is nothing to draw.
 */
export function drawingXml(ws: Worksheet, pictures: readonly Picture[], media: MediaPool): DrawingOut | undefined {
  const src = drawingSources.get(ws);
  if (!pictures.length && !src?.kept.length) return undefined;
  const rels: string[] = [];
  const relOf = new Map<string, string>();
  const embedFor = (target: string) => {
    let id = relOf.get(target);
    if (!id) {
      id = `rId${rels.length + 1}`;
      relOf.set(target, id);
      rels.push(`<Relationship Id="${id}" Type="${REL}/image" Target="../media/${target.slice("xl/media/".length)}"/>`);
    }
    return id;
  };
  // Image relationships first, so kept ones can be numbered after them.
  const targets = pictures.map((p, i) => media.path(p, `${ws.name} picture ${i + 1}`));
  targets.forEach(embedFor);
  const kept = src ? new RelMap(src.pkg, src.rels, rels.length + 1) : undefined;
  let nextId = src ? Math.max(0, ...src.kept.map((k) => maxShapeId(k.el))) : 0;
  const ns = src?.ns ?? new Map<string, string>();
  const keptAt = (i: number) =>
    (src?.kept ?? [])
      .filter((k) => (i < pictures.length ? k.before === i : k.before >= i))
      .map((k) => serialize(k.el, ns, kept!.map))
      .join("");
  let body = "";
  pictures.forEach((p, i) => {
    body += keptAt(i);
    const where = `${ws.name} picture ${i + 1}`;
    const a = anchorXml(p.anchor, where);
    const id = ++nextId;
    const name = p.name ?? `Picture ${i + 1}`;
    const embed = embedFor(targets[i]);
    const ps = pictureSources.get(p);
    let pic: string;
    if (ps && src && ps.drawing === src && ps.data === p.data) {
      // As read: cropping, effects, links on the picture stay. Its own image is ours; other links are kept.
      const el = patch(ps.pic, "cNvPr", (e) => {
        const attrs: Record<string, string> = { ...e.attrs, id: String(id), name };
        if (p.description !== undefined) attrs.descr = p.description;
        else delete attrs.descr;
        return { ...e, attrs };
      });
      pic = serialize(el, ns, (old) => (old === ps.embed ? embed : kept!.map(old)));
      const client = kid(ps.anchor, "clientData");
      pic += client ? serialize(client, ns) : `<xdr:clientData/>`;
    } else {
      const descr = p.description !== undefined ? ` descr="${escA(p.description)}"` : "";
      const [w, h] = a.size;
      pic =
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${escA(name)}"${descr}/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
        `<xdr:blipFill><a:blip r:embed="${embed}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
        `<xdr:spPr>${w ? `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${w}" cy="${h}"/></a:xfrm>` : ""}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>` +
        `<xdr:clientData/>`;
    }
    body += a.open + pic + a.close;
  });
  body += keptAt(pictures.length);
  // Kept elements may be written without a prefix (openpyxl does that): keep the source's default namespace.
  const dflt = src?.root.attrs.xmlns !== undefined ? ` xmlns="${escA(src.root.attrs.xmlns)}"` : "";
  const xml =
    HEAD +
    `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${NS_R}"${dflt}${src ? rootAttrs(src.root, ["xdr", "a", "r"]) : ""}>` +
    body +
    `</xdr:wsDr>`;
  return { xml, rels, kept };
}

// ---------- inserting and deleting rows and columns ----------

type Point = { row: number; rowOffset?: number; col?: number; colOffset?: number };
const keys = (s: RowShift) => (s.cols ? (["col", "colOffset"] as const) : (["row", "rowOffset"] as const));

/** A corner after lines moved; `edge`: it is a bottom (right) edge, so one at the very start of line `at` stays put. */
function shiftPoint(p: Point, s: RowShift, edge: boolean): Point {
  const [k, ko] = keys(s);
  const max = lineMax(s);
  const at = p[k]!;
  const off = p[ko] ?? 0;
  if (s.count > 0) {
    const moves = at > s.at || (at === s.at && !(edge && off === 0));
    return moves ? { ...p, [k]: Math.min(at + s.count, max) } : p;
  }
  const end = s.at - s.count - 1;
  if (at < s.at) return p;
  if (at <= end) return { ...p, [k]: s.at, [ko]: 0 };
  return { ...p, [k]: at + s.count };
}

/** How far a picture that keeps its size moves: by where its top-left corner goes. */
function moveBy(from: Point, s: RowShift): number {
  const k = keys(s)[0];
  return shiftPoint(from, s, false)[k]! - from[k]!;
}

/** The far corner of a picture that keeps its size, moved by `d`. */
function moveTo(to: Point, s: RowShift, d: number): Point {
  const k = keys(s)[0];
  return { ...to, [k]: Math.min(Math.max(to[k]! + d, 1), lineMax(s)) };
}

const before = (a: Point, b: Point, s: RowShift) => {
  const [k, ko] = keys(s);
  return a[k]! < b[k]! || (a[k] === b[k] && (a[ko] ?? 0) < (b[ko] ?? 0));
};

/**
 * Move the sheet's pictures, and the charts and shapes kept from its drawing, for rows or columns
 * inserted or deleted, as Excel does: what moves and sizes with cells stretches or shrinks, what
 * only moves keeps its size, absolute ones stay. One that moves and sizes and lies wholly in
 * deleted lines goes.
 */
export function shiftPictures(ws: Worksheet, s: RowShift): void {
  for (let i = ws.pictures.length - 1; i >= 0; i--) {
    const a = ws.pictures[i].anchor;
    if (a.type === "absolute") continue;
    if (a.type === "oneCell" || a.editAs === "oneCell" || a.editAs === "absolute") {
      if (a.type === "twoCell" && a.editAs === "absolute") continue;
      const d = moveBy(a.from, s);
      if (!d) continue;
      const from = { ...a.from, ...shiftPoint(a.from, s, false) };
      if (a.type === "oneCell") ws.pictures[i].anchor = { ...a, from };
      else ws.pictures[i].anchor = { ...a, from, to: { ...a.to, ...moveTo(a.to, s, d) } };
      continue;
    }
    const from = shiftPoint(a.from, s, false), to = shiftPoint(a.to, s, true);
    if (!before(from, to, s)) ws.pictures.splice(i, 1);
    else ws.pictures[i].anchor = { ...a, from: { ...a.from, ...from }, to: { ...a.to, ...to } };
  }
  const src = drawingSources.get(ws);
  if (!src) return;
  src.kept = src.kept.filter((k) => shiftKept(k.el, s));
}

/** Move a kept drawing element; false when it is to be dropped. */
function shiftKept(el: XmlElement, s: RowShift): boolean {
  if (el.name !== "twoCellAnchor" && el.name !== "oneCellAnchor") return true;
  const fromEl = kid(el, "from"), toEl = kid(el, "to");
  if (!fromEl) return true;
  const [k, ko] = keys(s);
  const [tag, tagOff] = s.cols ? ["col", "colOff"] : ["row", "rowOff"];
  const get = (p: XmlElement): Point => ({ row: 0, [k]: int(p, tag) + 1, [ko]: int(p, tagOff) });
  const put = (p: XmlElement, pt: Point) => {
    const r = kid(p, tag), o = kid(p, tagOff);
    if (r) r.children = [String(pt[k]! - 1)];
    if (o && pt[ko] !== undefined) o.children = [String(pt[ko])];
  };
  const from = get(fromEl);
  const sizing = el.name === "twoCellAnchor" && toEl && (el.attrs.editAs ?? "twoCell") === "twoCell";
  if (el.name === "twoCellAnchor" && el.attrs.editAs === "absolute") return true;
  if (!sizing) {
    const d = moveBy(from, s);
    if (!d) return true;
    put(fromEl, shiftPoint(from, s, false));
    if (toEl) put(toEl, moveTo(get(toEl), s, d));
    return true;
  }
  const f = shiftPoint(from, s, false), t = shiftPoint(get(toEl!), s, true);
  if (!before(f, t, s)) return false;
  put(fromEl, f);
  put(toEl!, t);
  return true;
}
