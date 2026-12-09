import { kids, parseXml, text, type XmlElement } from "./xml.js";

/**
 * Document properties: what Excel shows under File ▸ Info and in the Properties dialog.
 * Most live in docProps/core.xml; company and manager live in docProps/app.xml.
 * Undefined properties are not written. Dates are written to the second, in UTC.
 */
export interface DocumentProperties {
  title?: string;
  subject?: string;
  /** The author. */
  creator?: string;
  keywords?: string;
  /** Comments. */
  description?: string;
  lastModifiedBy?: string;
  /** Revision number, as text (Excel writes a number). */
  revision?: string;
  created?: Date;
  modified?: Date;
  lastPrinted?: Date;
  category?: string;
  /** Status, such as "Draft" or "Final". */
  contentStatus?: string;
  identifier?: string;
  language?: string;
  version?: string;
  company?: string;
  manager?: string;
}

type Key = keyof DocumentProperties;

/** core.xml elements: property, qualified name, and whether it is a W3CDTF date. Order as Excel writes them. */
const CORE: [Key, string, "date" | "w3c" | "text"][] = [
  ["title", "dc:title", "text"],
  ["subject", "dc:subject", "text"],
  ["creator", "dc:creator", "text"],
  ["keywords", "cp:keywords", "text"],
  ["description", "dc:description", "text"],
  ["lastModifiedBy", "cp:lastModifiedBy", "text"],
  ["revision", "cp:revision", "text"],
  ["lastPrinted", "cp:lastPrinted", "date"],
  ["created", "dcterms:created", "w3c"],
  ["modified", "dcterms:modified", "w3c"],
  ["category", "cp:category", "text"],
  ["contentStatus", "cp:contentStatus", "text"],
  ["identifier", "dc:identifier", "text"],
  ["language", "dc:language", "text"],
  ["version", "cp:version", "text"],
];
const APP: Key[] = ["manager", "company"];
const NS: Record<string, string> = {
  dc: "http://purl.org/dc/elements/1.1/",
  cp: "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
  dcterms: "http://purl.org/dc/terms/",
};
const DATES = new Set<Key>(["created", "modified", "lastPrinted"]);

export const CORE_ROOT =
  `<cp:coreProperties xmlns:cp="${NS.cp}" xmlns:dc="${NS.dc}" xmlns:dcterms="${NS.dcterms}" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`;

// Characters XML 1.0 cannot carry at all (docProps has no _xHHHH_ escape, unlike cell text).
const BAD_CHARS = /[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/;
const esc = (s: string) => s.replace(/[&<>\r]/g, (c) => (c === "&" ? "&amp;" : c === "<" ? "&lt;" : c === ">" ? "&gt;" : "&#13;"));

/** A date as W3CDTF to the second: 2026-12-09T03:04:05Z. */
export const w3cDate = (d: Date) => d.toISOString().replace(/\.\d{3}Z$/, "Z");

/** Throw on a property that cannot be written. */
export function checkProperties(p: DocumentProperties) {
  for (const k in p) {
    const v = p[k as Key];
    if (v === undefined) continue;
    if (!CORE.some(([c]) => c === k) && !APP.includes(k as Key)) throw new Error(`unknown document property "${k}"`);
    if (DATES.has(k as Key)) {
      if (!(v instanceof Date) || Number.isNaN(v.getTime())) throw new Error(`document property ${k} must be a valid Date`);
      const y = v.getUTCFullYear();
      if (y < 1 || y > 9999) throw new Error(`document property ${k} is out of range: years 1 to 9999`);
    } else {
      if (typeof v !== "string") throw new Error(`document property ${k} must be a string`);
      if (BAD_CHARS.test(v)) throw new Error(`document property ${k} has a character XML cannot hold`);
    }
  }
}

export function coreXml(p: DocumentProperties): string {
  let out = CORE_ROOT;
  for (const [k, q, kind] of CORE) {
    const v = p[k];
    if (v === undefined) continue;
    const body = kind === "text" ? esc(v as string) : w3cDate(v as Date);
    out += kind === "w3c" ? `<${q} xsi:type="dcterms:W3CDTF">${body}</${q}>` : `<${q}>${body}</${q}>`;
  }
  return out + `</cp:coreProperties>`;
}

/** The app.xml elements we write besides Application. */
export function appXml(p: DocumentProperties): string {
  const cap = (k: string) => k[0].toUpperCase() + k.slice(1);
  return APP.filter((k) => p[k] !== undefined).map((k) => `<${cap(k)}>${esc(p[k] as string)}</${cap(k)}>`).join("");
}

/** Parse a date the way Excel and other writers store them; undefined when it is not one. */
function parseDate(s: string): Date | undefined {
  const t = s.trim();
  // W3CDTF allows a year, year-month, or date alone; a time without zone is taken as UTC.
  const m = /^(\d{4})(?:-(\d{2})(?:-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(\.\d+)?)?(Z|[+-]\d{2}:\d{2})?)?)?)?$/.exec(t);
  if (!m) return undefined;
  const [, y, mo = "01", d = "01", h = "00", mi = "00", sec = "00", frac = "", zone = "Z"] = m;
  const d2 = new Date(`${y}-${mo}-${d}T${h}:${mi}:${sec}${frac.slice(0, 4)}${zone}`);
  return Number.isNaN(d2.getTime()) ? undefined : d2;
}

export function readCore(xml: string, into: DocumentProperties) {
  const root = parseXml(xml);
  for (const el of kids(root)) {
    const ns = nsUri(el, root);
    const hit = CORE.find(([, q]) => {
      const [pre, local] = q.split(":");
      return local === el.name && NS[pre] === ns;
    });
    if (!hit) continue;
    const [k, , kind] = hit;
    const s = text(el);
    if (kind === "text") (into as Record<string, unknown>)[k] = s;
    else {
      const d = parseDate(s);
      if (d) (into as Record<string, unknown>)[k] = d;
    }
  }
}

export function readApp(xml: string, into: DocumentProperties) {
  const root = parseXml(xml);
  for (const k of APP) {
    const el = kids(root, k[0].toUpperCase() + k.slice(1))[0];
    if (el) (into as Record<string, unknown>)[k] = text(el);
  }
}

/** Namespace URI of an element, from its prefix and the declarations on it or the root. */
function nsUri(el: XmlElement, root: XmlElement): string | undefined {
  const i = el.qname.indexOf(":");
  const key = i < 0 ? "xmlns" : `xmlns:${el.qname.slice(0, i)}`;
  return el.attrs[key] ?? root.attrs[key];
}
