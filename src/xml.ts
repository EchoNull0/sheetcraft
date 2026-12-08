// Small XML parser and writer helpers for the OOXML parts we need.
// Element names are matched by local name (namespace prefix dropped).

export interface XmlElement {
  name: string; // local name
  qname: string; // name as written, with prefix
  attrs: Record<string, string>; // keyed by name as written
  children: XmlNode[];
}
export type XmlNode = XmlElement | string;

const ENTITIES: Record<string, string> = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };

export function decodeEntities(s: string): string {
  if (s.indexOf("&") < 0) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, e: string) => {
    if (e[0] === "#") {
      const cp = e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return String.fromCodePoint(cp);
    }
    return ENTITIES[e] ?? m;
  });
}

const localName = (q: string) => {
  const i = q.indexOf(":");
  return i < 0 ? q : q.slice(i + 1);
};

export function parseXml(src: string): XmlElement {
  const root: XmlElement = { name: "#document", qname: "#document", attrs: {}, children: [] };
  const stack: XmlElement[] = [root];
  let i = 0;
  const n = src.length;
  while (i < n) {
    const lt = src.indexOf("<", i);
    if (lt < 0) {
      pushText(stack[stack.length - 1], src.slice(i));
      break;
    }
    if (lt > i) pushText(stack[stack.length - 1], src.slice(i, lt));
    if (src.startsWith("<?", lt)) {
      i = mustFind(src, "?>", lt) + 2;
    } else if (src.startsWith("<!--", lt)) {
      i = mustFind(src, "-->", lt) + 3;
    } else if (src.startsWith("<![CDATA[", lt)) {
      const end = mustFind(src, "]]>", lt);
      const top = stack[stack.length - 1];
      top.children.push(src.slice(lt + 9, end));
      i = end + 3;
    } else if (src.startsWith("<!", lt)) {
      i = mustFind(src, ">", lt) + 1;
    } else if (src[lt + 1] === "/") {
      const end = mustFind(src, ">", lt);
      const qname = src.slice(lt + 2, end).trim();
      const top = stack.pop();
      if (!top || top.qname !== qname) throw new Error(`XML: unexpected </${qname}>`);
      i = end + 1;
    } else {
      // start tag; find the closing '>' outside attribute quotes
      let j = lt + 1;
      let quote = "";
      for (; j < n; j++) {
        const c = src[j];
        if (quote) {
          if (c === quote) quote = "";
        } else if (c === '"' || c === "'") quote = c;
        else if (c === ">") break;
      }
      if (j >= n) throw new Error("XML: unterminated tag");
      let body = src.slice(lt + 1, j);
      const selfClose = body.endsWith("/");
      if (selfClose) body = body.slice(0, -1);
      const m = /^[^\s/>]+/.exec(body);
      if (!m) throw new Error("XML: bad tag");
      const qname = m[0];
      const attrs: Record<string, string> = {};
      const re = /([^\s=]+)\s*=\s*("([^"]*)"|'([^']*)')/g;
      re.lastIndex = qname.length;
      let a: RegExpExecArray | null;
      while ((a = re.exec(body))) attrs[a[1]] = decodeEntities(a[3] ?? a[4]);
      const el: XmlElement = { name: localName(qname), qname, attrs, children: [] };
      stack[stack.length - 1].children.push(el);
      if (!selfClose) stack.push(el);
      i = j + 1;
    }
  }
  if (stack.length !== 1) throw new Error(`XML: unclosed <${stack[stack.length - 1].qname}>`);
  const doc = root.children.find((c): c is XmlElement => typeof c !== "string");
  if (!doc) throw new Error("XML: no root element");
  return doc;
}

function pushText(el: XmlElement, raw: string) {
  el.children.push(decodeEntities(raw));
}

function mustFind(src: string, s: string, from: number): number {
  const k = src.indexOf(s, from);
  if (k < 0) throw new Error(`XML: missing ${s}`);
  return k;
}

export const kids = (el: XmlElement, name?: string): XmlElement[] =>
  el.children.filter((c): c is XmlElement => typeof c !== "string" && (name === undefined || c.name === name));

export const kid = (el: XmlElement, name: string): XmlElement | undefined => kids(el, name)[0];

export const text = (el: XmlElement): string =>
  el.children.map((c) => (typeof c === "string" ? c : text(c))).join("");

/** Attribute by local name (ignores prefix, e.g. r:id → id). */
export function attr(el: XmlElement, name: string): string | undefined {
  if (name in el.attrs) return el.attrs[name];
  for (const k in el.attrs) if (localName(k) === name) return el.attrs[k];
  return undefined;
}

// XML 1.0 forbids most control characters; Excel writes them as _xHHHH_.
export function escapeText(s: string): string {
  return s
    .replace(/_(x[0-9A-Fa-f]{4}_)/g, "_x005F_$1")
    .replace(/[&<>]/g, (c) => (c === "&" ? "&amp;" : c === "<" ? "&lt;" : "&gt;"))
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f￾￿]/g, (c) =>
      `_x${c.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0")}_`,
    );
}

export const escapeAttr = (s: string) => escapeText(s).replace(/"/g, "&quot;").replace(/\n/g, "&#10;").replace(/\r/g, "&#13;").replace(/\t/g, "&#9;");

/** Reverse of the _xHHHH_ escaping used in shared strings and inline strings. */
export const unescapeOoxml = (s: string) =>
  s.indexOf("_x") < 0 ? s : s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(parseInt(h, 16)));
