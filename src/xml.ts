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
  const p = new XmlParser();
  p.feed(src);
  return p.end();
}

/**
 * Parses XML given in pieces. `onClose` sees each element when its end tag arrives; returning true
 * drops the element from its parent, so a long list of rows can pass through without being kept.
 */
export class XmlParser {
  private readonly root: XmlElement = { name: "#document", qname: "#document", attrs: {}, children: [] };
  private readonly stack: XmlElement[] = [this.root];
  private buf = "";
  constructor(private readonly onClose?: (el: XmlElement, parent: XmlElement) => boolean) {}

  feed(chunk: string): void {
    this.buf = this.buf ? this.buf + chunk : chunk;
    this.buf = this.buf.slice(this.run(this.buf, false));
  }

  /** Finish; returns the root element. */
  end(): XmlElement {
    this.run(this.buf, true);
    this.buf = "";
    const stack = this.stack;
    if (stack.length !== 1) throw new Error(`XML: unclosed <${stack[stack.length - 1].qname}>`);
    const doc = this.root.children.find((c): c is XmlElement => typeof c !== "string");
    if (!doc) throw new Error("XML: no root element");
    return doc;
  }

  private close(el: XmlElement) {
    const parent = this.stack[this.stack.length - 1];
    if (this.onClose?.(el, parent)) parent.children.pop();
  }

  /** Parse what is complete; returns where the unparsed rest starts (all of it when final). */
  private run(src: string, final: boolean): number {
    const stack = this.stack;
    let i = 0;
    const n = src.length;
    // A construct cut off by the end of this piece: wait for more, unless there is no more.
    const find = (s: string, from: number) => {
      const k = src.indexOf(s, from);
      if (k < 0 && final) throw new Error(`XML: missing ${s}`);
      return k;
    };
    while (i < n) {
      const lt = src.indexOf("<", i);
      if (lt < 0) {
        // Text may continue in the next piece (and an entity may be split); keep it until a tag follows.
        if (!final) return i;
        pushText(stack[stack.length - 1], src.slice(i));
        return n;
      }
      if (!final && lt + 9 > n) return i; // too short to tell what kind of markup this is
      if (lt > i) pushText(stack[stack.length - 1], src.slice(i, lt));
      i = lt;
      if (src.startsWith("<?", lt)) {
        const k = find("?>", lt);
        if (k < 0) return lt;
        i = k + 2;
      } else if (src.startsWith("<!--", lt)) {
        const k = find("-->", lt);
        if (k < 0) return lt;
        i = k + 3;
      } else if (src.startsWith("<![CDATA[", lt)) {
        const end = find("]]>", lt);
        if (end < 0) return lt;
        stack[stack.length - 1].children.push(src.slice(lt + 9, end));
        i = end + 3;
      } else if (src.startsWith("<!", lt)) {
        const k = find(">", lt);
        if (k < 0) return lt;
        i = k + 1;
      } else if (src[lt + 1] === "/") {
        const end = find(">", lt);
        if (end < 0) return lt;
        const qname = src.slice(lt + 2, end).trim();
        const top = stack.pop();
        if (!top || top.qname !== qname || stack.length === 0) throw new Error(`XML: unexpected </${qname}>`);
        this.close(top);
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
        if (j >= n) {
          if (!final) return lt;
          throw new Error("XML: unterminated tag");
        }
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
        if (selfClose) this.close(el);
        else stack.push(el);
        i = j + 1;
      }
    }
    return n;
  }
}

function pushText(el: XmlElement, raw: string) {
  el.children.push(decodeEntities(raw));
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
