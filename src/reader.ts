import { CellError, Workbook, type CellValue } from "./workbook.js";
import { attr, kid, kids, parseXml, text, unescapeOoxml, type XmlElement } from "./xml.js";
import { BUILTIN_NUMFMTS, isDateFormat, serialToDate } from "./numfmt.js";
import { decodeAddress } from "./address.js";
import { readZip } from "./zip.js";

const dec = new TextDecoder();

/** Resolve a relationship target against the folder of the part that owns it. */
function resolve(base: string, target: string): string {
  if (target.startsWith("/")) return target.slice(1);
  const parts = base.split("/").slice(0, -1);
  for (const seg of target.split("/")) {
    if (seg === "..") parts.pop();
    else if (seg !== ".") parts.push(seg);
  }
  return parts.join("/");
}

function relsFor(files: Map<string, Uint8Array>, part: string): Map<string, { type: string; target: string }> {
  const i = part.lastIndexOf("/");
  const relPath = `${part.slice(0, i + 1)}_rels/${part.slice(i + 1)}.rels`;
  const out = new Map<string, { type: string; target: string }>();
  const data = files.get(relPath);
  if (!data) return out;
  for (const r of kids(parseXml(dec.decode(data)), "Relationship")) {
    if (r.attrs.TargetMode === "External") continue;
    out.set(r.attrs.Id, { type: r.attrs.Type, target: resolve(part, r.attrs.Target) });
  }
  return out;
}

const relType = (t: string) => t.slice(t.lastIndexOf("/") + 1);

/** Text of a shared/inline string item: plain <t>, or rich-text runs <r><t>. Phonetic runs are skipped. */
function stringItem(si: XmlElement): string {
  let s = "";
  for (const c of kids(si)) {
    if (c.name === "t") s += text(c);
    else if (c.name === "r") for (const t of kids(c, "t")) s += text(t);
  }
  return unescapeOoxml(s);
}

export async function readWorkbook(buf: Uint8Array): Promise<Workbook> {
  const files = await readZip(buf);
  const rootRels = relsFor(files, "");
  const wbPath = [...rootRels.values()].find((r) => relType(r.type) === "officeDocument")?.target;
  if (!wbPath || !files.has(wbPath)) throw new Error("not an xlsx file: no workbook part");
  const wbXml = parseXml(dec.decode(files.get(wbPath)!));
  const wbRels = relsFor(files, wbPath);

  const wb = new Workbook();
  const pr = kid(wbXml, "workbookPr");
  wb.date1904 = pr ? ["1", "true"].includes(pr.attrs.date1904) : false;

  // shared strings
  const sstPath = [...wbRels.values()].find((r) => relType(r.type) === "sharedStrings")?.target;
  const sst: string[] = [];
  if (sstPath && files.has(sstPath)) {
    for (const si of kids(parseXml(dec.decode(files.get(sstPath)!)), "si")) sst.push(stringItem(si));
  }

  // styles: xf index → number format code
  const xfFmt: (string | undefined)[] = [];
  const xfDate: boolean[] = [];
  const stylesPath = [...wbRels.values()].find((r) => relType(r.type) === "styles")?.target;
  if (stylesPath && files.has(stylesPath)) {
    const st = parseXml(dec.decode(files.get(stylesPath)!));
    const custom = new Map<number, string>();
    const nf = kid(st, "numFmts");
    if (nf) for (const f of kids(nf, "numFmt")) custom.set(Number(f.attrs.numFmtId), f.attrs.formatCode);
    const cellXfs = kid(st, "cellXfs");
    if (cellXfs)
      for (const xf of kids(cellXfs, "xf")) {
        const id = Number(xf.attrs.numFmtId ?? 0);
        const code = custom.get(id) ?? BUILTIN_NUMFMTS[id];
        xfFmt.push(code === "General" ? undefined : code);
        xfDate.push(code !== undefined ? isDateFormat(code, id) : false);
      }
  }

  const sheetsEl = kid(wbXml, "sheets");
  for (const sh of sheetsEl ? kids(sheetsEl, "sheet") : []) {
    const rel = wbRels.get(attr(sh, "id") ?? "");
    const ws = wb.addSheet(sh.attrs.name);
    if (!rel || relType(rel.type) !== "worksheet" || !files.has(rel.target)) continue; // chartsheets etc.
    const doc = parseXml(dec.decode(files.get(rel.target)!));
    const data = kid(doc, "sheetData");
    if (!data) continue;
    let rowNum = 0;
    for (const rowEl of kids(data, "row")) {
      rowNum = rowEl.attrs.r ? Number(rowEl.attrs.r) : rowNum + 1;
      let colNum = 0;
      for (const c of kids(rowEl, "c")) {
        if (c.attrs.r) {
          const a = decodeAddress(c.attrs.r);
          colNum = a.col;
          rowNum = a.row;
        } else colNum++;
        const s = Number(c.attrs.s ?? 0);
        const t = c.attrs.t ?? "n";
        const vEl = kid(c, "v");
        const fEl = kid(c, "f");
        const raw = vEl ? text(vEl) : undefined;
        let value: CellValue = null;
        if (t === "s") value = raw !== undefined ? (sst[Number(raw)] ?? "") : null;
        else if (t === "inlineStr") {
          const is = kid(c, "is");
          value = is ? stringItem(is) : "";
        } else if (t === "str") value = raw !== undefined ? unescapeOoxml(raw) : null;
        else if (t === "b") value = raw !== undefined ? raw === "1" || raw === "true" : null;
        else if (t === "e") value = raw !== undefined ? new CellError(raw) : null;
        else if (t === "d") value = raw !== undefined ? new Date(raw.endsWith("Z") || /[+-]\d\d:?\d\d$/.test(raw) ? raw : raw + "Z") : null;
        else if (raw !== undefined && raw !== "") {
          const n = Number(raw);
          value = xfDate[s] ? serialToDate(n, wb.date1904) : n;
        }
        const fmt = xfFmt[s];
        const formula = fEl && text(fEl) !== "" ? text(fEl) : undefined;
        if (value === null && formula === undefined && fmt === undefined) continue;
        const cell = ws.cell(rowNum, colNum);
        cell.value = value;
        if (formula !== undefined) cell.formula = formula;
        if (fmt !== undefined) cell.numFmt = fmt;
      }
    }
  }
  return wb;
}
