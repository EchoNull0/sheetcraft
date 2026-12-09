// Print area and print titles: the sheet-local defined names _xlnm.Print_Area and _xlnm.Print_Titles.
import { decodeRange, encodeRange, nameToCol, colToName, MAX_ROWS, MAX_COLS } from "./address.js";
import type { DefinedName, Workbook, Worksheet } from "./workbook.js";

export const PRINT_AREA = "_xlnm.Print_Area";
export const PRINT_TITLES = "_xlnm.Print_Titles";

/** Rows and columns repeated on every printed page: rows "1:2", columns "A:B". */
export interface PrintTitles {
  rows?: string;
  columns?: string;
}

const quote = (sheet: string) =>
  /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet) && !/^[rRcC]$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;

function find(wb: Workbook, ws: Worksheet, name: string): DefinedName | undefined {
  const k = ws.name.toLowerCase();
  return wb.names.find((n) => n.name.toLowerCase() === name.toLowerCase() && n.sheet?.toLowerCase() === k);
}

function put(wb: Workbook, ws: Worksheet, name: string, ref: string | undefined) {
  const n = find(wb, ws, name);
  if (ref === undefined) {
    if (n) wb.names.splice(wb.names.indexOf(n), 1);
  } else if (n) n.ref = ref;
  else wb.names.push({ name, sheet: ws.name, ref });
}

/** The parts of a name's reference ("Sheet 1!$A$1:$B$2,Sheet 1!$D:$E"), without sheet prefix or $. */
function parts(ref: string, ws: Worksheet): string[] {
  const out: string[] = [];
  const s = ref.replace(/^=/, "");
  let i = 0;
  while (i < s.length) {
    let sheet = "";
    if (s[i] === "'") {
      let j = i + 1;
      for (; j < s.length; j++) {
        if (s[j] === "'") {
          if (s[j + 1] === "'") {
            sheet += "'";
            j++;
          } else break;
        } else sheet += s[j];
      }
      i = j + 1;
    } else {
      const j = s.indexOf("!", i);
      if (j < 0) return [];
      sheet = s.slice(i, j);
      i = j;
    }
    if (s[i] !== "!") return [];
    i++;
    let j = s.indexOf(",", i);
    if (j < 0) j = s.length;
    if (sheet.toLowerCase() !== ws.name.toLowerCase()) return [];
    out.push(s.slice(i, j).replace(/\$/g, ""));
    i = j + 1;
  }
  return out;
}

export function getPrintArea(wb: Workbook | undefined, ws: Worksheet): string[] | undefined {
  const n = wb && find(wb, ws, PRINT_AREA);
  if (!n) return undefined;
  const p = parts(n.ref, ws);
  return p.length ? p : undefined;
}

const absCell = (ref: string) => ref.replace(/([A-Z]+)(\d+)/g, "$$$1$$$2");

export function setPrintArea(wb: Workbook | undefined, ws: Worksheet, areas: string | string[] | undefined) {
  if (!wb) throw new Error("the sheet is not in a workbook");
  const list = areas === undefined ? [] : typeof areas === "string" ? [areas] : areas;
  if (!list.length) return put(wb, ws, PRINT_AREA, undefined);
  const q = quote(ws.name);
  const refs = list.map((a) => {
    let r;
    try {
      r = decodeRange(a.replace(/\$/g, "").toUpperCase());
    } catch {
      throw new Error(`bad print area: "${a}"`);
    }
    return `${q}!${absCell(encodeRange(r))}`;
  });
  put(wb, ws, PRINT_AREA, refs.join(","));
}

export function getPrintTitles(wb: Workbook | undefined, ws: Worksheet): PrintTitles | undefined {
  const n = wb && find(wb, ws, PRINT_TITLES);
  if (!n) return undefined;
  const t: PrintTitles = {};
  for (const p of parts(n.ref, ws)) {
    if (/^\d+:\d+$/.test(p)) t.rows = p;
    else if (/^[A-Za-z]+:[A-Za-z]+$/.test(p)) t.columns = p.toUpperCase();
  }
  return t.rows || t.columns ? t : undefined;
}

export function setPrintTitles(wb: Workbook | undefined, ws: Worksheet, titles: PrintTitles | undefined) {
  if (!wb) throw new Error("the sheet is not in a workbook");
  if (!titles || (!titles.rows && !titles.columns)) return put(wb, ws, PRINT_TITLES, undefined);
  const q = quote(ws.name);
  const out: string[] = [];
  if (titles.columns) {
    const m = /^([A-Za-z]+):([A-Za-z]+)$/.exec(titles.columns.replace(/\$/g, ""));
    const a = m ? nameToCol(m[1].toUpperCase()) : 0;
    const b = m ? nameToCol(m[2].toUpperCase()) : 0;
    if (!m || a < 1 || b > MAX_COLS || a > b) throw new Error(`bad print title columns: "${titles.columns}"`);
    out.push(`${q}!$${colToName(a)}:$${colToName(b)}`);
  }
  if (titles.rows) {
    const m = /^(\d+):(\d+)$/.exec(titles.rows.replace(/\$/g, ""));
    const a = m ? Number(m[1]) : 0;
    const b = m ? Number(m[2]) : 0;
    if (!m || a < 1 || b > MAX_ROWS || a > b) throw new Error(`bad print title rows: "${titles.rows}"`);
    out.push(`${q}!$${a}:$${b}`);
  }
  put(wb, ws, PRINT_TITLES, out.join(","));
}
