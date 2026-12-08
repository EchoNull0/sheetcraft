// A1-style cell addresses. Rows and columns are 1-based, as in Excel.

export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

export function colToName(col: number): string {
  if (!Number.isInteger(col) || col < 1 || col > MAX_COLS) throw new RangeError(`column out of range: ${col}`);
  let s = "";
  while (col > 0) {
    const m = (col - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    col = (col - 1 - m) / 26;
  }
  return s;
}

export function nameToCol(name: string): number {
  let n = 0;
  for (const ch of name.toUpperCase()) {
    const c = ch.charCodeAt(0) - 64;
    if (c < 1 || c > 26) throw new RangeError(`bad column name: ${name}`);
    n = n * 26 + c;
  }
  if (n < 1 || n > MAX_COLS) throw new RangeError(`column out of range: ${name}`);
  return n;
}

export function encodeAddress(row: number, col: number): string {
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) throw new RangeError(`row out of range: ${row}`);
  return colToName(col) + row;
}

export function decodeAddress(ref: string): { row: number; col: number } {
  const m = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$/.exec(ref);
  if (!m) throw new RangeError(`bad cell address: ${ref}`);
  const row = Number(m[2]);
  if (row < 1 || row > MAX_ROWS) throw new RangeError(`row out of range: ${ref}`);
  return { row, col: nameToCol(m[1]) };
}
