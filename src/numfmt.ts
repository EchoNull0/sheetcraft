// Number formats and Excel serial dates.

/** Built-in number formats (ECMA-376 Part 1, 18.8.30). Locale-specific ids are left out. */
export const BUILTIN_NUMFMTS: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "mm-dd-yy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yy h:mm",
  37: "#,##0 ;(#,##0)",
  38: "#,##0 ;[Red](#,##0)",
  39: "#,##0.00;(#,##0.00)",
  40: "#,##0.00;[Red](#,##0.00)",
  45: "mm:ss",
  46: "[h]:mm:ss",
  47: "mmss.0",
  48: "##0.0E+0",
  49: "@",
};

const DATE_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 30, 36, 45, 46, 47, 50, 57]);

export function builtinId(code: string): number | undefined {
  for (const k in BUILTIN_NUMFMTS) if (BUILTIN_NUMFMTS[k] === code) return Number(k);
  return undefined;
}

/** True if a number format displays a date or time. */
export function isDateFormat(code: string, id?: number): boolean {
  if (id !== undefined && DATE_IDS.has(id)) return true;
  // Only the first section decides; strip quoted text, escapes, and [..] except elapsed time.
  const first = code.split(";")[0];
  const cleaned = first
    .replace(/"[^"]*"/g, "")
    .replace(/\\./g, "")
    .replace(/_./g, "")
    .replace(/\*./g, "")
    .replace(/\[(?![hms]+\])[^\]]*\]/gi, "");
  return /[dmyhs]/i.test(cleaned.replace(/General/gi, "").replace(/E[+-]/gi, ""));
}

const DAY_MS = 86400000;
const EPOCH_1900 = Date.UTC(1899, 11, 30);
const EPOCH_1904 = Date.UTC(1904, 0, 1);

/**
 * Date → Excel serial number. Dates are read as UTC wall-clock time, so the
 * result does not depend on the machine's time zone.
 */
export function dateToSerial(d: Date, date1904 = false): number {
  const ms = d.getTime();
  if (Number.isNaN(ms)) throw new RangeError("invalid Date");
  if (date1904) return (ms - EPOCH_1904) / DAY_MS;
  let days = (ms - EPOCH_1900) / DAY_MS;
  // Excel treats 1900 as a leap year; serials before 1900-03-01 are one less.
  if (days < 61) days -= 1;
  return days;
}

export function serialToDate(serial: number, date1904 = false): Date {
  if (date1904) return new Date(Math.round(EPOCH_1904 + serial * DAY_MS));
  // serial 60 is the nonexistent 1900-02-29; it maps to 1900-02-28.
  const days = serial < 60 ? serial + 1 : serial;
  return new Date(Math.round(EPOCH_1900 + days * DAY_MS));
}
