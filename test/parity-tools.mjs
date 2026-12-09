// What the exceljs parity scripts share: putting what each library gives in one form.

/** JSON with sorted keys and dates as ISO text, so values compare whatever their key order. */
export const json = (v) =>
  JSON.stringify(v, function (k, x) {
    const raw = this[k];
    if (raw instanceof Date) return `date:${raw.toISOString()}`;
    if (x && typeof x === "object" && !Array.isArray(x)) return Object.fromEntries(Object.keys(x).sort().map((key) => [key, x[key]]));
    return x;
  });
/** Style objects without empty parts, keys sorted, so the two libraries' shapes compare. */
export function tidy(o) {
  if (o === undefined || o === null) return undefined;
  if (Array.isArray(o)) return o.map(tidy);
  if (typeof o !== "object" || o instanceof Date) return o;
  const out = {};
  for (const k of Object.keys(o).sort()) {
    const v = tidy(o[k]);
    if (v === undefined || v === false) continue;
    if (typeof v === "object" && !Array.isArray(v) && !(v instanceof Date) && Object.keys(v).length === 0) continue;
    out[k] = v;
  }
  return Object.keys(out).length ? out : undefined;
}
/** A font without the default font's properties, which files spell out and readers fill in. */
export function fontTidy(font) {
  if (!font) return undefined;
  const f = { ...font };
  if (f.name === "Calibri") delete f.name;
  if (f.size === 11) delete f.size;
  if (f.family === 2) delete f.family;
  if (f.scheme === "minor") delete f.scheme;
  if (f.color?.theme === 1 && Object.keys(f.color).length === 1) delete f.color;
  return Object.keys(f).length ? f : undefined;
}
/** What exceljs fills in when reading a file: the default font and empty fills/borders. */
export function readTidy(style) {
  const s = tidy(style) ?? {};
  if (s.font) s.font = fontTidy(s.font);
  if (s.fill?.pattern === "none") delete s.fill;
  return tidy(s);
}
/**
 * A read value in one form. Known difference: exceljs reads a shared formula as { formula, ref,
 * shareType } and { sharedFormula } in the other cells; sheetcraft reads plain formulas (the same
 * cell.formula text). Rich-text fonts: as readTidy.
 */
export function readValue(v, cell) {
  if (v && typeof v === "object" && ("sharedFormula" in v || v.shareType === "shared")) return { formula: cell.formula, result: v.result };
  if (v && typeof v === "object" && "richText" in v) return { richText: v.richText.map((r) => (fontTidy(r.font) ? { text: r.text, font: fontTidy(r.font) } : { text: r.text })) };
  return v;
}

