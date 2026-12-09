import { Workbook } from "./workbook.js";
import { readWorkbook } from "./reader.js";
import { writeWorkbook } from "./writer.js";

export { Workbook, Worksheet, Cell, CellError, listFormula, type Note, type TextRun, type DataValidation, type ValidationType, type ValidationOperator, type CellValue, type ColumnInfo, type RowInfo, type Freeze, type DefinedName } from "./workbook.js";
export { encodeAddress, decodeAddress, encodeRange, decodeRange, colToName, nameToCol, type Range } from "./address.js";
export type { Style, Font, Fill, PatternFill, GradientFill, GradientStop, PatternType, Border, BorderSide, BorderLineStyle, Alignment, Protection, Color, UnderlineStyle, NamedStyle } from "./styles.js";
export { cfFill, type ConditionalFormat, type CfRule, type CfRuleType, type CfOperator, type CfStyle, type CfPatternFill, type CfValue, type ColorScale, type DataBar, type IconSet, type TimePeriod } from "./cf.js";
export type { AutoFilter, FilterColumn, FilterCriteria, CustomFilter, CustomFilterOperator, DateGroup, DynamicFilterType } from "./filter.js";
export { structuredRef, type Table, type TableColumn, type TableStyle, type TableOptions, type TotalsFunction } from "./table.js";
export { EMU_PER_PIXEL, imageSize, type Picture, type PictureAnchor, type PicturePoint, type AddPictureOptions } from "./picture.js";
export { WorkbookWriter, SheetWriter, type WorkbookWriterOptions, type SheetWriterOptions } from "./stream.js";
export { WorkbookReader, type RowData, type ReadSource } from "./readstream.js";
export type { ByteSource } from "./zip.js";
export type { PrintTitles } from "./print.js";
export type { SheetView, PageMargins, PrintOptions, PageSetup, HeaderFooter, OutlineSummary, SheetProtection } from "./page.js";
export { sheetPasswordHash, sheetPasswordSha512 } from "./page.js";
export type { DocumentProperties } from "./props.js";
export { dateToSerial, serialToDate, isDateFormat } from "./numfmt.js";

/** Read an .xlsx file from bytes. */
export function read(data: Uint8Array | ArrayBuffer): Promise<Workbook> {
  return readWorkbook(data instanceof Uint8Array ? data : new Uint8Array(data));
}

/** Write a workbook to .xlsx bytes. */
export function write(wb: Workbook): Promise<Uint8Array> {
  return writeWorkbook(wb);
}
