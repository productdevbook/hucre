// ── hucre/xlsx entry point ────────────────────────────────────────────
// Read & write XLSX, plus read-only XLSB and legacy XLS.

export { readXlsx } from "./xlsx/reader"
export { writeXlsx } from "./xlsx/writer"
export { readXlsb } from "./xlsx/xlsb/reader"
export { readXls } from "./xls/reader"
export { streamXlsRows } from "./xls/stream-reader"
export { readXlsxObjects, writeXlsxObjects } from "./xlsx/objects"
export type {
  XlsxObjectsReadOptions,
  XlsxObjectsResult,
  XlsxObjectsWriteOptions,
} from "./xlsx/objects"
export { link } from "./xlsx/hyperlink"
export type { HyperlinkValue } from "./_types"
export { openXlsx, saveXlsx } from "./xlsx/roundtrip"
export type { RoundtripWorkbook } from "./xlsx/roundtrip"
export { hashSheetPassword } from "./xlsx/password"
export { streamXlsxRows } from "./xlsx/stream-reader"
export { randomAccessFromBlob } from "./zip/random-access"
export type { StreamRow, StreamXlsxOptions } from "./xlsx/stream-reader"
export {
  XlsxStreamWriter,
  writeXlsxStream,
  writeXlsxStreamSheets,
  XLSX_MAX_ROWS_PER_SHEET,
} from "./xlsx/stream-writer"
export type {
  StreamWriterOptions,
  XlsxStreamWriterOptions,
  XlsxWriteStreamOptions,
  XlsxWriteStreamWorkbookOptions,
  XlsxStreamRow,
  XlsxStreamSheet,
  StreamStyledCell,
} from "./xlsx/stream-writer"

// ── Sizing & theme helpers ─────────────────────────────────────────
export { cloneCellStyle } from "./_style"
export { toWriteOptions, toWriteSheet } from "./write-model"
export type { WriteModelDrop, ToWriteOptionsOptions } from "./write-model"
export { calculateColumnWidth, measureValueWidth } from "./xlsx/auto-width"
export { calculateRowHeight } from "./xlsx/auto-size"
export { parseThemeColors, resolveThemeColor } from "./xlsx/theme"

// ── Cell Utilities ─────────────────────────────────────────────────
//
// All nine, from one module. `hucre/xlsx` used to carry four of them and
// the root the other five, so anyone here who wanted `letterToCol` — a
// pure string helper with nothing XLSX-specific about it — had to pull a
// second entry point for it. The JSON surface had exactly this
// disagreement and it was settled before v1; this one was missed. See
// #474.
export {
  parseCellRef,
  colToLetter,
  cellRef,
  rangeRef,
  letterToCol,
  parseRange,
  isInRange,
  r1c1ToA1,
  a1ToR1C1,
  // Normalise either spelling of a range to coordinates (#474).
  toRange,
  toRanges,
} from "./cell-utils"
export type { RangeLike } from "./cell-utils"

// ── Shared types used by this entry point's signatures ──────────────
// Re-exported so `import type { WriteSheet } from "hucre/xlsx"` works
// without a second import from the root, which would pull the whole
// type graph back in and defeat the point of a format subpath.
export type {
  Cell,
  CellStyle,
  CellValue,
  ColumnDef,
  ColumnRange,
  ConditionalRule,
  DataValidation,
  MergeRange,
  RandomAccessInput,
  ReadInput,
  ReadOptions,
  ReadWarning,
  Sheet,
  SheetChart,
  Sparkline,
  SheetTextBox,
  TableDefinition,
  Workbook,
  WorkbookProperties,
  WriteOptions,
  WriteSheet,
} from "./_types"
