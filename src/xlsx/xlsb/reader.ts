// ── XLSB Reader ──────────────────────────────────────────────────────
// Read Excel Binary Workbook (.xlsb) files. XLSB shares XLSX's ZIP package
// and XML relationships/[Content_Types], but stores the workbook, shared
// strings, styles, and worksheets as binary `.bin` record streams instead
// of XML. We reuse the ZIP layer + the XML rels parser, and decode the
// `.bin` parts with the record reader. Read-only (MS-XLSB).

import type { CellValue, MergeRange, ReadOptions, Sheet, Workbook } from "../../_types"
import { EncryptedFileError, ParseError, ZipError } from "../../errors"
import { isOle2Container, readInputToUint8Array } from "../../_input"
import { decryptAgile } from "../crypto/agile"
import { ZipReader } from "../../zip/reader"
import { decodePart } from "../../_decode"
import { dirname, parseRelationships, resolvePath } from "../relationships"
import { matchesRelType } from "../relationships"
import { densify } from "../../xls/reader"
import { isBuiltinDateFormatId, isDateFormat, serialToDate } from "../../_date"
import { parseRangeFilter, type RangeFilter } from "../../_cell-ref"
import { selectSheets } from "../../_sheet-filter"
import { Cursor, decodeRk, iterateRecords } from "./record"
import { MAX_COL_INDEX, MAX_ROW_INDEX, MAX_TOTAL_CELLS } from "../../limits"

// Record ids we care about (MS-XLSB §2.4).
const BrtRowHdr = 0
const BrtCellBlank = 1
const BrtCellRk = 2
const BrtCellError = 3
const BrtCellBool = 4
const BrtCellReal = 5
const BrtCellSt = 6
const BrtCellIsst = 7
const BrtFmlaString = 8
const BrtFmlaNum = 9
const BrtFmlaBool = 10
const BrtFmlaError = 11
// SheetJS fixtures use these short records with an implicit column.
// The IDs fall in a gap in [MS-XLSB] §2.3.2. See #464 and the fixture
// comparisons in test/xlsb-short-records.test.ts.
const BrtShortBlank = 12
const BrtShortRk = 13
const BrtShortError = 14
const BrtShortBool = 15
const BrtShortReal = 16
const BrtShortSt = 17
const BrtShortIsst = 18
const BrtSSTItem = 19
const BrtFmt = 44
const BrtXF = 47
const BrtWbProp = 153
const BrtBundleSh = 156
const BrtMergeCell = 176
const BrtBeginCellXFs = 617
const BrtEndCellXFs = 618

// Short relationship type names; matched leniently (Transitional + Strict)
// via matchesRelType, consistent with the batch XLSX reader.
const REL_WORKBOOK = "officeDocument"
const REL_WORKSHEET = "worksheet"
const REL_SHARED_STRINGS = "sharedStrings"
const REL_STYLES = "styles"

const ERROR_TEXT: Record<number, string> = {
  0x00: "#NULL!",
  0x07: "#DIV/0!",
  0x0f: "#VALUE!",
  0x17: "#REF!",
  0x1d: "#NAME?",
  0x24: "#NUM!",
  0x2a: "#N/A",
  0x2b: "#GETTING_DATA",
}

function decodeUtf8(d: Uint8Array, path = "(unknown)"): string {
  return decodePart(d, path)
}

/** Whether an .xlsb-shaped ZIP is present (used for format auto-detection). */
export function looksLikeXlsb(zip: ZipReader): boolean {
  return zip.has("xl/workbook.bin")
}

/**
 * Read an XLSB workbook into the same {@link Workbook} model `readXlsx`
 * produces (sheet names + typed cell values in `rows`).
 */
export async function readXlsb(
  input: Uint8Array | ArrayBuffer | ReadableStream<Uint8Array>,
  options?: ReadOptions,
): Promise<Workbook> {
  let data = await readInputToUint8Array(input, options?.maxInputBytes)
  if (isOle2Container(data)) {
    if (options?.password) data = await decryptAgile(data, options.password, options.maxSpinCount)
    else throw new EncryptedFileError("xlsx")
  }

  let zip: ZipReader
  try {
    zip = new ZipReader(data, options?.maxDecompressedBytes)
  } catch (err) {
    if (err instanceof ZipError) throw err
    throw new ParseError("Failed to open XLSB: not a valid ZIP archive", undefined, { cause: err })
  }

  // Locate the workbook part via the root relationships (fallback to the
  // conventional path).
  let workbookPath = "xl/workbook.bin"
  if (zip.has("_rels/.rels")) {
    const rootRels = parseRelationships(decodeUtf8(await zip.extract("_rels/.rels"), "_rels/.rels"))
    const wbRel = rootRels.find((r) => matchesRelType(r.type, REL_WORKBOOK))
    if (wbRel) workbookPath = wbRel.target.startsWith("/") ? wbRel.target.slice(1) : wbRel.target
  }
  if (!zip.has(workbookPath)) {
    throw new ParseError(`Invalid XLSB: missing workbook at ${workbookPath}`)
  }
  const workbookDir = dirname(workbookPath)

  // Binary record parsing reads many length-prefixed fields; a truncated or
  // hostile .bin can make the Cursor/DataView throw a raw RangeError. Wrap the
  // parse so malformed input surfaces as the library's ParseError.
  try {
    return await parseXlsbParts(zip, workbookPath, workbookDir, options)
  } catch (err) {
    if (err instanceof ParseError || err instanceof EncryptedFileError || err instanceof ZipError) {
      throw err
    }
    throw new ParseError("Failed to parse XLSB workbook (malformed or truncated)", undefined, {
      cause: err,
    })
  }
}

async function parseXlsbParts(
  zip: ZipReader,
  workbookPath: string,
  workbookDir: string,
  options: ReadOptions = {},
): Promise<Workbook> {
  const { dateSystem, dates } = options
  const limits: SheetLimits = {
    range: options.range === undefined ? undefined : parseRangeFilter(options.range),
    maxRows: options.maxRows && options.maxRows > 0 ? options.maxRows : Infinity,
    cellLimit: options.maxTotalCells ?? MAX_TOTAL_CELLS,
  }
  // Sheets (name + relId) and the workbook's own date system from the .bin.
  const { sheets: sheetEntries, file1904 } = parseWorkbookBin(await zip.extract(workbookPath))

  // The file's flag wins unless the caller pinned a system, exactly as the
  // XLSX and XLS readers do — a Mac-authored 1904 workbook read with the
  // documented default ("auto") was otherwise 1462 days out on every date.
  const date1904 = !dateSystem || dateSystem === "auto" ? file1904 : dateSystem === "1904"

  // Workbook relationships (XML) → relId → part path.
  const wbRelsPath = workbookDir
    ? `${workbookDir}/_rels/${workbookPath.slice(workbookDir.length + 1)}.rels`
    : `_rels/${workbookPath}.rels`
  const relMap = new Map<string, string>()
  let sharedStringsPath: string | undefined
  let stylesPath: string | undefined
  if (zip.has(wbRelsPath)) {
    for (const rel of parseRelationships(decodeUtf8(await zip.extract(wbRelsPath), wbRelsPath))) {
      const target = resolvePath(workbookDir, rel.target)
      if (matchesRelType(rel.type, REL_WORKSHEET)) relMap.set(rel.id, target)
      else if (matchesRelType(rel.type, REL_SHARED_STRINGS)) sharedStringsPath = target
      else if (matchesRelType(rel.type, REL_STYLES)) stylesPath = target
    }
  }

  const sharedStrings =
    sharedStringsPath && zip.has(sharedStringsPath)
      ? parseSharedStringsBin(await zip.extract(sharedStringsPath))
      : []
  const styleDateXf =
    stylesPath && zip.has(stylesPath) ? parseStylesBin(await zip.extract(stylesPath)) : []
  // Under `dates: "serial"` no style counts as a date, so every number
  // reads as the serial the file holds — a Date rounds to the
  // millisecond and puts serial 60 on the same day as 59. See #600.
  const dateXf = dates === "serial" ? [] : styleDateXf

  const sheets: Sheet[] = []
  const owners = new Map<string, SheetEntry>()
  for (const entry of selectSheets(sheetEntries, options.sheets)) {
    const path = entry.relId ? relMap.get(entry.relId) : undefined
    const sheet: Sheet = { name: entry.name, rows: [] }
    if (path && zip.has(path)) {
      // One part per sheet, or a small file could be decoded any number of times.
      if ((owners.get(path) ?? entry) !== entry) {
        throw new ParseError(`Invalid XLSB: two sheets share the part ${path}`)
      }
      owners.set(path, entry)
      const { rows, merges } = parseWorksheetBin(
        await zip.extract(path),
        sharedStrings,
        dateXf,
        date1904,
        limits,
      )
      sheet.rows = rows
      if (merges.length > 0) sheet.merges = merges
    }
    if (entry.hsState === 1) sheet.hidden = true
    if (entry.hsState === 2) sheet.veryHidden = true
    sheets.push(sheet)
  }

  return { sheets }
}

// ── workbook.bin ─────────────────────────────────────────────────────

interface SheetEntry {
  name: string
  relId: string
  /** ST_SheetState: 0 visible, 1 hidden, 2 very hidden ([MS-XLSB] BrtBundleSh). */
  hsState: number
}

function parseWorkbookBin(bin: Uint8Array): { sheets: SheetEntry[]; file1904: boolean } {
  const out: SheetEntry[] = []
  let file1904 = false
  for (const rec of iterateRecords(bin)) {
    if (rec.id === BrtWbProp) {
      // BrtWbProp (record 153, MS-XLSB §2.4): a 32-bit flag word, then
      // dwThemeVersion, then strName. Bit 0 of the flag word is f1904 —
      // the 1904 date system, XLSB's equivalent of workbookPr/@date1904 in
      // XLSX and the DATEMODE record in BIFF8. No record means 1900.
      file1904 = (new Cursor(rec.data).u32() & 0x01) !== 0
    } else if (rec.id === BrtBundleSh) {
      const c = new Cursor(rec.data)
      const hsState = c.u32()
      c.u32() // iTabID
      const relId = c.nullableWideString()
      const name = c.wideString()
      out.push({ name, relId, hsState })
    }
  }
  return { sheets: out, file1904 }
}

// ── sharedStrings.bin ────────────────────────────────────────────────

function parseSharedStringsBin(bin: Uint8Array): string[] {
  const out: string[] = []
  for (const rec of iterateRecords(bin)) {
    if (rec.id !== BrtSSTItem) continue
    const c = new Cursor(rec.data)
    c.u8() // flags (rich/phonetic) — we only need the plain text
    out.push(c.wideString())
  }
  return out
}

// ── styles.bin (cell xf → is-date) ───────────────────────────────────

function parseStylesBin(bin: Uint8Array): boolean[] {
  const numFmtCodes = new Map<number, string>()
  const cellXfFmtIds: number[] = []
  let inCellXfs = false
  for (const rec of iterateRecords(bin)) {
    if (rec.id === BrtFmt) {
      const c = new Cursor(rec.data)
      const ifmt = c.u16()
      numFmtCodes.set(ifmt, c.wideString())
    } else if (rec.id === BrtBeginCellXFs) {
      inCellXfs = true
    } else if (rec.id === BrtEndCellXFs) {
      inCellXfs = false
    } else if (rec.id === BrtXF && inCellXfs) {
      const c = new Cursor(rec.data)
      c.u16() // ixfeParent
      cellXfFmtIds.push(c.u16()) // iFmt
    }
  }
  // A BrtFmt record wins over the built-in id table — same precedence as
  // `isDateStyle` in xlsx/styles.ts, and for the same reason: a file may
  // redefine a built-in id, and a numeric mask parked on a built-in *date*
  // id then read back as `Invalid Date`. See #568 and the note in
  // xls/reader.ts.
  return cellXfFmtIds.map((id) => {
    const code = numFmtCodes.get(id)
    if (code !== undefined) return isDateFormat(code)
    return isBuiltinDateFormatId(id)
  })
}

// ── worksheet.bin ────────────────────────────────────────────────────

interface SheetLimits {
  range: RangeFilter | undefined
  maxRows: number
  cellLimit: number
}

function parseWorksheetBin(
  bin: Uint8Array,
  sst: string[],
  dateXf: boolean[],
  date1904: boolean,
  { range, maxRows, cellLimit }: SheetLimits,
): { rows: CellValue[][]; merges: MergeRange[] } {
  const rows: CellValue[][] = []
  const merges: MergeRange[] = []
  let row = 0
  let rowCount = 0

  let widestCol = 0
  const setCell = (col: number, value: CellValue): void => {
    if (col >= widestCol) widestCol = col + 1
    // `rows` is dense, so its cost is the bounding box rather than the cell count.
    const boundingBox = Math.max(rows.length, row + 1) * widestCol
    if (boundingBox > cellLimit) {
      throw new ParseError(
        `Sheet spans ${boundingBox} cells, over the ${cellLimit} limit. ` +
          "Raise `maxTotalCells` if the sheet really is this large.",
      )
    }
    let r = rows[row]
    if (!r) r = rows[row] = []
    while (r.length < col) r.push(null)
    r[col] = value
  }
  /**
   * The column a cell record starts with, leaving `c` past its style.
   *
   * [MS-XLSB] §2.5.10 Cell has a four-byte column index followed
   * by four bytes containing a 24-bit style reference and flags.
   * In SheetJS short records, only the latter field is present.
   * The column advances by one from the preceding cell.
   *
   * Worth stating because the byte lengths alone do not settle it: a
   * `BrtShortSt` for "col2" is 16 bytes and a `BrtCellSt` for "col1" is
   * 20, which fits "the column is missing" and "the style is missing"
   * equally well. It is the column. Reading it the other way put every
   * cell of a row at column 0.
   */
  let lastCol = -1
  let styleRef = 0
  const cellHeader = (c: Cursor, isShort: boolean): number => {
    lastCol = isShort ? lastCol + 1 : c.u32()
    styleRef = c.u32() & 0xffffff
    return lastCol
  }

  for (const rec of iterateRecords(bin)) {
    const { id } = rec
    if (id === BrtRowHdr) {
      row = new Cursor(rec.data).u32()
      rowCount++
      lastCol = -1
      if (row < 0 || row > MAX_ROW_INDEX) {
        throw new ParseError(
          `Cell row ${row} is outside the supported sheet bounds (max ${MAX_ROW_INDEX + 1})`,
        )
      }
      continue
    }
    if (id === BrtMergeCell) {
      // BrtMergeCell (record 176, MS-XLSB §2.4) carries one UncheckedRfX
      // (§2.5): rwFirst, rwLast, colFirst, colLast as four u32s — one
      // record per merged range, unlike BIFF8's MERGECELLS, which packs
      // a count and the whole list into a single record.
      const c = new Cursor(rec.data)
      const merge = { startRow: c.u32(), endRow: c.u32(), startCol: c.u32(), endCol: c.u32() }
      if (merge.endRow > MAX_ROW_INDEX || merge.endCol > MAX_COL_INDEX) {
        throw new ParseError("Merged range is outside the supported sheet bounds")
      }
      merges.push(merge)
      continue
    }
    if (id < BrtCellBlank || id > BrtShortIsst) continue

    const c = new Cursor(rec.data)
    const isShort = id >= BrtShortBlank
    const col = cellHeader(c, isShort)
    // A blank has no value, but it still occupies a column — and the short
    // forms after it count from there.
    if (id === BrtCellBlank || id === BrtShortBlank || rowCount > maxRows) continue
    if (
      range &&
      (row < range.startRow || row > range.endRow || col < range.startCol || col > range.endCol)
    ) {
      continue
    }
    // Reject out-of-range column indices from untrusted u32 fields, which
    // would otherwise grow a row to billions of null slots and OOM.
    if (col > MAX_COL_INDEX) {
      throw new ParseError(
        `Cell column ${col} is outside the supported sheet bounds (max ${MAX_COL_INDEX + 1})`,
      )
    }

    switch (id) {
      case BrtCellRk:
      case BrtShortRk:
        setCell(col, number(decodeRk(c.u32())))
        break
      case BrtCellReal:
      case BrtShortReal:
      case BrtFmlaNum:
        setCell(col, number(c.f64()))
        break
      case BrtCellBool:
      case BrtShortBool:
      case BrtFmlaBool:
        setCell(col, c.u8() !== 0)
        break
      case BrtCellError:
      case BrtShortError:
      case BrtFmlaError:
        setCell(col, ERROR_TEXT[c.u8()] ?? "#ERR!")
        break
      case BrtCellSt:
      case BrtShortSt:
      case BrtFmlaString:
        setCell(col, c.wideString())
        break
      case BrtCellIsst:
      case BrtShortIsst:
        setCell(col, sst[c.u32()] ?? "")
        break
    }
  }

  function number(num: number): CellValue {
    return dateXf[styleRef] ? serialToDate(num, date1904) : num
  }

  // Same shape as the XLS reader: rows are built only where cells landed,
  // so a sheet came back ragged and a row with no cell records came back
  // as an `undefined` hole. See #494.
  densify(rows, widestCol)

  return { rows, merges }
}
