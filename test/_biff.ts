// Minimal BIFF8 and BIFF12 record builders for the legacy reader tests.
import { ZipWriter } from "../src/zip/writer"
import { writeCfb } from "../src/xlsx/crypto/cfb"

export function concat(parts: Array<number[] | Uint8Array>): Uint8Array {
  let length = 0
  for (const part of parts) length += part.length
  const out = new Uint8Array(length)
  let at = 0
  for (const part of parts) {
    out.set(part, at)
    at += part.length
  }
  return out
}

export const u16 = (n: number): number[] => [n & 0xff, (n >> 8) & 0xff]
export const u32 = (n: number): number[] => [...u16(n), ...u16(n >>> 16)]
export const f64 = (n: number): number[] => [...new Uint8Array(new Float64Array([n]).buffer)]

export interface BiffCell {
  row: number
  col: number
  value: number | string
}

export interface TestSheet {
  name: string
  hidden?: boolean
  cells: BiffCell[]
}

// ── BIFF8 ──

export const record = (sid: number, data: Array<number[] | Uint8Array> = []): Uint8Array => {
  const body = concat(data)
  return concat([u16(sid), u16(body.length), body])
}
export const bof = (): Uint8Array => record(0x0809, [u16(0x0600), u16(0x10), u32(0), u32(0)])
export const eof = (): Uint8Array => record(0x000a)
const chars = (s: string): number[] => [...s].map((c) => c.charCodeAt(0))

export const xlsCell = ({ row, col, value }: BiffCell): Uint8Array =>
  typeof value === "number"
    ? record(0x0203, [u16(row), u16(col), u16(0), f64(value)])
    : record(0x0204, [u16(row), u16(col), u16(0), u16(value.length), [0], chars(value)])

/** A workbook stream from sheet bodies. `at` can point a BOUNDSHEET elsewhere. */
export function xlsStream(
  sheets: Array<{ name: string; hidden?: boolean; body: Uint8Array }>,
  options: { globals?: Uint8Array[]; at?: (offsets: number[]) => number[] } = {},
): Uint8Array {
  const globals = (offsets: number[]) =>
    concat([
      bof(),
      ...(options.globals ?? []),
      ...sheets.map((sheet, i) =>
        record(0x0085, [
          u32(offsets[i]!),
          [sheet.hidden ? 1 : 0, 0, sheet.name.length, 0],
          chars(sheet.name),
        ]),
      ),
      eof(),
    ])
  let at = globals(sheets.map(() => 0)).length
  const offsets = sheets.map((sheet) => (at += sheet.body.length) - sheet.body.length)
  return concat([globals(options.at?.(offsets) ?? offsets), ...sheets.map((sheet) => sheet.body)])
}

export const xlsFile = (stream: Uint8Array): Uint8Array =>
  writeCfb([{ name: "Workbook", data: stream }])

export const xls = (sheets: TestSheet[]): Uint8Array =>
  xlsFile(
    xlsStream(
      sheets.map((sheet) => ({
        ...sheet,
        body: concat([bof(), ...sheet.cells.map(xlsCell), eof()]),
      })),
    ),
  )

// ── BIFF12 ──

const varint = (n: number): number[] => (n < 0x80 ? [n] : [(n & 0x7f) | 0x80, ...varint(n >>> 7)])
export const brt = (id: number, data: Array<number[] | Uint8Array> = []): Uint8Array => {
  const body = concat(data)
  const head = id < 0x80 ? [id] : [(id & 0x7f) | 0x80, id >> 7]
  return concat([head, varint(body.length), body])
}
export const wide = (s: string): number[] => [...u32(s.length), ...chars(s).flatMap(u16)]

export const xlsbSheet = (cells: BiffCell[]): Uint8Array => {
  const records: Uint8Array[] = []
  let current = -1
  for (const { row, col, value } of cells) {
    if (row !== current) records.push(brt(0, [u32((current = row))]))
    records.push(
      typeof value === "number"
        ? brt(5, [u32(col), u32(0), f64(value)])
        : brt(6, [u32(col), u32(0), wide(value)]),
    )
  }
  return concat(records)
}

/** An .xlsb package from worksheet parts; `target` can point an entry at another part. */
export async function xlsbPackage(
  sheets: Array<{ name: string; hidden?: boolean; part: Uint8Array; target?: number }>,
): Promise<Uint8Array> {
  const zip = new ZipWriter()
  const text = new TextEncoder()
  zip.add(
    "xl/workbook.bin",
    concat(
      sheets.map((sheet, i) =>
        brt(156, [u32(sheet.hidden ? 1 : 0), u32(i + 1), wide(`rId${i}`), wide(sheet.name)]),
      ),
    ),
  )
  const relationships = sheets
    .map(
      (sheet, i) =>
        `<Relationship Id="rId${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${sheet.target ?? i}.bin"/>`,
    )
    .join("")
  zip.add(
    "xl/_rels/workbook.bin.rels",
    text.encode(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relationships}</Relationships>`,
    ),
  )
  sheets.forEach((sheet, i) => zip.add(`xl/worksheets/sheet${i}.bin`, sheet.part))
  return zip.build()
}

export const xlsb = (sheets: TestSheet[]): Promise<Uint8Array> =>
  xlsbPackage(sheets.map((sheet) => ({ ...sheet, part: xlsbSheet(sheet.cells) })))
