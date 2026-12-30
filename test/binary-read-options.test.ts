import { describe, expect, it } from "vitest"
import type { CellValue, ReadOptions, Workbook } from "../src/_types"
import { ParseError } from "../src/errors"
import { readXls } from "../src/xls/reader"
import { readXlsb } from "../src/xlsx/xlsb/reader"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import { xls, xlsb, type TestSheet } from "./_biff"

/** Sheet n holds "n:r,c" text and numbers, with row 2 empty and rows of different widths. */
const sheets: TestSheet[] = ["First", "Second", "Third"].map((name, n) => ({
  name,
  hidden: n === 1,
  cells: [0, 1, 3, 4, 6].flatMap((row) =>
    Array.from({ length: 2 + (row % 3) + n }, (_, col) => ({
      row,
      col,
      value: col % 2 ? row * 10 + col : `${n}:${row},${col}`,
    })),
  ),
}))

function xlsx() {
  return writeXlsx({
    sheets: sheets.map(({ name, hidden, cells }) => {
      const rows: CellValue[][] = []
      for (const { row, col, value } of cells) (rows[row] ??= [])[col] = value
      return { name, hidden, rows: Array.from(rows, (row) => row ?? []) }
    }),
  })
}

const shape = (workbook: Workbook) =>
  workbook.sheets.map(({ name, rows, hidden }) => ({ name, rows, hidden }))

const cases: Array<[string, ReadOptions]> = [
  ["no options", {}],
  ["sheets by index", { sheets: [2, 0] }],
  ["sheets by name, one unknown", { sheets: ["Third", "Nope"] }],
  ["sheets repeated", { sheets: [1, 1] }],
  ["an empty sheets list", { sheets: [] }],
  ["a sheet predicate", { sheets: (info, index) => !info.hidden && index > 0 }],
  ["maxRows counting rows the file holds", { maxRows: 3 }],
  ["maxRows of zero", { maxRows: 0 }],
  ["a range", { range: "B2:C5" }],
  ["a reversed range", { range: "C5:B2" }],
  ["a range with no cells", { range: "H20:I30" }],
  ["range with maxRows", { range: "A2:D7", maxRows: 3 }],
]

describe.each([
  ["readXls", readXls, xls],
  ["readXlsb", readXlsb, xlsb],
] as const)("%s honours the read options as readXlsx does", (_, read, build) => {
  it.each(cases)("%s", async (_, options) => {
    const expected = shape(await readXlsx(await xlsx(), options))

    expect(shape(await read(await build(sheets), options))).toEqual(expected)
  })

  it("rejects a range that is not an A1 reference", async () => {
    await expect(read(await build(sheets), { range: "rows 1-3" })).rejects.toThrow(ParseError)
  })

  it("bounds the cells with maxTotalCells, after the range", async () => {
    const file = await build(sheets)

    await expect(read(file, { maxTotalCells: 10 })).rejects.toThrow(/maxTotalCells/)
    const cut = await read(file, { maxTotalCells: 10, range: "A1:B5" })
    expect(cut.sheets[0]!.rows).toHaveLength(5)
  })
})
