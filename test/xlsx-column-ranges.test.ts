import { describe, expect, it } from "vitest"
import { readXlsx, writeXlsx, XlsxStreamWriter } from "../src/xlsx"
import { ZipReader } from "../src/zip"
import { cloneSheet } from "../src/sheet-ops"
import type { Sheet } from "../src/_types"

// ═══════════════════════════════════════════════════════════════════════
// #651 — a <col min max> was read as one ColumnDef and one style clone per
// column, so B:XFD cost 16,383 of each. `columnRanges: true` returns the
// elements as the file stores them.
// ═══════════════════════════════════════════════════════════════════════

const WHOLE_COLUMN_FORMAT = { numFmt: "0.000", font: { bold: true } }

async function wholeColumnWorkbook(): Promise<Uint8Array> {
  return writeXlsx({
    sheets: [
      {
        name: "S",
        rows: [["a", 1]],
        columns: [{ width: 40 }],
        columnRanges: [{ start: 1, end: 16383, width: 12, style: WHOLE_COLUMN_FORMAT }],
      },
    ],
  })
}

async function colElements(bytes: Uint8Array): Promise<Array<[number, number]>> {
  const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("xl/worksheets/sheet1.xml"))
  return [...xml.matchAll(/<col [^>]*?min="(\d+)" max="(\d+)"/g)].map((m) => [
    Number(m[1]),
    Number(m[2]),
  ])
}

function expectDisjointAndSorted(cols: Array<[number, number]>): void {
  for (let i = 1; i < cols.length; i++) {
    expect(cols[i]![0]).toBeGreaterThan(cols[i - 1]![1])
  }
}

describe("readXlsx columnRanges", () => {
  it("returns one entry per <col> element, with one shared style", async () => {
    const wb = await readXlsx(await wholeColumnWorkbook(), {
      readStyles: true,
      sparse: true,
      columnRanges: true,
    })
    const sheet = wb.sheets[0]!

    expect(sheet.columns).toBeUndefined()
    expect(sheet.columnRanges).toHaveLength(2)
    expect(sheet.columnRanges![0]).toEqual({ start: 0, end: 0, width: 40 })
    const range = sheet.columnRanges![1]!
    expect(range.start).toBe(1)
    expect(range.end).toBe(16383)
    expect(range.width).toBe(12)
    expect(range.style).toMatchObject(WHOLE_COLUMN_FORMAT)
  })

  it("leaves the default read exactly as it was", async () => {
    const wb = await readXlsx(await wholeColumnWorkbook(), { readStyles: true, sparse: true })
    const sheet = wb.sheets[0]!

    expect(sheet.columnRanges).toBeUndefined()
    expect(sheet.columns).toHaveLength(16384)
    expect(sheet.columns![1]!.style).toEqual(sheet.columns![2]!.style)
    expect(sheet.columns![1]!.style).not.toBe(sheet.columns![2]!.style)
  })
})

describe("writing columnRanges", () => {
  it("round-trips ranges and their style", async () => {
    const first = await readXlsx(await wholeColumnWorkbook(), {
      readStyles: true,
      columnRanges: true,
    })
    const again = await writeXlsx({
      sheets: [{ name: "S", rows: [["a", 1]], columnRanges: first.sheets[0]!.columnRanges }],
    })

    expect(await colElements(again)).toEqual([
      [1, 1],
      [2, 16384],
    ])
    const back = await readXlsx(again, { readStyles: true, columnRanges: true })
    expect(back.sheets[0]!.columnRanges).toEqual(first.sheets[0]!.columnRanges)
  })

  it("lets columns win and writes no overlapping <col>", async () => {
    const bytes = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["a"]],
          columns: [{}, {}, {}, { width: 20 }, {}, { width: 25 }],
          columnRanges: [{ start: 0, end: 9, width: 99 }],
        },
      ],
    })

    const cols = await colElements(bytes)
    expect(cols).toEqual([
      [1, 3],
      [4, 4],
      [5, 5],
      [6, 6],
      [7, 10],
    ])
    expectDisjointAndSorted(cols)

    const wb = await readXlsx(bytes, { columnRanges: true })
    const widths = wb.sheets[0]!.columnRanges!.map((r) => [r.start, r.end, r.width])
    expect(widths).toEqual([
      [0, 2, 99],
      [3, 3, 20],
      [4, 4, 99],
      [5, 5, 25],
      [6, 9, 99],
    ])
  })

  it("lets the earlier of two overlapping ranges win", async () => {
    const bytes = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["a"]],
          columnRanges: [
            { start: 2, end: 4, width: 10 },
            { start: 0, end: 6, width: 30 },
          ],
        },
      ],
    })

    const cols = await colElements(bytes)
    expectDisjointAndSorted(cols)
    expect(cols).toEqual([
      [1, 2],
      [3, 5],
      [6, 7],
    ])
  })

  it("rejects a range that ends before it starts", async () => {
    await expect(
      writeXlsx({ sheets: [{ name: "S", rows: [["a"]], columnRanges: [{ start: 3, end: 1 }] }] }),
    ).rejects.toThrow(/ends before it starts/)
  })

  it("is written by the streaming writer too", async () => {
    const writer = new XlsxStreamWriter({
      name: "S",
      columns: [{ width: 40 }],
      columnRanges: [{ start: 0, end: 5, width: 12 }],
    })
    writer.addRow(["a"])
    const bytes = await writer.finish()

    const cols = await colElements(bytes)
    expect(cols).toEqual([
      [1, 1],
      [2, 6],
    ])
  })
})

describe("cloneSheet", () => {
  it("copies columnRanges without sharing them", () => {
    const sheet: Sheet = {
      name: "S",
      rows: [],
      columnRanges: [{ start: 1, end: 3, style: { numFmt: "0.0" } }],
    }
    const copy = cloneSheet(sheet, "C")

    expect(copy.columnRanges).toEqual(sheet.columnRanges)
    expect(copy.columnRanges![0]).not.toBe(sheet.columnRanges![0])
  })
})
