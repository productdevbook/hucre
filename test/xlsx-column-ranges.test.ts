import { describe, expect, it } from "vitest"
import { readXlsx, writeXlsx, XlsxStreamWriter } from "../src/xlsx"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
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
  const part = await new ZipReader(bytes).extract("xl/worksheets/sheet1.xml")
  const xml = new TextDecoder().decode(part)
  const found = xml.matchAll(/<col [^>]*?min="(\d+)" max="(\d+)"/g)
  return Array.from(found, (m): [number, number] => [Number(m[1]), Number(m[2])])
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
      [4, 4],
      [6, 6],
      [7, 10],
    ])
    expectDisjointAndSorted(cols)

    const wb = await readXlsx(bytes, { columnRanges: true })
    const widths = wb.sheets[0]!.columnRanges!.map((r) => [r.start, r.end, r.width])
    expect(widths).toEqual([
      [3, 3, 20],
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

  it("keeps a default-valued columns entry out of a later range", async () => {
    const bytes = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["a"]],
          columns: [{ hidden: false }],
          columnRanges: [{ start: 0, end: 2, hidden: true }],
        },
      ],
    })

    expect(await colElements(bytes)).toEqual([[2, 3]])
  })

  it("keeps a default-valued earlier range out of a later one", async () => {
    const bytes = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["a"]],
          columnRanges: [
            { start: 0, end: 0, hidden: false },
            { start: 0, end: 2, hidden: true },
          ],
        },
      ],
    })

    expect(await colElements(bytes)).toEqual([[2, 3]])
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

describe("a range's style on existing cells", () => {
  const rows = [
    [1, 2, 3],
    [4, 5, 6],
  ]
  const columns = [{ numFmt: "0.0" }]
  const columnRanges = [{ start: 0, end: 1, style: { numFmt: "0.000" } }]

  async function numFmts(bytes: Uint8Array): Promise<Array<string | undefined>> {
    const wb = await readXlsx(bytes, { readStyles: true })
    const cells = wb.sheets[0]!.cells!
    return ["0,0", "0,1", "1,1", "0,2"].map((key) => cells.get(key)?.style?.numFmt)
  }

  it("reaches the cells writeXlsx writes, and columns still win", async () => {
    const bytes = await writeXlsx({ sheets: [{ name: "S", rows, columns, columnRanges }] })

    expect(await numFmts(bytes)).toEqual(["0.0", "0.000", "0.000", undefined])
  })

  it("reaches the cells the stream writer writes, and columns still win", async () => {
    const writer = new XlsxStreamWriter({ name: "S", columns, columnRanges })
    for (const row of rows) writer.addRow(row)

    expect(await numFmts(await writer.finish())).toEqual(["0.0", "0.000", "0.000", undefined])
  })
})

describe("saveXlsx", () => {
  it("writes a range with no width at the sheet's default width", async () => {
    const opened = await openXlsx(await writeXlsx({ sheets: [{ name: "S", rows: [["a"]] }] }))
    opened.sheets[0]!.defaultColWidth = 18
    opened.sheets[0]!.columnRanges = [{ start: 0, end: 2, hidden: true }]

    const saved = await readXlsx(await saveXlsx(opened), { columnRanges: true })

    expect(saved.sheets[0]!.columnRanges).toEqual([{ start: 0, end: 2, width: 18, hidden: true }])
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
