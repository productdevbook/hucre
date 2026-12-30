import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { RowDef, WriteSheet } from "../src/_types"

const write = (sheet: Partial<WriteSheet>) =>
  writeOds({ sheets: [{ name: "S", rows: [[1]], ...sheet }] })

const roundTrip = async (sheet: Partial<WriteSheet>) =>
  (await readOds(await write(sheet))).sheets[0]!

async function readTable(body: string) {
  const ns = ["office", "table", "text"]
    .map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`)
    .join(" ")
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${ns}><office:body><office:spreadsheet><table:table table:name="S">${body}</table:table></office:spreadsheet></office:body></office:document-content>`,
  )
  return (await readOds(await zip.build())).sheets[0]!
}

const levels = (...list: number[]) =>
  new Map<number, RowDef>(list.flatMap((l, i) => (l ? [[i, { outlineLevel: l }]] : [])))

const row = "<table:table-row><table:table-cell/></table:table-row>"
const group = (body: string, attrs = "") =>
  `<table:table-row-group${attrs}>${body}</table:table-row-group>`

describe("ODS outline groups", () => {
  it("round-trips nested row groups, a collapsed one with its hidden rows", async () => {
    const rowDefs = levels(0, 1, 2, 2, 1, 0, 1)
    rowDefs.set(2, { outlineLevel: 2, hidden: true })
    rowDefs.set(3, { outlineLevel: 2, hidden: true })
    rowDefs.set(4, { outlineLevel: 1, collapsed: true })
    const rows = [[0], [1], [2], [3], [4], [5], [6]]
    expect((await roundTrip({ rows, rowDefs })).rowDefs).toEqual(rowDefs)
  })

  it("round-trips groups that reach past the data, to level 7", async () => {
    const rowDefs = levels(0, 0, 0, 1, 2, 3, 4, 5, 6, 7)
    rowDefs.set(10, { collapsed: true })
    const read = await roundTrip({ rowDefs })
    expect(read.rowDefs).toEqual(rowDefs)
  })

  it("round-trips column groups", async () => {
    const columns = [
      {},
      { outlineLevel: 1 },
      { outlineLevel: 2, hidden: true, width: 5 },
      { outlineLevel: 1, collapsed: true },
    ]
    const read = await roundTrip({ rows: [[1, 2, 3, 4]], columns })
    expect(read.columns).toEqual(columns)
  })

  it("marks the row before a collapsed group where summaries are above", async () => {
    const rowDefs = levels(0, 1, 1)
    rowDefs.set(0, { collapsed: true })
    const bytes = await write({ rowDefs, outlineProperties: { summaryBelow: false } })
    const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
    expect(xml).toContain('<table:table-row-group table:display="false">')
  })

  it("flattens the groups among repeated rows and columns", async () => {
    const sheet = await roundTrip({
      rows: [[1, 2], [3], [4]],
      rowDefs: levels(1, 2, 1),
      columns: [{ outlineLevel: 1 }, { outlineLevel: 2 }],
      pageSetup: { printTitlesRow: "$1:$2", printTitlesColumn: "$A:$B" },
    })
    expect(sheet.rowDefs).toEqual(levels(1, 1, 1))
    expect(sheet.columns).toEqual([{ outlineLevel: 1 }, { outlineLevel: 1 }])
  })

  it("reads collapsed groups that end together or at the end of the sheet", async () => {
    const shut = ' table:display="false"'
    const sheet = await readTable(group(group(row, shut) + "", shut) + row + group(row, shut))
    expect([...sheet.rowDefs!]).toEqual([
      [0, { outlineLevel: 2 }],
      [2, { outlineLevel: 1 }],
      [1, { collapsed: true }],
      [3, { collapsed: true }],
    ])
  })

  it("reads 30,000 nested groups", async () => {
    const depth = 30_000
    const body =
      `<table:table-row-group table:display="false">${row}`.repeat(depth) +
      "</table:table-row-group>".repeat(depth)
    const sheet = await readTable(body)
    expect(sheet.rowDefs!.get(depth - 1)).toEqual({ outlineLevel: 7 })
    expect(sheet.rowDefs!.get(depth)).toEqual({ collapsed: true })
  })
})

describe("ODS page breaks", () => {
  it("round-trips row and column breaks, one of them past the data", async () => {
    const read = await roundTrip({
      rows: [[1, 2], [3], [4]],
      rowBreaks: [0, 8],
      colBreaks: [0, 5],
      columns: [{ width: 9 }, { width: 7 }],
      rowDefs: new Map([[1, { height: 30 }]]),
    })
    expect(read.rowBreaks).toEqual([0, 8])
    expect(read.colBreaks).toEqual([0, 5])
    expect(read.columns!.slice(0, 2)).toEqual([{ width: 9 }, { width: 7 }])
    expect(read.rowDefs!.get(1)).toEqual({ height: 30 })
  })
})
