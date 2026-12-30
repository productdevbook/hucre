import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { ZipReader } from "../src/zip/reader"
import type { CellStyle, WriteSheet } from "../src/_types"

const bold: CellStyle = { font: { bold: true } }
const italic: CellStyle = { font: { italic: true } }

const write = (sheet: Partial<WriteSheet>) =>
  writeOds({ sheets: [{ name: "S", rows: [["a", "b"]], ...sheet }] })

const roundTrip = async (sheet: Partial<WriteSheet>) =>
  (await readOds(await write(sheet), { readStyles: true })).sheets[0]!

const styleAt = (sheet: Awaited<ReturnType<typeof roundTrip>>, at: string) =>
  sheet.cells?.get(at)?.style

describe("ODS row and column formats", () => {
  it("round-trips them and applies them to the cells, the row's first", async () => {
    const sheet = await roundTrip({
      rows: [
        ["a", "b"],
        ["c", "d"],
      ],
      columns: [{}, { style: bold }],
      rowDefs: new Map([[1, { style: italic }]]),
    })
    expect(sheet.columns).toEqual([{}, { style: bold }])
    expect(sheet.rowDefs).toEqual(new Map([[1, { style: italic }]]))
    expect(styleAt(sheet, "0,1")).toEqual(bold)
    expect(styleAt(sheet, "1,0")).toEqual(italic)
    expect(styleAt(sheet, "1,1")).toEqual(italic)
  })

  it("states a row format on its cells, up to the edge of the grid", async () => {
    const bytes = await write({ rowDefs: new Map([[0, { style: bold }]]) })
    const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
    // LibreOffice 25.8 applies a row's default-cell-style-name to other rows.
    expect(xml).not.toContain("default-cell-style-name")
    expect(xml).toContain('table:number-columns-repeated="16382"')
    const sheet = (await readOds(bytes, { readStyles: true })).sheets[0]!
    expect([...sheet.cells!.keys()]).toEqual(["0,0", "0,1"])
  })

  it("keeps a plain cell plain inside a formatted row and column", async () => {
    const sheet = await roundTrip({
      columns: [{ style: bold }],
      cells: new Map([["0,0", { value: "x", style: {} }]]),
    })
    expect(styleAt(sheet, "0,0")).toEqual({})
    expect(sheet.columns).toEqual([{ style: bold }])
  })

  it("gives a date the format of its column as well", async () => {
    const sheet = await roundTrip({
      rows: [[new Date(Date.UTC(2026, 0, 2))]],
      columns: [{ style: bold }],
    })
    expect(styleAt(sheet, "0,0")!.font).toEqual({ bold: true })
  })

  it("takes a column number format as its style", async () => {
    const sheet = await roundTrip({ rows: [[1]], columns: [{ numFmt: "0.00" }] })
    expect(sheet.columns).toEqual([{ style: { numFmt: "0.00" } }])
  })

  it("leaves them out without readStyles", async () => {
    const bytes = await write({
      columns: [{ style: bold }],
      rowDefs: new Map([[0, { style: bold }]]),
    })
    const sheet = (await readOds(bytes)).sheets[0]!
    expect(sheet.columns).toBeUndefined()
    expect(sheet.rowDefs).toBeUndefined()
  })
})

describe("ODS default sizes", () => {
  it("round-trips them, restating the width but not the height", async () => {
    const sheet = await roundTrip({
      rows: [[1], [2], [3]],
      defaultRowHeight: 30,
      defaultColWidth: 20,
      columns: [{}, { width: 8 }],
      rowDefs: new Map([
        [1, { height: 12 }],
        [2, { hidden: true }],
      ]),
    })
    expect(sheet.defaultRowHeight).toBe(30)
    expect(sheet.defaultColWidth).toBe(20)
    // ODF gives every column a width, so one at the default is stated too.
    expect(sheet.columns).toEqual([{ width: 20 }, { width: 8 }])
    expect(sheet.rowDefs).toEqual(
      new Map([
        [1, { height: 12 }],
        [2, { hidden: true }],
      ]),
    )
    expect(sheet.rows).toEqual([[1], [2], [3]])
  })
})

describe("ODS view settings", () => {
  it.each<NonNullable<WriteSheet["view"]>>([
    { zoomScale: 150 },
    { showGridLines: false },
    { showRowColHeaders: false },
    { rightToLeft: true },
    { zoomScale: 80, showGridLines: false, rightToLeft: true, tabColor: { rgb: "FF0000" } },
  ])("round-trips %j", async (view) => {
    expect((await roundTrip({ view })).view).toEqual(view)
  })

  it("hides headings only when every sheet does, and keeps panes beside the zoom", async () => {
    const bytes = await writeOds({
      sheets: [
        { name: "A", rows: [[1]], view: { showRowColHeaders: false }, freezePane: { rows: 1 } },
        { name: "B", rows: [[1]], view: { zoomScale: 5 } },
      ],
    })
    const sheets = (await readOds(bytes)).sheets
    expect(sheets.map((s) => s.view)).toEqual([undefined, undefined])
    expect(sheets[0]!.freezePane).toEqual({ rows: 1 })
    const settings = new TextDecoder().decode(await new ZipReader(bytes).extract("settings.xml"))
    expect(settings).not.toContain("HasColumnRowHeaders")
    expect(settings).not.toContain("ZoomValue")
  })
})
