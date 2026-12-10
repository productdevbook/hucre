import { describe, expect, it } from "vitest"
import { readXlsx } from "../src/xlsx/reader"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

const SHEET_PATH = "xl/worksheets/sheet1.xml"
const AUTO_HEIGHT_ROW = '<row r="1" ht="31"><c r="A1"><v>1</v></c></row>'

async function workbookWithRows(rows: string, sheetFormat = ""): Promise<Uint8Array> {
  const base = await writeXlsx({ sheets: [{ name: "Sheet1", rows: [[1]] }] })
  const parts = await new ZipReader(base).extractAll()
  // Supply worksheet XML directly because the writer adds customHeight to each height it emits.
  parts.set(
    SHEET_PATH,
    new TextEncoder().encode(
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        `${sheetFormat}<sheetData>${rows}</sheetData></worksheet>`,
    ),
  )
  const zip = new ZipWriter()
  for (const [path, data] of parts) zip.add(path, data)
  return zip.build()
}

describe("XLSX row height", () => {
  it("reads ht without customHeight", async () => {
    const bytes = await workbookWithRows(AUTO_HEIGHT_ROW)
    const { sheets } = await readXlsx(bytes)
    expect(sheets[0]?.rowDefs?.get(0)?.height).toBe(31)
  })

  it.each(["", '<sheetFormatPr defaultRowHeight="15"/>'])(
    'omits ht="15" without customHeight with sheet format "%s"',
    async (sheetFormat) => {
      const bytes = await workbookWithRows(
        '<row r="1" ht="15"><c r="A1"><v>1</v></c></row>',
        sheetFormat,
      )
      const { sheets } = await readXlsx(bytes)
      expect(sheets[0]?.rowDefs).toBeUndefined()
    },
  )

  it.each(["1", "true"])(
    'keeps the default height with customHeight="%s"',
    async (customHeight) => {
      const bytes = await workbookWithRows(
        `<row r="1" ht="15" customHeight="${customHeight}"><c r="A1"><v>1</v></c></row>`,
      )
      const { sheets } = await readXlsx(bytes)
      expect(sheets[0]?.rowDefs?.get(0)?.height).toBe(15)
    },
  )

  it("uses the sheet's default height when deciding which heights to keep", async () => {
    const bytes = await workbookWithRows(
      '<row r="1" ht="14"><c r="A1"><v>1</v></c></row>' +
        '<row r="2" ht="15"><c r="A2"><v>2</v></c></row>' +
        '<row r="3" ht="31"><c r="A3"><v>3</v></c></row>',
      '<sheetFormatPr defaultRowHeight="14"/>',
    )
    const { sheets } = await readXlsx(bytes)
    expect(sheets[0]?.rowDefs).toEqual(
      new Map([
        [1, { height: 15 }],
        [2, { height: 31 }],
      ]),
    )
  })

  it.each(["0", "false"])('reads ht with customHeight="%s"', async (customHeight) => {
    const bytes = await workbookWithRows(
      `<row r="2" ht="26" customHeight="${customHeight}"><c r="A2"><v>1</v></c></row>`,
    )
    const { sheets } = await readXlsx(bytes)
    expect(sheets[0]?.rowDefs?.get(1)?.height).toBe(26)
  })

  it("preserves ht without customHeight through openXlsx and saveXlsx", async () => {
    const bytes = await workbookWithRows(AUTO_HEIGHT_ROW)
    const saved = await saveXlsx(await openXlsx(bytes))
    const xml = new TextDecoder().decode(await new ZipReader(saved).extract(SHEET_PATH))
    expect(xml).toMatch(/<row\b(?=[^>]* r="1")(?=[^>]* ht="31")[^>]*>/)

    const { sheets } = await readXlsx(saved)
    expect(sheets[0]?.rowDefs?.get(0)?.height).toBe(31)
  })

  it("reads zero height without customHeight", async () => {
    const bytes = await workbookWithRows('<row r="1" ht="0"><c r="A1"><v>1</v></c></row>')
    const { sheets } = await readXlsx(bytes)
    expect(sheets[0]?.rowDefs?.get(0)?.height).toBe(0)
  })

  it.each(["", "   ", "abc", "-5", "1e999"])('ignores invalid ht="%s"', async (height) => {
    const bytes = await workbookWithRows(
      `<row r="1" ht="${height}" customHeight="1"><c r="A1"><v>1</v></c></row>`,
    )
    const { sheets } = await readXlsx(bytes)
    expect(sheets[0]?.rowDefs?.get(0)?.height).toBeUndefined()
  })

  it("reads a manually set height", async () => {
    const bytes = await workbookWithRows(
      '<row r="1" ht="42" customHeight="1"><c r="A1"><v>1</v></c></row>',
    )
    const { sheets } = await readXlsx(bytes)
    expect(sheets[0]?.rowDefs?.get(0)?.height).toBe(42)
  })

  it("keeps a cell-less row with ht out of the streamed rows and buffered bounds", async () => {
    const bytes = await workbookWithRows(
      '<row r="1"><c r="A1"><v>1</v></c></row><row r="2" ht="26"/>',
    )
    const indexes: number[] = []
    for await (const row of streamXlsxRows(bytes)) indexes.push(row.index)

    const { sheets } = await readXlsx(bytes)
    expect(indexes).toEqual([0])
    expect(sheets[0]?.rows).toEqual([[1]])
  })
})
