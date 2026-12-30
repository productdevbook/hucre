import { it, expect } from "vitest"
import { writeXlsx } from "../src/xlsx/writer"
import { writeXlsxStream, XlsxStreamWriter } from "../src/xlsx/stream-writer"
import { writeWorksheetXml, createSharedStrings } from "../src/xlsx/worksheet-writer"
import { createStylesCollector } from "../src/xlsx/styles-writer"
import { ZipReader } from "../src/zip/reader"
import { calculateColumnWidth } from "../src/xlsx/auto-width"

async function sheetData(bytes: Uint8Array) {
  const part = await new ZipReader(bytes).extract("xl/worksheets/sheet1.xml")
  return new TextDecoder().decode(part).match(/<sheetData>.*?<\/sheetData>/s)?.[0]
}

it("serializes resolved rows before reading subsequent data, including auto widths", () => {
  const strings = createSharedStrings()
  const longText = "a considerably wider override"
  const { xml, hyperlinkRelationships } = writeWorksheetXml(
    {
      name: "S",
      columns: [{ key: "name", autoWidth: true }],
      data: [
        { name: { text: "first", hyperlink: "https://first.example" } },
        {
          get name() {
            expect(strings.getAll()).toEqual(["first"])
            return "second"
          },
        },
      ],
      cells: new Map([
        ["9999,0", { value: longText, hyperlink: { target: "https://last.example" } }],
      ]),
      rowDefs: new Map([
        [20, { hidden: true }],
        [10001, { height: 32 }],
      ]),
    },
    createStylesCollector(),
    strings,
  )
  // ECMA-376 Part 1 §18.3.1.35 bounds dimension by used cells. Row
  // 10002 has a row index (§18.3.1.73) and height but contains no cell.
  expect(xml).toContain('<dimension ref="A1:A10000"/>')
  expect(xml).toContain(`width="${calculateColumnWidth([longText])}"`)
  expect(xml.match(/<row r="\d+"/g)).toEqual([
    '<row r="1"',
    '<row r="2"',
    '<row r="21"',
    '<row r="10000"',
    '<row r="10002"',
  ])
  expect(hyperlinkRelationships.map((r) => r.target)).toEqual([
    "https://first.example",
    "https://last.example",
  ])
})

it.each([true, false])(
  "encodes matching row XML across all writers (inline %s)",
  async (inlineStrings) => {
    const rows = [
      [" x ", 1.25, null, false, new Date("2025-01-01"), "#N/A", NaN],
      [],
      [true, "東京"],
    ]
    const rowDefs = new Map([
      [1, { hidden: true }],
      [2, { style: { font: { bold: true } } }],
    ])
    const batch = await writeXlsx({
      sheets: [{ name: "S", rows, rowDefs }],
      stringMode: inlineStrings ? "inline" : "shared",
    })
    const streamed = new Uint8Array(
      await new Response(
        writeXlsxStream(rows, { name: "S", rowDefs, inlineStrings }),
      ).arrayBuffer(),
    )
    const writer = new XlsxStreamWriter({ name: "S", rowDefs })
    for (const row of rows) writer.addRow(row)
    const expected = await sheetData(batch)
    expect(expected).toBeDefined()
    expect(await sheetData(streamed)).toBe(expected)
    if (!inlineStrings) expect(await sheetData(await writer.finish())).toBe(expected)
  },
)

it("writes collapsed columns and range styles consistently before row styles", async () => {
  const columns = [{ collapsed: true }]
  const columnRanges = [{ start: 1, end: 3, style: { font: { italic: true } } }]
  const rows = [[new Date("2024-01-03"), "value"]]
  const sheet = { name: "S", columns, columnRanges }
  const batch = await writeXlsx({ sheets: [{ ...sheet, rows }], stringMode: "inline" })
  const streamed = new Uint8Array(await new Response(writeXlsxStream(rows, sheet)).arrayBuffer())
  expect(await sheetData(batch)).toBe(await sheetData(streamed))
  for (const bytes of [batch, streamed]) {
    const xml = new TextDecoder().decode(
      await new ZipReader(bytes).extract("xl/worksheets/sheet1.xml"),
    )
    // ECMA-376 Part 1 §18.3.1.13 places collapsed on the column
    // range identified by min and max.
    expect(xml).toMatch(/<col min="1" max="1" [^>]*collapsed="(?:1|true)"/)
  }
})

it("rejects out-of-range overrides before extending a sparse row", () => {
  expect(() =>
    writeWorksheetXml(
      { name: "S", cells: new Map([["0,4294967295", { value: "invalid" }]]) },
      createStylesCollector(),
      createSharedStrings(),
    ),
  ).toThrow(/Column index/)
})

it.each(["-1,0", "1048576,0", "1.5,0", "1,2.7", "1,1junk", "1,2,3", "1,", ",0", "A1"])(
  "rejects invalid override key %s instead of dropping or relocating a cell",
  (key) => {
    expect(() =>
      writeWorksheetXml(
        { name: "S", cells: new Map([[key, { value: 1 }]]) },
        createStylesCollector(),
        createSharedStrings(),
      ),
    ).toThrow(/index|key/i)
  },
)

it("merges row metadata and cell overrides in row order, including out-of-order maps", () => {
  const entries = ["0,1", "2,3", "2,1", "4,0", "1048575,0"].map(
    (key, i) => [key, { value: i + 1 }] as const,
  )
  function write(items: typeof entries) {
    return writeWorksheetXml(
      {
        name: "S",
        rows: [[0]],
        cells: new Map(items),
        rowDefs: new Map([
          [4, { height: 12 }],
          [3, { hidden: true }],
          [2, { height: 10 }],
        ]),
      },
      createStylesCollector(),
      createSharedStrings(),
    ).xml
  }
  const xml = write(entries)
  expect(xml.match(/<row r="\d+"/g)).toEqual([
    '<row r="1"',
    '<row r="3"',
    '<row r="4"',
    '<row r="5"',
    '<row r="1048576"',
  ])
  expect(xml).toContain('r="B3"')
  expect(xml).toContain('r="D3"')
  expect(write([...entries].reverse())).toBe(xml)
})
