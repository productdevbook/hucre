import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { streamOdsRows } from "../src/ods/stream"
import { writeOds } from "../src/ods/writer"
import { OdsStreamWriter } from "../src/ods/incremental-writer"
import { writeOdsStream } from "../src/ods/stream-writer"
import { inheritStyle } from "../src/ods/style-reader"
import { pointsFromLength } from "../src/ods/units"
import { parseXml } from "../src/xml/parser"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { CellStyle, WriteOptions } from "../src/_types"

const NS = [
  ["office", "urn:oasis:names:tc:opendocument:xmlns:office:1.0"],
  ["table", "urn:oasis:names:tc:opendocument:xmlns:table:1.0"],
  ["text", "urn:oasis:names:tc:opendocument:xmlns:text:1.0"],
  ["style", "urn:oasis:names:tc:opendocument:xmlns:style:1.0"],
  ["fo", "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"],
  ["number", "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"],
  ["svg", "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"],
]
  .map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
  .join(" ")

async function ods(body: string, automatic = "", common?: string, fonts = "") {
  const zip = new ZipWriter()
  const add = (path: string, text: string) => zip.add(path, new TextEncoder().encode(text))
  add("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
  add(
    "content.xml",
    `<office:document-content ${NS}><office:font-face-decls>${fonts}</office:font-face-decls>` +
      `<office:automatic-styles>${automatic}</office:automatic-styles>` +
      `<office:body><office:spreadsheet>${body}</office:spreadsheet></office:body></office:document-content>`,
  )
  if (common !== undefined) {
    add(
      "styles.xml",
      `<office:document-styles ${NS}><office:styles>${common}</office:styles></office:document-styles>`,
    )
  }
  return zip.build()
}

const cell = (text: string, style?: string) =>
  `<table:table-cell${style ? ` table:style-name="${style}"` : ""} office:value-type="string"><text:p>${text}</text:p></table:table-cell>`

const style = (name: string, family: string, props: string, extra = "") =>
  `<style:style style:name="${name}" style:family="${family}" ${extra}>${props}</style:style>`

const LAYOUT =
  style("co1", "table-column", '<style:table-column-properties style:column-width="1in"/>') +
  style("co2", "table-column", '<style:table-column-properties style:column-width="2.54cm"/>') +
  style(
    "auto",
    "table-row",
    '<style:table-row-properties style:row-height="0.452cm" style:use-optimal-row-height="true"/>',
  ) +
  style(
    "tall",
    "table-row",
    '<style:table-row-properties style:row-height="0.5in" style:use-optimal-row-height="false"/>',
  ) +
  style("off", "table", '<style:table-properties table:display="false"/>')

describe("column, row and sheet layout", () => {
  const body =
    '<table:table table:name="A">' +
    "<table:table-header-columns>" +
    '<table:table-column table:style-name="co1"/>' +
    "</table:table-header-columns>" +
    '<table:table-column table:style-name="co2" table:visibility="collapse"/>' +
    // Calc pads the grid to its last column and row.
    '<table:table-column table:style-name="co1" table:number-columns-repeated="16382"/>' +
    `<table:table-row table:style-name="tall">${cell("a")}${cell("b")}${cell("c")}</table:table-row>` +
    `<table:table-row table:style-name="auto" table:visibility="filter">${cell("d")}</table:table-row>` +
    '<table:table-row table:style-name="auto" table:number-rows-repeated="1048573"><table:table-cell table:number-columns-repeated="16384"/></table:table-row>' +
    `<table:table-row table:style-name="auto">${cell("z")}</table:table-row>` +
    "</table:table>" +
    '<table:table table:name="B" table:style-name="off"><table:table-column/>' +
    `<table:table-row>${cell("x")}</table:table-row></table:table>`

  it("is read in the model's units, without readStyles", async () => {
    const wb = await readOds(await ods(body, LAYOUT), { maxRows: 10, maxTotalCells: 1000 })
    const [a, b] = wb.sheets
    // 1in is 96px: (96 - 5) / 7 characters. 2.54cm is the same inch.
    expect(a!.columns).toEqual([{ width: 13 }, { width: 13, hidden: true }, { width: 13 }])
    expect([...a!.rowDefs!]).toEqual([
      [0, { height: 36 }],
      [1, { hidden: true }],
    ])
    expect(a!.hidden).toBeUndefined()
    expect(b!.hidden).toBe(true)
  })

  it("does not expand a hidden run that reaches the end of the grid", async () => {
    const bytes = await ods(
      '<table:table table:name="A"><table:table-column table:number-columns-repeated="1e12" table:visibility="collapse"/>' +
        `<table:table-row>${cell("a")}</table:table-row>` +
        '<table:table-row table:visibility="collapse" table:number-rows-repeated="1e12"><table:table-cell/></table:table-row>' +
        "</table:table>",
    )
    const sheet = (await readOds(bytes)).sheets[0]!
    expect(sheet.rows).toEqual([["a"]])
    expect(sheet.rowDefs!.size).toBe(65_536)
    expect(sheet.columns).toHaveLength(16_384)

    const rows = await Array.fromAsync(streamOdsRows(bytes))
    expect(rows.map((row) => row.values)).toEqual([["a"]])
  })

  it("is written as ODF columns, rows and table styles", async () => {
    const options: WriteOptions = {
      sheets: [
        {
          name: "A",
          rows: [["a", "b"]],
          columns: [{ width: 13 }, { hidden: true }, {}, { width: 13 }],
          rowDefs: new Map([
            [0, { height: 36 }],
            [2, { hidden: true }],
            [1_000_000, { height: 36, hidden: true }],
          ]),
        },
        { name: "B", rows: [[1]], hidden: true },
        { name: "C", rows: [[1]], veryHidden: true },
      ],
    }
    const bytes = await writeOds(options)
    const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
    expect(xml).toContain('style:column-width="1.0000in"')
    expect(xml).toContain('style:row-height="36pt" style:use-optimal-row-height="false"')
    expect(xml).toContain('table:number-rows-repeated="999997"')
    expect(xml.length).toBeLessThan(4000)

    const wb = await readOds(bytes)
    expect(wb.sheets[0]!.columns).toEqual([{ width: 13 }, { hidden: true }, {}, { width: 13 }])
    expect([...wb.sheets[0]!.rowDefs!]).toEqual([
      [0, { height: 36 }],
      [2, { hidden: true }],
      [1_000_000, { height: 36, hidden: true }],
    ])
    expect(wb.sheets.map((sheet) => sheet.hidden)).toEqual([undefined, true, true])
  })

  it("takes columnRanges, with columns winning", async () => {
    const bytes = await writeOds({
      sheets: [
        {
          name: "A",
          rows: [[1, 2, 3]],
          columnRanges: [{ start: 0, end: 2, width: 13 }],
          columns: [{ width: 27 }],
        },
      ],
    })
    expect((await readOds(bytes)).sheets[0]!.columns).toEqual([
      { width: 27 },
      { width: 13 },
      { width: 13 },
    ])
  })
})

describe("cell style facets", () => {
  it("reads them from independently written ODF", async () => {
    const props =
      '<style:table-cell-properties fo:border="0.06pt solid #000000" fo:border-top="2.5pt double #ff0000" ' +
      'fo:border-left="none" style:diagonal-bl-tr="1.76pt dash-dot #0000ff" fo:wrap-option="wrap" ' +
      'style:vertical-align="middle" style:text-align-source="fix"/>' +
      '<style:paragraph-properties fo:text-align="end"/>' +
      '<style:text-properties style:font-name="F1" style:text-underline-style="solid" ' +
      'style:text-underline-type="double" style:text-line-through-style="solid"/>'
    const bytes = await ods(
      `<table:table table:name="A"><table:table-column/><table:table-row>${cell("a", "ce1")}</table:table-row></table:table>`,
      style("ce1", "table-cell", props),
      undefined,
      '<style:font-face style:name="F1" svg:font-family="&apos;Courier New&apos;"/>',
    )
    const wb = await readOds(bytes, { readStyles: true })
    const hair = { style: "hair", color: { rgb: "000000" } }
    expect(wb.sheets[0]!.cells!.get("0,0")!.style).toEqual({
      font: { name: "Courier New", underline: "double", strikethrough: true },
      border: {
        top: { style: "double", color: { rgb: "FF0000" } },
        right: hair,
        bottom: hair,
        diagonal: { style: "mediumDashDot", color: { rgb: "0000FF" } },
        diagonalUp: true,
      },
      alignment: { horizontal: "right", vertical: "center", wrapText: true },
    })
  })

  const full: CellStyle = {
    font: { name: "Courier New", underline: "double", strikethrough: true },
    border: {
      top: { style: "thick", color: { rgb: "FF0000" } },
      bottom: { style: "double", color: { rgb: "000000" } },
      diagonal: { style: "dashDotDot", color: { rgb: "000000" } },
      diagonalDown: true,
    },
    alignment: { horizontal: "fill", vertical: "top", wrapText: true },
    numFmt: "0.00",
  }

  it("round-trips through both styled writers", async () => {
    const buffered = await writeOds({
      sheets: [{ name: "A", rows: [[1]], cells: new Map([["0,0", { style: full }]]) }],
    })
    const incremental = new OdsStreamWriter({ name: "A" })
    incremental.addRow([{ value: 1, style: full }])
    for (const bytes of [buffered, await incremental.finish()]) {
      const wb = await readOds(bytes, { readStyles: true })
      expect(wb.sheets[0]!.cells!.get("0,0")!.style).toEqual(full)
    }
  })

  it("drops the alpha byte of an OOXML colour", async () => {
    const bytes = await writeOds({
      sheets: [
        {
          name: "A",
          rows: [[1]],
          cells: new Map([["0,0", { style: { font: { color: { rgb: "FFFF0000" } } } }]]),
        },
      ],
    })
    const wb = await readOds(bytes, { readStyles: true })
    expect(wb.sheets[0]!.cells!.get("0,0")!.style!.font!.color).toEqual({ rgb: "FF0000" })
  })
})

describe("parent style chains", () => {
  const number = (name: string, places: number) =>
    `<number:number-style style:name="${name}"><number:number number:decimal-places="${places}" number:min-integer-digits="1"/></number:number-style>`
  const parent = (name: string) => `style:parent-style-name="${name}"`

  const common =
    number("N1", 1) +
    number("N3", 3) +
    style(
      "Base",
      "table-cell",
      '<style:table-cell-properties fo:border="0.74pt solid #000000"/><style:text-properties fo:font-weight="bold" fo:font-style="italic" style:text-underline-style="solid"/>',
      'style:data-style-name="N1"',
    ) +
    style(
      "Middle",
      "table-cell",
      '<style:text-properties fo:font-weight="normal"/>',
      parent("Base"),
    ) +
    style(
      "LoopA",
      "table-cell",
      '<style:text-properties fo:font-weight="bold"/>',
      parent("LoopB"),
    ) +
    style("LoopB", "table-cell", "", parent("LoopA"))

  it("applies grandparent, parent and child, child winning", async () => {
    const automatic =
      style(
        "child",
        "table-cell",
        '<style:table-cell-properties fo:border-left="none"/><style:text-properties style:text-underline-style="none"/>',
        `${parent("Middle")} style:data-style-name="N3"`,
      ) +
      style("plain", "table-cell", "", parent("Middle")) +
      style("loop", "table-cell", "", parent("LoopA"))
    const bytes = await ods(
      `<table:table table:name="A"><table:table-column table:number-columns-repeated="3"/><table:table-row>${cell("a", "child")}${cell("b", "plain")}${cell("c", "loop")}</table:table-row></table:table>`,
      automatic,
      common,
    )
    const cells = (await readOds(bytes, { readStyles: true })).sheets[0]!.cells!
    const thin = { style: "thin", color: { rgb: "000000" } }
    expect(cells.get("0,0")!.style).toEqual({
      font: { italic: true },
      border: { top: thin, right: thin, bottom: thin },
      numFmt: "0.000",
    })
    expect(cells.get("0,1")!.style).toEqual({
      font: { italic: true, underline: true },
      border: { top: thin, right: thin, bottom: thin, left: thin },
      numFmt: "0.0",
    })
    expect(cells.get("0,2")!.style).toEqual({ font: { bold: true } })
  })

  it("survives a very long chain", async () => {
    let chain = style("s0", "table-cell", '<style:text-properties fo:font-style="italic"/>')
    for (let i = 1; i < 20_000; i++) chain += style(`s${i}`, "table-cell", "", parent(`s${i - 1}`))
    const bytes = await ods(
      `<table:table table:name="A"><table:table-column/><table:table-row>${cell("a", "s19999")}</table:table-row></table:table>`,
      "",
      chain,
    )
    const cells = (await readOds(bytes, { readStyles: true })).sheets[0]!.cells!
    expect(cells.get("0,0")!.style).toEqual({ font: { italic: true } })
  })
})

describe("hostile and unusual input", () => {
  const table = (inside: string, attrs = "", name = "A") =>
    `<table:table table:name="${name}" ${attrs}>${inside}</table:table>`
  const row = (inside: string, attrs = "") =>
    `<table:table-row ${attrs}>${inside}</table:table-row>`
  const column = (attrs = "") => `<table:table-column ${attrs}/>`

  it("bounds the length of a measure", () => {
    expect(pointsFromLength("12.pt")).toBe(12)
    expect(pointsFromLength(".5in")).toBe(36)
    expect(pointsFromLength(`${"1".repeat(100)}pt`)).toBeUndefined()
  })

  it("bounds rowDefs and columns across the whole workbook", async () => {
    const hidden = 'table:visibility="collapse"'
    const sheets = Array.from({ length: 20 }, (_, i) =>
      table(
        column(`${hidden} table:number-columns-repeated="16384"`) +
          row("<table:table-cell/>", `${hidden} table:number-rows-repeated="65536"`),
        "",
        `S${i}`,
      ),
    )
    const wb = await readOds(await ods(sheets.join("")), { maxTotalCells: 1 })
    const total = (count: (sheet: (typeof wb.sheets)[number]) => number) =>
      wb.sheets.reduce((sum, sheet) => sum + count(sheet), 0)
    expect(total((sheet) => sheet.rowDefs?.size ?? 0)).toBe(65_536)
    expect(total((sheet) => sheet.columns?.length ?? 0)).toBe(65_536)
  })

  it("inherits only the attributes it reads", () => {
    const el = parseXml(
      '<style:style xmlns:style="s" xmlns:fo="f" xmlns:x="x"><style:text-properties fo:color="#000000" x:a="1"/>' +
        '<style:table-cell-properties x:b="1"/><style:paragraph-properties x:c="1"/></style:style>',
    )
    expect(inheritStyle(undefined, el)).toEqual({
      text: { "fo:color": "#000000" },
      cell: {},
      paragraph: {},
    })
  })

  it("keeps layout styles of different families apart", async () => {
    const same =
      style("L", "table", '<style:table-properties table:display="false"/>') +
      style("L", "table-column", '<style:table-column-properties style:column-width="1in"/>') +
      style("L", "table-row", '<style:table-row-properties style:row-height="21pt"/>')
    const bytes = await ods(
      table(
        column('table:style-name="L"') + row(cell("a"), 'table:style-name="L"'),
        'table:style-name="L"',
      ),
      same,
    )
    const sheet = (await readOds(bytes)).sheets[0]!
    expect(sheet.hidden).toBe(true)
    expect(sheet.columns).toEqual([{ width: 13 }])
    expect([...sheet.rowDefs!]).toEqual([[0, { height: 21 }]])
  })

  it("loads a layout style from styles.xml only when content.xml lacks it", async () => {
    const common = style(
      "C",
      "table-column",
      '<style:table-column-properties style:column-width="1in"/>',
    )
    const body = table(column('table:style-name="C"') + row(cell("a")))
    const wb = await readOds(await ods(body, "", common))
    expect(wb.sheets[0]!.columns).toEqual([{ width: 13 }])

    // Unparseable, so reading it at all would throw.
    const unused = await readOds(await ods(body, common, "<broken"))
    expect(unused.sheets[0]!.columns).toEqual([{ width: 13 }])
  })

  it("reads a font size in picas", async () => {
    const bytes = await ods(
      table(column() + row(cell("a", "s"))),
      style("s", "table-cell", '<style:text-properties fo:font-size="1pc"/>'),
    )
    const wb = await readOds(bytes, { readStyles: true })
    expect(wb.sheets[0]!.cells!.get("0,0")!.style!.font!.size).toBe(12)
  })

  it("gives every cell its own style facets", async () => {
    const own: CellStyle = {
      font: { bold: true, color: { rgb: "000000" } },
      fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "123456" } },
      border: { top: { style: "thin", color: { rgb: "000000" } } },
      alignment: { wrapText: true },
    }
    const bytes = await writeOds({
      sheets: [
        {
          name: "A",
          rows: [[1, 2]],
          cells: new Map([
            ["0,0", { style: own }],
            ["0,1", { style: own }],
          ]),
        },
      ],
    })
    const cells = (await readOds(bytes, { readStyles: true })).sheets[0]!.cells!
    const first = cells.get("0,0")!.style!
    first.font!.color!.rgb = "FFFFFF"
    first.border!.top!.color!.rgb = "FFFFFF"
    first.alignment!.wrapText = false
    if (first.fill!.type === "pattern") first.fill!.fgColor!.rgb = "FFFFFF"
    expect(cells.get("0,1")!.style).toEqual(own)
  })

  it("does not escape a font name twice", async () => {
    let cells = new Map([["0,0", { style: { font: { name: "A&B <Sans>" } } }]])
    for (let i = 0; i < 2; i++) {
      const bytes = await writeOds({ sheets: [{ name: "A", rows: [[1]], cells }] })
      cells = (await readOds(bytes, { readStyles: true })).sheets[0]!.cells! as typeof cells
    }
    expect(cells.get("0,0")!.style!.font!.name).toBe("A&B <Sans>")
  })

  it("gives columns precedence over columnRanges, as the XLSX writer does", async () => {
    const bytes = await writeOds({
      sheets: [
        {
          name: "A",
          rows: [[1, 2]],
          columnRanges: [
            { start: 0, end: 1, width: 13, hidden: true },
            { start: 1, end: 2, width: 27 },
          ],
          columns: [{ width: 9, hidden: false }],
        },
      ],
    })
    expect((await readOds(bytes)).sheets[0]!.columns).toEqual([
      { width: 9 },
      { width: 13, hidden: true },
      { width: 27 },
    ])
  })

  it("declares a column and a row once a table has either", async () => {
    const content = async (bytes: Uint8Array) =>
      new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
    const stream = async (source: ReadableStream<Uint8Array>) =>
      new Uint8Array(await new Response(source).arrayBuffer())
    const documents = [
      await writeOds({ sheets: [{ name: "A", rowDefs: new Map([[0, { height: 17 }]]) }] }),
      await writeOds({ sheets: [{ name: "A", columns: [{ width: 13 }] }] }),
      await stream(writeOdsStream([], { columns: [{ width: 13 }] })),
      await stream(writeOdsStream([[]])),
      await stream(writeOdsStream([["a"]])),
    ]
    for (const bytes of documents) {
      const xml = await content(bytes)
      expect(xml).toContain("<table:table-column")
      expect(xml).toMatch(/<table:table-row[^>]*><table:table-cell/)
    }
  })
})
