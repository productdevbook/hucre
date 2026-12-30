import { readFileSync } from "node:fs"
import { describe, expect, it } from "vitest"
import {
  cloneSheet,
  deleteColumns,
  deleteRows,
  insertColumns,
  insertRows,
  moveSheet,
  openXlsx,
  saveXlsx,
  writeXlsx,
  type RoundtripWorkbook,
  type SheetChart,
} from "../src/index"
import { ROUNDTRIP_STATE } from "../src/xlsx/roundtrip"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const part = "xl/charts/chart1.xml"
const read = async (bytes: Uint8Array, path = part) =>
  decoder.decode(await new ZipReader(bytes).extract(path))

const hosted: SheetChart = {
  type: "line",
  anchor: { from: { row: 5, col: 2 }, to: { row: 15, col: 8 } },
  series: [{ values: "Data!A2:A4" }],
}

/** The chart Excel wrote for the chart sheet fixture, hosted on a worksheet. */
async function workbook(kind = "c:lineChart", change = (chart: string) => chart, host = "Data") {
  const fixture = new Uint8Array(
    readFileSync(new URL("fixtures/excel-chartsheet.xlsx", import.meta.url)),
  )
  const chart = change((await read(fixture)).replaceAll("c:lineChart", kind))
  const source = new ZipReader(
    await writeXlsx({
      sheets: [
        {
          name: "Data",
          rows: [
            ["x", "y"],
            [1, 10],
            [2, 20],
            [3, 15],
          ],
          charts: host === "Data" ? [hosted] : [],
        },
        { name: "Other", rows: [], charts: host === "Other" ? [hosted] : [] },
      ],
    }),
  )
  const zip = new ZipWriter()
  for (const path of source.entries())
    zip.add(path, path === part ? encoder.encode(chart) : await source.extract(path))
  return { bytes: await zip.build(), chart }
}

async function save(book: RoundtripWorkbook) {
  const bytes = await saveXlsx(book)
  await validatePackage(bytes)
  return bytes
}

describe("a preserved chart under sheet operations", () => {
  it.each<[string, (book: RoundtripWorkbook) => void]>([
    ["moveSheet", (b) => moveSheet(b, 1, 0)],
    ["a sheet rename", (b) => (b.sheets[0].name = "Renamed")],
    ["an edit of the cells it shows", (b) => (b.sheets[0].rows[1][0] = 9)],
    ["a move of other cells", (b) => insertColumns(b.sheets[0], 4, 2)],
  ])("keeps its bytes through %s", async (_, change) => {
    const { bytes, chart } = await workbook()
    const book = await openXlsx(bytes)
    change(book)
    expect(await read(await save(book))).toBe(chart)
  })

  type Formulas = [name1: string, values1: string, name2: string, values2: string]
  const opened: Formulas = ["$A$1", "$A$2:$A$4", "$B$1", "$B$2:$B$4"]

  /** The original XML with those formulas replaced, without the caches listed. */
  function expected(chart: string, formulas: Formulas, uncached: number[] = []) {
    let index = 0
    return (
      chart
        // The declaration's line break is not part of the tree.
        .replace(/\?>\s+</, "?><")
        .replace(/<c:f>[^<]*<\/c:f>(<c:(str|num)Cache>.*?<\/c:\2Cache>)/g, (_, cache: string) => {
          const i = index++
          const formula = formulas[i] === "#REF!" ? "#REF!" : "Data!" + formulas[i]
          return `<c:f>${formula}</c:f>${uncached.includes(i) ? "" : cache}`
        })
    )
  }

  it.each<[string, (book: RoundtripWorkbook) => void, Formulas, number[]]>([
    [
      "insertRows above",
      (b) => insertRows(b.sheets[0], 0, 2),
      ["$A$3", "$A$4:$A$6", "$B$3", "$B$4:$B$6"],
      [],
    ],
    [
      "insertRows inside",
      (b) => insertRows(b.sheets[0], 2, 1),
      ["$A$1", "$A$2:$A$5", "$B$1", "$B$2:$B$5"],
      [1, 3],
    ],
    [
      "deleteRows of the header",
      (b) => deleteRows(b.sheets[0], 0, 1),
      ["#REF!", "$A$1:$A$3", "#REF!", "$B$1:$B$3"],
      [0, 2],
    ],
    [
      "insertColumns",
      (b) => insertColumns(b.sheets[0], 0, 2),
      ["$C$1", "$C$2:$C$4", "$D$1", "$D$2:$D$4"],
      [],
    ],
    [
      "deleteColumns",
      (b) => deleteColumns(b.sheets[0], 0, 1),
      ["#REF!", "#REF!", "$A$1", "$A$2:$A$4"],
      [0, 1],
    ],
    [
      "a move after its cells were edited",
      (b) => {
        b.sheets[0].rows[1][0] = 9
        insertColumns(b.sheets[0], 0, 1)
      },
      ["$B$1", "$B$2:$B$4", "$C$1", "$C$2:$C$4"],
      [1],
    ],
  ])("follows %s inside its XML", async (_, change, formulas, uncached) => {
    const { bytes, chart } = await workbook()
    expect(expected(chart, opened)).toBe(chart.replace(/\?>\s+</, "?><"))
    const book = await openXlsx(bytes)
    change(book)
    expect(await read(await save(book))).toBe(expected(chart, formulas, uncached))
  })

  const cell = (formula: string) =>
    `<c:strRef><c:f>${formula}</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>x</c:v></c:pt></c:strCache></c:strRef>`

  /** A title read from a cell, error bars and labels taken from cells. */
  function decorate(chart: string) {
    return chart
      .replace("<c:autoTitleDeleted", `<c:title><c:tx>${cell("Data!$A$1")}</c:tx></c:title>$&`)
      .replace(
        "<c:val>",
        '<c:errBars><c:errValType val="cust"/><c:plus><c:numRef><c:f>Data!$B$2:$B$4</c:f></c:numRef></c:plus></c:errBars>$&',
      )
      .replace(
        "</c:ser>",
        '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}" xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange><c15:f>Data!$A$2:$A$4</c15:f></c15:datalabelsRange></c:ext></c:extLst>$&',
      )
  }

  it("moves every formula of a chart, on whichever sheet it sits", async () => {
    const { bytes, chart } = await workbook("c:lineChart", decorate)
    const book = await openXlsx(bytes)
    expect(book.sheets[0].charts![0].formulas).toEqual([
      "Data!$A$1",
      "Data!$A$1",
      "Data!$B$2:$B$4",
      "Data!$A$2:$A$4",
      "Data!$B$1",
    ])
    insertRows(book.sheets[0], 0, 1, book)
    const moved = chart
      .replace(/\?>\s+</, "?><")
      .replace(
        /Data!\$([AB])\$(\d)(?::\$[AB]\$(\d))?/g,
        (_, col: string, from: string, to?: string) =>
          `Data!$${col}$${Number(from) + 1}` + (to ? `:$${col}$${Number(to) + 1}` : ""),
      )
    expect(await read(await save(book))).toBe(moved)
  })

  it("follows edits of another sheet given the workbook", async () => {
    const { bytes, chart } = await workbook("c:lineChart", (x) => x, "Other")
    const book = await openXlsx(bytes)
    insertColumns(book.sheets[0], 0, 1, book)
    expect(await read(await save(book))).toBe(
      expected(chart, ["$B$1", "$B$2:$B$4", "$C$1", "$C$2:$C$4"]),
    )
  })

  it("renames every formula of a cloned sheet's chart", async () => {
    const { bytes } = await workbook("c:lineChart", decorate)
    const book = await openXlsx(bytes)
    const copy = cloneSheet(book.sheets[0], "Copy")
    expect(copy.charts![0].formulas!.every((f) => f.startsWith("Copy!"))).toBe(true)
    expect(book.sheets[0].charts![0].formulas!.every((f) => f.startsWith("Data!"))).toBe(true)
  })

  for (const kind of ["c:lineChart", "c:surfaceChart"]) {
    it(`moves and relabels a ${kind} without rewriting it`, async () => {
      const { bytes, chart } = await workbook(kind)
      const book = await openXlsx(bytes)
      const target = book.sheets[0].charts![0]
      target.anchor = { from: { row: 7, col: 3, colOff: 2 }, to: { row: 20, col: 9 } }
      target.altText = 'Sales "Q1" & <Q2>'
      target.frameTitle = "Sales"
      const saved = await save(book)
      expect(await read(saved)).toBe(chart)
      const reopened = (await openXlsx(saved)).sheets[0].charts![0]
      expect(reopened.anchor).toEqual(target.anchor)
      expect(reopened.altText).toBe(target.altText)
      expect(reopened.frameTitle).toBe(target.frameTitle)
    })

    it(`repoints the series of a ${kind} inside the original XML`, async () => {
      const { bytes, chart } = await workbook(kind)
      const book = await openXlsx(bytes)
      book.sheets[0].name = "Q1 'data'"
      for (const series of book.sheets[0].charts![0].series!)
        series.valuesRef = series.valuesRef!.replace("Data!", "'Q1 ''data'''!")
      const xml = await read(await save(book))
      // The declaration's line break is not part of the tree.
      const original = chart.replace(/\?>\s+</, "?><")
      expect(xml).toBe(original.replaceAll("Data!", "'Q1 ''data'''!"))
      const reopened = await openXlsx(await save(book))
      expect(reopened.sheets[0].charts![0].series!.map((s) => s.valuesRef)).toEqual(
        book.sheets[0].charts![0].series!.map((s) => s.valuesRef),
      )
    })
  }

  it("rewrites the chart when anything else changes", async () => {
    const { bytes, chart } = await workbook()
    const book = await openXlsx(bytes)
    book.sheets[0].charts![0].title = "New"
    book.sheets[0].charts![0].anchor!.from.row = 1
    expect(await read(await save(book))).not.toBe(chart)
  })
})

it("opens a full-column chart without recording a digest of its range", async () => {
  const bytes = await writeXlsx({
    sheets: [
      { name: "S", rows: [], charts: [{ ...hosted, series: [{ values: "S!$A$1:$A$1048576" }] }] },
    ],
  })
  const book = await openXlsx(bytes)
  const view = book[ROUNDTRIP_STATE].sheetViews.get(book.sheets[0])!
  expect(view.opened!.charts[0]).not.toHaveProperty("cells")
})

it.each([
  ["a stale value", "<c:v>2</c:v>", "<c:v>42</c:v>"],
  ["a nondecimal number", "<c:v>2</c:v>", "<c:v>0x2</c:v>"],
  ["two values", "<c:v>2</c:v>", "<c:v>2</c:v><c:v>9</c:v>"],
  ["two counts", '<c:ptCount val="3"/>', '<c:ptCount val="3"/><c:ptCount val="4"/>'],
  ["a wrong count", '<c:ptCount val="3"/>', '<c:ptCount val="4"/>'],
  ["a duplicate point", '<c:pt idx="1">', '<c:pt idx="0">'],
  ["a stale label", "<c:v>x</c:v>", "<c:v>X</c:v>"],
])("drops a cache containing %s even when the cells move unchanged", async (_, from, to) => {
  const { bytes } = await workbook("c:lineChart", (xml) => xml.replace(from, to))
  const book = await openXlsx(bytes)
  insertRows(book.sheets[0], 0, 1)
  const saved = await read(await save(book))
  expect(saved).toContain(
    from.includes(">x<")
      ? "<c:f>Data!$A$2</c:f></c:strRef>"
      : "<c:f>Data!$A$3:$A$5</c:f></c:numRef>",
  )
  expect(saved.match(/<c:(str|num)Cache>/g)).toHaveLength(3)
})

it.each([false, true])(
  "checks repointed caches against dates, missing points and formulas (sparse %s)",
  async (sparse) => {
    const { bytes } = await workbook("c:lineChart", (xml) =>
      xml
        .replace("<c:v>1</c:v>", "<c:v>1.0</c:v>")
        .replace('<c:pt idx="1"><c:v>2</c:v></c:pt>', ""),
    )
    const book = await openXlsx(bytes, { sparse })
    book.dateSystem = "1904"
    const target = book.sheets[1]
    const date = new Date(Date.UTC(1904, 0, 2))
    if (sparse) target.cells = new Map([["0,0", { value: date, type: "date" }]])
    else target.rows = [[date]]
    target.cells ??= new Map()
    target.cells.set("0,2", { value: null, type: "formula", formula: "1+2", formulaResult: 3 })
    book.sheets[0].charts![0].series![0].valuesRef = "Other!A1:C1"
    expect(await read(await save(book))).toContain("<c:f>Other!A1:C1</c:f><c:numCache>")
    target.cells.set("0,1", { value: 0, type: "number" })
    expect(await read(await save(book))).not.toContain("<c:f>Other!A1:C1</c:f><c:numCache>")
  },
)

it("reserves chart sheet drawings before adding a picture and chart to the first tab", async () => {
  const bytes = new Uint8Array(
    readFileSync(new URL("fixtures/excel-chartsheet.xlsx", import.meta.url)),
  )
  const book = await openXlsx(bytes)
  moveSheet(book, 1, 0)
  const sheet = book.sheets[0]
  sheet.images = [{ data: new Uint8Array([1]), type: "png", anchor: hosted.anchor }]
  sheet.charts = [
    {
      kinds: ["line"],
      seriesCount: 1,
      anchor: hosted.anchor,
      series: [{ kind: "line", index: 0, valuesRef: "Data!A2:A4" }],
    },
  ]
  const saved = await save(book)
  expect(await read(saved)).toBe(await read(bytes))
  const drawing = "xl/drawings/drawing1.xml"
  expect(await read(saved, drawing)).toBe(await read(bytes, drawing))
  const reopened = await openXlsx(saved)
  expect(reopened.sheets[0].images).toHaveLength(1)
  expect(reopened.sheets[0].charts).toHaveLength(1)
  expect(reopened.sheets[1].kind).toBe("chartsheet")
})

it("keeps the chart sheet's media and legacy parts separate from new worksheet notes", async () => {
  const bytes = new Uint8Array(
    readFileSync(new URL("fixtures/excel-chartsheet.xlsx", import.meta.url)),
  )
  const input = new ZipReader(bytes)
  const zip = new ZipWriter()
  const parts = [
    ["comments", "comments1.xml", "<comments/>"],
    ["vmlDrawing", "drawings/vmlDrawing1.vml", "<xml/>"],
    ["image", "media/image1.png", "original"],
  ]
  const links = parts
    .map(
      ([kind, path]) =>
        `<Relationship Id="${kind}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}" Target="../${path}"/>`,
    )
    .join("")
  for (const path of input.entries()) {
    if (path === "xl/chartsheets/_rels/sheet1.xml.rels")
      zip.add(
        path,
        encoder.encode(
          (await read(bytes, path)).replace("</Relationships>", links + "</Relationships>"),
        ),
      )
    else zip.add(path, await input.extract(path))
  }
  for (const [, path, body] of parts) zip.add("xl/" + path, encoder.encode(body))
  const book = await openXlsx(await zip.build())
  moveSheet(book, 1, 0)
  const sheet = book.sheets[0]
  sheet.cells ??= new Map()
  sheet.cells.set("0,0", { type: "string", value: "x", comment: { text: "new" } })
  sheet.backgroundImage = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])
  const saved = await save(book)
  for (const [, path, body] of parts) expect(await read(saved, "xl/" + path)).toBe(body)
  expect((await openXlsx(saved)).sheets[0].cells!.get("0,0")!.comment?.text).toBe("new")
})

it("checks each level of a repointed category cache as text", async () => {
  const level = (a: string, b: string) =>
    `<c:lvl><c:pt idx="0"><c:v>${a}</c:v></c:pt><c:pt idx="2"><c:v>${b}</c:v></c:pt></c:lvl>`
  const cache = `<c:multiLvlStrCache><c:ptCount val="3"/>${level("1", "3")}${level("A", "B")}</c:multiLvlStrCache>`
  const { bytes } = await workbook("c:lineChart", (xml) =>
    xml.replace(
      "<c:val>",
      `<c:cat><c:multiLvlStrRef><c:f>Data!A2:B4</c:f>${cache}</c:multiLvlStrRef></c:cat>$&`,
    ),
  )
  const book = await openXlsx(bytes)
  const chart = book.sheets[0].charts![0]
  const index = chart.formulas!.indexOf("Data!A2:B4")
  expect(index).toBeGreaterThanOrEqual(0)
  chart.formulas![index] = "Other!A1:B3"
  const other = book.sheets[1]
  other.rows = [["A", "1"], [], ["B", "3"]]
  expect(await read(await save(book))).toContain(cache)
  other.rows[2][1] = 3
  expect(await read(await save(book))).not.toContain("multiLvlStrCache")
})

it("checks a million missing points within the used extent of the destination", async () => {
  const cache = '<c:numCache><c:ptCount val="1048576"/></c:numCache>'
  const { bytes } = await workbook("c:lineChart", (xml) =>
    xml.replace(/<c:numCache>.*?<\/c:numCache>/, cache),
  )
  const book = await openXlsx(bytes)
  book.sheets[0].charts![0].series![0].valuesRef = "Other!A1:A1048576"
  const other = book.sheets[1]
  other.rows = new Proxy(other.rows, {
    get(rows, key, receiver) {
      if (typeof key === "string" && Number(key) >= rows.length)
        throw new Error("read beyond the used rows")
      return Reflect.get(rows, key, receiver)
    },
  })
  expect(await read(await save(book))).toContain(cache)
  other.rows = [[1]]
  expect(await read(await save(book))).not.toContain(cache)
})
