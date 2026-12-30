import { readFileSync } from "node:fs"
import { describe, expect, it } from "vitest"
import {
  deleteColumns,
  deleteRows,
  insertColumns,
  insertRows,
  moveSheet,
  openXlsx,
  saveXlsx,
  writeXlsx,
  type RoundtripWorkbook,
} from "../src/index"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const part = "xl/charts/chart1.xml"
const read = async (bytes: Uint8Array, path = part) =>
  decoder.decode(await new ZipReader(bytes).extract(path))

/** The chart Excel wrote for the chart sheet fixture, hosted on a worksheet. */
async function workbook(kind = "c:lineChart") {
  const fixture = new Uint8Array(
    readFileSync(new URL("fixtures/excel-chartsheet.xlsx", import.meta.url)),
  )
  const chart = (await read(fixture)).replaceAll("c:lineChart", kind)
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
          charts: [
            {
              type: "line",
              anchor: { from: { row: 5, col: 2 }, to: { row: 15, col: 8 } },
              series: [{ values: "A2:A4" }],
            },
          ],
        },
        { name: "Other", rows: [] },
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
    ["insertRows", (b) => insertRows(b.sheets[0], 0, 2)],
    ["deleteRows", (b) => deleteRows(b.sheets[0], 0, 1)],
    ["insertColumns", (b) => insertColumns(b.sheets[0], 0, 2)],
    ["deleteColumns", (b) => deleteColumns(b.sheets[0], 0, 1)],
    ["moveSheet", (b) => moveSheet(b, 1, 0)],
    ["a sheet rename", (b) => (b.sheets[0].name = "Renamed")],
  ])("keeps its bytes through %s", async (_, edit) => {
    const { bytes, chart } = await workbook()
    const book = await openXlsx(bytes)
    edit(book)
    expect(await read(await save(book))).toBe(chart)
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
      expect(xml).not.toContain("<c:numCache>")
      expect(xml).toContain("<c:strCache>")
      const stripped = (text: string) => text.replace(/<c:val>.*?<\/c:val>/g, "<c:val/>")
      // The declaration's line break is not part of the tree.
      const original = stripped(chart).replace(/\?>\s+</, "?><")
      expect(stripped(xml)).toBe(original.replaceAll("Data!", "'Q1 ''data'''!"))
      expect(xml).not.toContain("Data!")
      expect(xml.match(/<c:f>[^<]*B\$2[^<]*<\/c:f>/g)).toHaveLength(1)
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
