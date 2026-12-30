import { expect, it } from "vitest"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader, ZipWriter } from "../src/zip"

const path = "xl/worksheets/sheet1.xml"
const decoder = new TextDecoder()

async function fixture(columnRanges = false) {
  const zip = new ZipReader(
    await writeXlsx({
      sheets: [
        {
          name: "Data",
          rows: [[1], [2]],
          rowDefs: new Map([
            [0, { outlineLevel: 1 }],
            [1, { outlineLevel: 3 }],
          ]),
          columnRanges: [{ start: 0, end: 1, outlineLevel: 2 }],
        },
      ],
    }),
  )
  const output = new ZipWriter()
  for (const [file, bytes] of await zip.extractAll()) {
    if (file !== path) output.add(file, bytes)
    else {
      const xml = decoder
        .decode(bytes)
        .replace(
          /<sheetFormatPr[^>]*\/>/,
          '<sheetFormatPr defaultRowHeight="16" baseColWidth="10" defaultColWidth="11.5" outlineLevelRow="3" outlineLevelCol="2"/>',
        )
      output.add(file, new TextEncoder().encode(xml))
    }
  }
  return openXlsx(await output.build(), { columnRanges })
}

async function format(book: Awaited<ReturnType<typeof fixture>>) {
  const zip = new ZipReader(await saveXlsx(book))
  return decoder.decode(await zip.extract(path)).match(/<sheetFormatPr[^>]*\/>/)?.[0]
}

// ECMA-376 Part 1 §18.3.1.81 distinguishes baseColWidth from the
// default width and requires both outline maxima to match the sheet.
it("keeps the base width and both outline levels across an unrelated cell edit", async () => {
  const book = await fixture()
  book.sheets[0]!.rows[0]![0] = 42
  const tag = await format(book)
  expect(tag).toContain('baseColWidth="10"')
  expect(tag).toContain('defaultColWidth="11.5"')
  expect(tag).toContain('defaultRowHeight="16"')
  expect(tag).toContain('outlineLevelRow="3"')
  expect(tag).toContain('outlineLevelCol="2"')
})

it("derives outline levels from the edited rows and effective column ranges", async () => {
  const book = await fixture(true)
  const sheet = book.sheets[0]!
  sheet.defaultColWidth = 18
  sheet.defaultRowHeight = 24
  sheet.rowDefs!.delete(1)
  sheet.columnRanges![0]!.outlineLevel = 4
  const tag = await format(book)
  expect(tag).toContain('baseColWidth="10"')
  expect(tag).toContain('defaultColWidth="18"')
  expect(tag).toContain('defaultRowHeight="24"')
  expect(tag).toContain('outlineLevelRow="1"')
  expect(tag).toContain('outlineLevelCol="4"')
  sheet.columns = [{}, {}]
  sheet.rowDefs!.clear()
  const cleared = await format(book)
  expect(cleared).not.toContain("outlineLevel")
})
