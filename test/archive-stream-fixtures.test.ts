import { validatePackage } from "./_xlsx-package"
import { readdirSync, readFileSync } from "node:fs"
import { join } from "node:path"
import { fileURLToPath } from "node:url"
import { crc32 as nativeCrc32 } from "node:zlib"
import { expect, it } from "vitest"
import {
  openXlsx,
  saveXlsx,
  readOds,
  writeOds,
  type Workbook,
  streamOdsRows,
  streamXlsxRows,
} from "../src/index"
import { crc32 } from "../src/zip/deflate"

// Split the archive itself, including ZIP headers and compressed payloads.
// Worksheet-level chunk tests start after these boundaries have disappeared.
const root = fileURLToPath(new URL("./fixtures/", import.meta.url))
const fixtures = readdirSync(root, { recursive: true, encoding: "utf8" }).filter((name) =>
  /\.(xlsx|ods)$/.test(name),
)

it.each(fixtures)(
  "streams the same rows from sequential and buffered input for %s",
  async (name) => {
    const data = new Uint8Array(readFileSync(join(root, name)))
    expect(crc32(data)).toBe(nativeCrc32(data))
    const rows = name.endsWith(".ods") ? streamOdsRows : streamXlsxRows
    const expected = await Array.fromAsync(rows(data))
    for (const size of [37, 4096]) {
      let offset = 0
      const input = new ReadableStream<Uint8Array>({
        pull(controller) {
          if (offset >= data.length) return controller.close()
          controller.enqueue(data.subarray(offset, offset + size))
          offset += size
        },
      })
      expect(await Array.fromAsync(rows(input)), `chunk size ${size}`).toEqual(expected)
      expect(input.locked).toBe(false)
    }
  },
)

// Compare modeled values with their original coordinates, including
// the sparse Excel sample whose full rectangle exceeds 30 million cells.
function values(book: Workbook) {
  return book.sheets.map((sheet) => ({
    name: sheet.name,
    rows: sheet.rows,
    cells: new Map(
      Array.from(sheet.cells ?? [])
        .filter(([, c]) => c.formula || !sheet.rows.length)
        .map(([key, c]) => [key, { value: c.value, formula: c.formula }]),
    ),
  }))
}

it.each(fixtures)("preserves values and formulas through a save of %s", async (name) => {
  const data = new Uint8Array(readFileSync(join(root, name)))
  if (name.endsWith(".ods")) {
    const book = await readOds(data, { readStyles: true })
    const before = structuredClone(values(book))
    const saved = await writeOds({
      sheets: book.sheets.map(({ name, rows, cells, merges }) => ({ name, rows, cells, merges })),
      namedRanges: book.namedRanges,
    })
    expect(values(await readOds(saved, { readStyles: true }))).toEqual(before)
  } else {
    const options = { sparse: name === "excel-sparse.xlsx" }
    const book = await openXlsx(data, options)
    const before = structuredClone(values(book))
    if (options.sparse) expect(before[0]!.cells.size).toBe(28)
    const saved = await saveXlsx(book)
    expect(values(await openXlsx(saved, options))).toEqual(before)
  }
})

it.each(fixtures.filter((name) => name.endsWith(".xlsx")))(
  "keeps the package connected through sheet edits in %s",
  async (name) => {
    const data = new Uint8Array(readFileSync(join(root, name)))
    const book = await openXlsx(data, { sparse: name === "excel-sparse.xlsx" })
    const owner = book.sheets[0]
    const check = async () => {
      const zip = await validatePackage(await saveXlsx(book))
      const n = book.sheets.indexOf(owner) + 1
      if (name === "excel-chartsheet.xlsx" || name === "excel-pagesetup.xlsx") {
        const printer = name === "excel-pagesetup.xlsx"
        const path = printer
          ? "xl/printerSettings/printerSettings1.bin"
          : "xl/drawings/drawing1.xml"
        expect(zip.has(path)).toBe(n !== 0)
        if (!n) return
        const decoder = new TextDecoder()
        const [dir, file] = printer ? ["worksheets", `sheet${n}`] : ["chartsheets", "sheet1"]
        const sheet = decoder.decode(await zip.extract(`xl/${dir}/${file}.xml`))
        const rels = decoder.decode(await zip.extract(`xl/${dir}/_rels/${file}.xml.rels`))
        const links = decoder.decode(await zip.extract("xl/_rels/workbook.xml.rels"))
        expect(links).toContain(`${dir}/${file}.xml`)
        expect(zip.has(`xl/worksheets/sheet${n}.xml`)).toBe(printer)
        expect(rels).toContain(path.slice(3))
        expect(sheet).toMatch(printer ? /<pageSetup [^>]*r:id=/ : /<drawing r:id=/)
      }
    }
    await check()
    book.sheets.unshift({ name: "Inserted", rows: [] })
    await check()
    book.sheets.reverse()
    await check()
    book.sheets.splice(0, book.sheets.length - 1)
    await check()
  },
)
