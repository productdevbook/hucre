import { describe, expect, it } from "vitest"
import { readFileSync } from "node:fs"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { cloneSheet, copyRange, replaceCells } from "../src/sheet-ops"
import { toWriteOptions } from "../src/write-model"
import type { Cell, CellValue, Workbook, WriteSheet } from "../src/_types"

const FIXTURE = "test/fixtures/third-party/libreoffice-basic.ods"
const day = new Date("2026-03-04T00:00:00Z")
const style = { font: { bold: true } }

async function styledBook(): Promise<Workbook> {
  const cell = (value: CellValue, extra: Partial<Cell> = {}) => ({ value, style, ...extra })
  const bytes = await writeOds({
    sheets: [
      {
        name: "S",
        rows: [["text", day, "clear", "link", 2, "kept"]],
        cells: new Map([
          ["0,0", cell("text")],
          ["0,1", cell(day)],
          ["0,2", cell("clear")],
          ["0,3", cell("link", { hyperlink: { target: "https://example.com" } })],
          ["0,4", cell(2, { formula: "1+1" })],
          ["0,5", cell("kept")],
        ]),
      },
    ],
  })
  return readOds(bytes, { readStyles: true })
}

const paths = {
  writeOds: (book: Workbook) => writeOds({ sheets: book.sheets as WriteSheet[] }),
  toWriteOptions: (book: Workbook) => writeOds(toWriteOptions(book)),
  cloneSheet: (book: Workbook) =>
    writeOds({ sheets: [cloneSheet(book.sheets[0]!, "S") as WriteSheet] }),
}

describe.each(Object.entries(paths))("editing a styled ODS book, saved by %s", (_, save) => {
  const reopen = async (book: Workbook) =>
    (await readOds(await save(book), { readStyles: true })).sheets[0]!

  it("keeps edits made to rows only", async () => {
    const book = await styledBook()
    const later = new Date("2027-01-02T00:00:00Z")
    book.sheets[0]!.rows[0] = ["new", later, null, "renamed", 99, "kept"]
    const sheet = await reopen(book)
    // The formula keeps its entry: its row value is only the cached result.
    expect(sheet.rows[0]).toEqual(["new", later, null, "renamed", 2, "kept"])
    expect(sheet.cells!.get("0,0")!.style).toEqual(style)
    expect(sheet.cells!.get("0,3")!.hyperlink!.target).toBe("https://example.com")
    expect(sheet.cells!.get("0,4")!.formula).toBe("1+1")
  })

  it("lets an edited cells entry win", async () => {
    const book = await styledBook()
    const sheet = book.sheets[0]!
    const set = (key: string, value: CellValue) => (sheet.cells!.get(key)!.value = value)
    set("0,0", "from cell")
    set("0,1", null)
    set("0,3", "relabelled")
    sheet.rows[0]![0] = "from row"
    sheet.cells!.get("0,2")!.richText = [{ text: "rich" }]
    sheet.cells!.get("0,4")!.formula = "2+3"
    sheet.cells!.set("0,5", { value: "replaced", type: "string" })
    const saved = await reopen(book)
    expect(saved.rows[0]).toEqual(["from cell", null, "rich", "relabelled", 2, "replaced"])
    expect(saved.cells!.get("0,4")!.formula).toBe("2+3")
  })
})

it("keeps a rows edit to a LibreOffice file's default-styled cell", async () => {
  const book = await readOds(new Uint8Array(readFileSync(FIXTURE)), { readStyles: true })
  book.sheets[0]!.rows[1]![0] = "Updated"
  const saved = await readOds(await writeOds(toWriteOptions(book)))
  expect(saved.sheets[0]!.rows[1]![0]).toBe("Updated")
})

const link = { target: "https://example.com" }

async function linked(value: CellValue) {
  const bytes = await writeOds({
    sheets: [
      { name: "S", rows: [[value, "end"]], cells: new Map([["0,0", { style, hyperlink: link }]]) },
    ],
  })
  return (await readOds(bytes, { readStyles: true })).sheets[0]!
}

const reread = async (sheet: WriteSheet) =>
  (await readOds(await writeOds({ sheets: [sheet] }))).sheets[0]!.rows[0]

it.each([42, new Date("2025-01-01T00:00:00Z"), true, "text"])(
  "clears a linked %s without bringing its text back",
  async (value) => {
    const viaRows = await linked(value)
    viaRows.rows[0]![0] = null
    expect(await reread(viaRows as WriteSheet)).toEqual([null, "end"])

    const viaCell = await linked(value)
    viaCell.cells!.get("0,0")!.value = null
    expect(await reread(viaCell as WriteSheet)).toEqual([null, "end"])
  },
)

it("drops a replaced link text from clones and copies", async () => {
  const cloned = await linked("Bob")
  replaceCells(cloned, "Bob", "Bee")
  expect(await reread(cloneSheet(cloned, "C") as WriteSheet)).toEqual(["Bee", "end"])

  const copied = await linked("Bob")
  replaceCells(copied, "Bob", "Bee")
  copyRange(copied, "A1", "B1")
  expect(await reread(copied as WriteSheet)).toEqual(["Bee", "Bee"])
})
