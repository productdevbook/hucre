import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { cloneSheet } from "../src/sheet-ops"
import { toWriteOptions } from "../src/write-model"
import { readXlsx } from "../src/xlsx/reader"
import { writeXlsx } from "../src/xlsx/writer"
import type { Cell, CellValue, ReadOptions, Workbook } from "../src/_types"

const style = { font: { bold: true } }
const day = new Date("2026-03-04T00:00:00Z")
const link = { target: "https://example.com" }

async function source(): Promise<Uint8Array> {
  const cell = (extra: Partial<Cell> = {}) => ({ style, ...extra })
  return writeXlsx({
    sheets: [
      {
        name: "S",
        rows: [["text", day, "clear", "link", 2, "kept", "rich", "#N/A"]],
        cells: new Map<string, Partial<Cell>>([
          ["0,0", cell()],
          ["0,1", cell()],
          ["0,2", cell()],
          ["0,3", cell({ hyperlink: link })],
          ["0,4", cell({ formula: "1+1", formulaResult: 2 })],
          ["0,5", cell()],
          ["0,6", cell({ richText: [{ text: "ri" }, { text: "ch", font: { bold: true } }] })],
          ["0,7", cell()],
        ]),
      },
    ],
  })
}

const open = async (options: ReadOptions = { readStyles: true }) =>
  readXlsx(await source(), options)

async function save(book: Workbook): Promise<{ rows: CellValue[]; cells: Map<string, Cell> }> {
  const bytes = await writeXlsx(toWriteOptions(book))
  const sheet = (await readXlsx(bytes, { readStyles: true })).sheets[0]!
  return { rows: sheet.rows[0]!, cells: sheet.cells! }
}

describe("toWriteOptions after readXlsx with styles", () => {
  it("writes a rows edit over the copy in cells", async () => {
    const book = await open()
    const row = book.sheets[0]!.rows[0]!
    row[0] = "edited"
    ;(row[1] as Date).setUTCFullYear(2030)
    row[2] = null
    row[3] = "new link"
    row[4] = 99
    row[6] = "plain"
    row[7] = "#REF!"
    const saved = await save(book)
    expect(saved.rows).toEqual([
      "edited",
      new Date("2030-03-04T00:00:00Z"),
      null,
      "new link",
      2,
      "kept",
      "plain",
      "#REF!",
    ])
    expect(saved.cells.get("0,0")!.style!.font!.bold).toBe(true)
    expect(saved.cells.get("0,4")!.formula).toBe("1+1")
    expect(saved.cells.get("0,6")!.richText).toBeUndefined()
    expect(saved.cells.get("0,7")!.type).toBe("error")
  })

  it("keeps an edited cells entry, including a cleared one", async () => {
    const book = await open()
    const sheet = book.sheets[0]!
    sheet.cells!.get("0,0")!.value = "from cell"
    sheet.rows[0]![0] = "from row"
    sheet.cells!.get("0,2")!.value = null
    sheet.cells!.get("0,3")!.value = null
    const saved = await save(book)
    expect(saved.rows.slice(0, 4)).toEqual(["from cell", day, null, null])
  })

  it("follows copies made by sheet operations", async () => {
    const book = await open()
    const copy = cloneSheet(book.sheets[0]!, "C")
    copy.rows[0]![0] = "on the copy"
    book.sheets = [copy]
    expect((await save(book)).rows[0]).toBe("on the copy")
  })

  it("is the same rule after readXlsx without styles", async () => {
    const bytes = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [["link", "note", 2, "rich", "plain"]],
          cells: new Map<string, Partial<Cell>>([
            ["0,0", { hyperlink: { ...link, display: "link" } }],
            ["0,1", { comment: { text: "c" } }],
            ["0,2", { formula: "1+1", formulaResult: 2 }],
            ["0,3", { richText: [{ text: "rich", font: { bold: true } }] }],
          ]),
        },
      ],
    })
    const book = await readXlsx(bytes)
    const row = book.sheets[0]!.rows[0]!
    row[0] = "new link"
    row[1] = "new note"
    row[2] = 99
    row[3] = "plain now"
    const saved = await save(book)
    expect(saved.rows).toEqual(["new link", "new note", 2, "plain now", "plain"])
    expect(saved.cells.get("0,0")!.hyperlink!.target).toBe(link.target)
    expect(saved.cells.get("0,1")!.comment!.text).toBe("c")
    expect(saved.cells.get("0,2")!.formula).toBe("1+1")
    expect(saved.cells.get("0,3")?.richText).toBeUndefined()
  })

  it("is the same rule for writeOds", async () => {
    const book = await open()
    book.sheets[0]!.rows[0]![0] = "edited"
    const bytes = await writeOds(toWriteOptions(book))
    expect((await readOds(bytes)).sheets[0]!.rows[0]![0]).toBe("edited")
  })
})
