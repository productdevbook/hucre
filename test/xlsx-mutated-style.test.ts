import { describe, expect, it } from "vitest"
import type { Cell, CellStyle } from "../src/_types"
import { readXlsx } from "../src/xlsx/reader"
import { XlsxStreamWriter } from "../src/xlsx/stream-writer"
import { writeXlsx } from "../src/xlsx/writer"

const date = new Date("2026-01-01T00:00:00Z")

async function fonts(bytes: Uint8Array) {
  const sheet = (await readXlsx(bytes, { readStyles: true })).sheets[0]!
  return [...sheet.cells!.values()].map((cell) => cell.style?.font)
}

describe("a style object mutated between writes", () => {
  it.each<[string, Partial<Cell>]>([
    ["text", { value: "a" }],
    ["date", { value: date }],
    ["date formula", { value: date, formula: "DATE(2026,1,1)" }],
  ])("keeps the style each %s row had when it was added", async (_, cell) => {
    const writer = new XlsxStreamWriter({ name: "S" })
    const style: CellStyle = { font: { bold: true } }
    writer.addRow([{ ...cell, style }])
    style.font = { italic: true }
    writer.addRow([{ ...cell, style }])

    expect(await fonts(await writer.finish())).toEqual([
      expect.objectContaining({ bold: true }),
      expect.objectContaining({ italic: true }),
    ])
  })

  it("uses the current style of a date cell in a later writeXlsx call", async () => {
    const style: CellStyle = { font: { bold: true } }
    const options = { sheets: [{ name: "S", cells: new Map([["0,0", { value: date, style }]]) }] }
    await writeXlsx(options)
    style.font = { italic: true }

    const [font] = await fonts(await writeXlsx(options))
    expect(font).toEqual(expect.objectContaining({ italic: true }))
    expect(font?.bold).toBeUndefined()
  })
})
