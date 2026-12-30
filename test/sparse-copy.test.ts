import type { Cell } from "../src/_types"
import { expect, it, vi } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { InvalidArgumentError } from "../src/errors"
import { copyRange } from "../src/sheet-ops"
import { readXlsx } from "../src/xlsx/reader"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"

async function fixture() {
  const input = await writeXlsx({
    sheets: [
      {
        name: "Sparse",
        rows: [["Hello", 7, null, 9]],
        cells: new Map([
          ["0,0", { value: "Hello", richText: [{ text: "Hello", font: { bold: true } }] }],
        ]),
      },
    ],
  })
  return openXlsx(input, { sparse: true })
}

it("copies sparse cells and their formatting without inventing dense row edits", async () => {
  const book = await fixture()
  const sheet = book.sheets[0]
  copyRange(sheet, "A1:B1", "C1")
  expect(sheet.rows).toEqual([])
  const saved = (await readXlsx(await saveXlsx(book))).sheets[0]
  expect(saved.rows).toEqual([["Hello", 7, "Hello", 7]])
  expect(saved.cells?.get("0,2")?.richText?.[0].font?.bold).toBe(true)
})

it("applies overlapping sparse copies from the original values and clears holes", async () => {
  const book = await fixture()
  copyRange(book.sheets[0], "A1:C1", "B1")
  expect((await readXlsx(await saveXlsx(book))).sheets[0].rows).toEqual([["Hello", "Hello", 7]])
})

it("keeps a distant target and fully contained merges sparse", async () => {
  const {
    sheets: [sheet],
  } = await fixture()
  sheet.merges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]
  copyRange(sheet, "A1:B1", "A10001")
  expect(sheet.rows.length).toBe(0)
  expect(sheet.cells?.get("10000,1")?.value).toBe(7)
  expect(sheet.merges[1]).toEqual({ startRow: 10000, endRow: 10000, startCol: 0, endCol: 1 })
})

it("removes a stale destination merge so the ODS writer keeps both copied values", async () => {
  const sheet = {
    name: "S",
    rows: [["left", "right", "old", null]],
    merges: [{ startRow: 0, endRow: 0, startCol: 2, endCol: 3 }],
  }
  copyRange(sheet, "A1:B1", "C1")
  const saved = await readOds(await writeOds({ sheets: [sheet] }))
  expect(saved.sheets[0].rows[0]).toEqual(["left", "right", "left", "right"])
})

it("moves an overlapping merge from the original sparse layout", async () => {
  const book = await fixture()
  const sheet = book.sheets[0]
  sheet.merges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]
  copyRange(sheet, "A1:B1", "B1")
  expect(sheet.rows).toEqual([])
  expect((await readXlsx(await saveXlsx(book))).sheets[0].merges).toEqual([
    { startRow: 0, endRow: 0, startCol: 1, endCol: 2 },
  ])
})

it("preserves a merge when pasting on its anchor but exposes a covered target", async () => {
  const {
    sheets: [sheet],
  } = await fixture()
  const merge = { startRow: 0, endRow: 1, startCol: 2, endCol: 3 }
  sheet.merges = [merge]
  copyRange(sheet, "A1", "C1")
  expect(sheet.merges).toEqual([merge])
  copyRange(sheet, "D2", "D2")
  expect(sheet.merges).toEqual([merge])
  copyRange(sheet, "B1", "D2")
  expect(sheet.merges).toEqual([])
  expect(sheet.cells?.get("1,3")?.value).toBe(7)
})

it("rejects out-of-grid pastes before changing cells or merges", async () => {
  const {
    sheets: [sheet],
  } = await fixture()
  sheet.merges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]
  const before = structuredClone(sheet)
  for (const target of ["XFD1", "A1048576", "B0", "B?"]) {
    expect(() => copyRange(sheet, "A1:B2", target)).toThrow(InvalidArgumentError)
    expect(sheet).toEqual(before)
  }
})

it("copies small sparse rectangles in either direction without scanning unrelated cells", () => {
  const cells = new Map<string, Cell>()
  for (let r = 100; r < 1100; r++) cells.set(`${r},0`, { type: "number", value: r })
  const sheet = { name: "S", rows: [], cells }
  const iterate = vi.spyOn(cells, Symbol.iterator)
  cells.set("0,0", { type: "number", value: 1 })
  cells.set("1,1", { type: "number", value: 2 })
  cells.set("1,2", { type: "number", value: 3 })
  cells.set("2,1", { type: "number", value: 4 })
  copyRange(sheet, "A1:B2", "B2")
  expect(cells.get("1,1")?.value).toBe(1)
  expect(cells.get("2,2")?.value).toBe(2)
  expect(cells.has("1,2")).toBe(false)
  expect(cells.has("2,1")).toBe(false)
  copyRange(sheet, "B2:C3", "A1")
  expect(cells.get("0,0")?.value).toBe(1)
  expect(cells.get("1,1")?.value).toBe(2)
  expect(iterate).not.toHaveBeenCalled()
})

it("still visits only populated cells when the sparse rectangle is larger", () => {
  const cells = new Map<string, Cell>([
    ["0,0", { type: "number", value: 1 }],
    ["1,1", { type: "number", value: 2 }],
    ["10000,2", { type: "number", value: 3 }],
  ])
  const lookup = vi.spyOn(cells, "get")
  copyRange({ name: "S", rows: [], cells }, "A1:B10000", "B2")
  expect(lookup).not.toHaveBeenCalled()
  expect(cells.get("1,1")?.value).toBe(1)
  expect(cells.get("2,2")?.value).toBe(2)
  expect(cells.has("10000,2")).toBe(false)
})
