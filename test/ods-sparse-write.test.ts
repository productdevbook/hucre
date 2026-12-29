import { expect, it } from "vitest"
import { InvalidArgumentError } from "../src/errors"
import { streamOdsRows } from "../src/ods/stream"
import type { Cell } from "../src/_types"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { ZipReader } from "../src/zip/reader"

it("extends the ODS table past the last row and column for cell overrides", async () => {
  const rows = [[1]]
  const cells = new Map<string, Partial<Cell>>([
    ["2,4", { value: "E3" }],
    ["2,1", { value: "B3" }],
    ["0,3", { formula: "SUM(A1:A1)" }],
  ])
  const bytes = await writeOds({ sheets: [{ name: "S", rows, cells }] })
  const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
  expect(xml).toContain('<table:table-column table:number-columns-repeated="5"')
  const sheet = (await readOds(bytes)).sheets[0]!
  expect(sheet.cells?.get("0,3")?.formula).toBe("SUM(A1:A1)")
  expect(sheet.rows[1]).toEqual([])
  expect(sheet.rows[2]).toEqual([null, "B3", null, null, "E3"])
  expect(rows).toEqual([[1]])
})

it("keeps cells on a sheet with no grid, including rows after a merge", async () => {
  const cells = new Map([["2,5", { value: "F3" }]])
  const bytes = await writeOds({ sheets: [{ name: "S", cells, merges: ["B1:D2"] }] })
  const sheet = (await readOds(bytes)).sheets[0]!
  expect(sheet.rows[2]?.[5]).toBe("F3")
  expect(sheet.merges).toEqual([{ startRow: 0, startCol: 1, endRow: 1, endCol: 3 }])
})

it("uses a single repeated row for the gap before a distant override", async () => {
  const cells = new Map([["10000,0", { value: "last" }]])
  const bytes = await writeOds({ sheets: [{ name: "S", rows: [["first"]], cells }] })
  const xml = new TextDecoder().decode(await new ZipReader(bytes).extract("content.xml"))
  expect(xml).toContain('table:number-rows-repeated="9999"')
  const rows = (await readOds(bytes)).sheets[0]!.rows
  expect(rows[10000]).toEqual(["last"])
  const indexes = []
  for await (const row of streamOdsRows(bytes)) indexes.push(row.index)
  expect(indexes).toEqual([0, 10000])
})

it.each(["1048576,0", "0,16384", "00,2", "-1,1", "1.5,0", "A1"])(
  "rejects out-of-grid override %s before expanding it",
  async (key) => {
    const cells = new Map([[key, { value: 1 }]])
    await expect(writeOds({ sheets: [{ name: "S", cells }] })).rejects.toThrow(InvalidArgumentError)
  },
)
