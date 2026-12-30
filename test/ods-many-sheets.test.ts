import { expect, it } from "vitest"
import { readOds, streamOdsRows, writeOds } from "../src/index"

it("keeps sheet order, names and filters with thousands of sheets, in linear time", async () => {
  const count = 20_000
  const bytes = await writeOds({
    sheets: Array.from({ length: count }, (_, i) => ({ name: `S${i}`, rows: [[i]] })),
  })
  const started = performance.now()

  const { sheets } = await readOds(bytes)
  expect(sheets).toHaveLength(count)
  expect(sheets.at(-1)).toMatchObject({ name: `S${count - 1}`, rows: [[count - 1]] })
  const picked = await readOds(bytes, { sheets: [count - 2, "S7"] })
  expect(picked.sheets.map((sheet) => sheet.rows)).toEqual([[[7]], [[count - 2]]])

  let seen = 0
  for await (const row of streamOdsRows(bytes))
    expect([row.sheetIndex, row.values[0]]).toEqual([seen, seen++])
  expect(seen).toBe(count)
  expect(performance.now() - started).toBeLessThan(15_000)
}, 60_000)
