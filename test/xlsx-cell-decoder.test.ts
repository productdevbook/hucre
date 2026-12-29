import { expect, it, vi } from "vitest"
import { parseCellColumn, parseCellRef } from "../src/_cell-ref"
import { CellDecoder } from "../src/xlsx/cell-decoder"
import { parseStyles } from "../src/xlsx/styles"

it("reads only the column in streaming mode, including mixed-case and wide references", () => {
  for (const [ref, col] of [
    ["a1", 0],
    ["AZ9", 51],
    ["aAa04", 702],
    ["XfD1048576", 16383],
    ["XFE1", 16384],
  ] as const) {
    expect(parseCellColumn(ref)).toBe(col)
    expect(parseCellRef(ref)).toEqual({ row: Number(ref.replace(/^[a-z]+/i, "")) - 1, col })
  }
})

it("classifies each requested style once while producing independent date values", () => {
  const styles = parseStyles(
    '<styleSheet><numFmts><numFmt numFmtId="14" formatCode="0.00"/><numFmt numFmtId="165" formatCode="yyyy-mm-dd"/></numFmts>' +
      '<cellXfs><xf numFmtId="14"/><xf numFmtId="165"/></cellXfs></styleSheet>',
  )
  const lookup = vi.spyOn(styles.numFmts, "get")
  const decoder = new CellDecoder([], styles, "1900", undefined)
  const value = (style: number) => decoder.decode("n", style, "45292", true, false, "", undefined)
  const date = value(1)
  expect(value(0)).toBe(45292)
  expect(value(4294967294)).toBe(45292)
  expect(value(0)).toBe(45292)
  expect(date).toEqual(new Date("2024-01-01T00:00:00Z"))
  expect(value(1)).not.toBe(date)
  expect(lookup).toHaveBeenCalledTimes(2)
  lookup.mockRestore()
})
