import { describe, expect, it } from "vitest"
import { parseCsv } from "../src/csv"
import { parseNumber } from "../src/_infer"

// A comma is a thousands separator only when it sits in a leading
// `d{1,3}(,ddd)+` run. Stripping every `,ddd` anywhere turned "1.5,000" into
// 1.5 (the ",000" vanished) and "1,2345" / "1234,567" into larger numbers.
describe("parseNumber thousands separators", () => {
  it("still reads properly grouped numbers", () => {
    expect(parseNumber("1,234")).toBe(1234)
    expect(parseNumber("1,234,567")).toBe(1234567)
    expect(parseNumber("-12,345.67")).toBe(-12345.67)
    expect(parseNumber("+1,000e3")).toBe(1000000)
  })

  it("does not read a comma after the decimal point as a separator", () => {
    expect(parseNumber("1.5,000")).toBeNull()
  })

  it("does not merge ungrouped digit runs", () => {
    expect(parseNumber("1,2345")).toBeNull()
    expect(parseNumber("12,3456")).toBeNull()
    expect(parseNumber("1234,567")).toBeNull()
    expect(parseNumber("1,234,5678")).toBeNull()
  })

  it("keeps such cells as text through parseCsv", () => {
    expect(parseCsv('"1.5,000";"1,2345";"1,234"', { typeInference: true, delimiter: ";" })).toEqual(
      [["1.5,000", "1,2345", 1234]],
    )
  })
})
