import { describe, expect, it } from "vitest"
import { odsFormulaToExcel } from "../src/ods/formula"
import { excelFormulaToOds } from "../src/ods/formula-writer"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"

describe("dotted names beside a colon", () => {
  const names = new Set(["rate.q1", "rate.q2"])

  it.each([
    ["SUM(Rate.Q1:Rate.Q2)", "of:=SUM(Rate.Q1:Rate.Q2)"],
    ["SUM(A1:Rate.Q2)", "of:=SUM([.A1]:Rate.Q2)"],
    ["SUM(Rate.Q1:B2)", "of:=SUM(Rate.Q1:[.B2])"],
  ])("keeps both sides of %s", (formula, written) => {
    expect(excelFormulaToOds(formula, names)).toBe(written)
    expect(odsFormulaToExcel(written)).toBe(formula)
  })
})

describe("lower-case ranges", () => {
  it.each([
    ["b:b", "B1:B1048576"],
    ["$c:$d", "C1:D1048576"],
    ["$2:$3", "A2:XFD3"],
    ["b1:$b$5", "B1:B5"],
  ])("keep their conditional rule over %s", async (range, read) => {
    const bytes = await writeOds({
      sheets: [
        {
          name: "S",
          rows: [[1]],
          conditionalRules: [{ type: "expression", formula: "TRUE", range, priority: 1 }],
        },
      ],
    })
    expect((await readOds(bytes)).sheets[0]!.conditionalRules?.[0]?.range).toBe(read)
  })
})
