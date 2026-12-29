import { expect, it } from "vitest"
import { change, report } from "../bench/report.mjs"

it("uses the baseline as the denominator and handles zero and rounding", () => {
  expect(change([80, 60])).toBe("-25.0%")
  expect(change([100, 130])).toBe("+30.0%")
  expect(change([10000, 9999])).toBe("0.0%")
  expect(change([0, 5])).toBe("—")
})

it("keeps memory, CPU and first row separate and excludes ties from both counts", () => {
  const text = report(
    [
      {
        name: "read",
        metrics: [
          [100, 80],
          [50, 60],
          [200, 150],
          [15, 9],
        ],
      },
      { name: "write", metrics: [[50, 60], [30, 20], [60, 70], null] },
      { name: "edit", metrics: [[30, 30], [20, 20], [20, 20], null] },
    ],
    100000,
    3,
  )
  expect(text).toContain("1 faster, 1 slower** out of 3")
  expect(text).toContain("Peak RSS fell in 1 and rose in 1")
  expect(text).toContain("| read | 100 → 80 | -20.0% | 50 → 60 | +20.0% |")
  expect(text).toContain("| read | 200 → 150 | 15 → 9 |")
  expect(text).toContain("| write | 60 → 70 | — |")
})
