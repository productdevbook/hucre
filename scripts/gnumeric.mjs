// After bun run build, run node scripts/gnumeric.mjs with Gnumeric's
// ssconvert on PATH. This checks imported values and formula evaluation.
import { deepStrictEqual, strictEqual } from "node:assert"
import { execFileSync } from "node:child_process"
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { parseCsv, readOds, readXlsx, writeOds, writeXlsx } from "../dist/index.mjs"

const expected = [
  ["Item", "Price", "Quantity", "Total"],
  ["İzmir & <A>", 12.5, 3, 37.5],
  ["東京", 7, 2, 14],
]

const work = mkdtempSync(join(tmpdir(), "hucre-gnumeric-"))
try {
  for (const [format, write, read] of [
    ["xlsx", writeXlsx, readXlsx],
    ["ods", writeOds, readOds],
  ]) {
    // A converter that only returns saved formula results must fail.
    const rows = [
      ["Item", "Price", "Quantity", "Total"],
      ["İzmir & <A>", 12.5, 3, -999],
      ["東京", 7, 2, -999],
    ]
    const cells = new Map([
      ["1,3", { formula: "B2*C2", value: -999, formulaResult: -999 }],
      ["2,3", { formula: "B3*C3", value: -999, formulaResult: -999 }],
    ])
    const bytes = await write({ sheets: [{ name: "Sales", rows, cells }] })
    const sheet = (await read(bytes)).sheets[0]
    for (const [key, cell] of cells) {
      strictEqual(sheet.cells.get(key).formula, cell.formula)
      strictEqual(sheet.cells.get(key).value, -999)
    }

    const input = join(work, `sales.${format}`)
    const csv = join(work, `${format}.csv`)
    writeFileSync(input, bytes)
    execFileSync(
      process.env.SSCONVERT ?? "ssconvert",
      ["--recalc", "--export-type=Gnumeric_stf:stf_csv", input, csv],
      { stdio: "inherit", timeout: 60000, env: { ...process.env, LC_ALL: "C.UTF-8" } },
    )
    const actual = parseCsv(readFileSync(csv, "utf8"), { delimiter: ",", typeInference: true })
    deepStrictEqual(actual, expected)
    console.log(`Gnumeric ${format} verified text, numbers and recalculated totals 37.5 and 14`)
  }
} finally {
  rmSync(work, { recursive: true, force: true })
}
