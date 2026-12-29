// node bench/compare.mjs ../hucre-baseline 100000 3
// Both checkouts must already be built. Use the same harness and files for
// both revisions, with one fresh Node process for each measurement.
import { execFileSync } from "node:child_process"
import { copyFileSync, mkdtempSync, mkdirSync, rmSync, symlinkSync, statSync } from "node:fs"
import { tmpdir } from "node:os"
import { join, resolve } from "node:path"
import { fileURLToPath } from "node:url"

const [baseline, rows = "100000", samples = "3"] = process.argv.slice(2)
if (!baseline || ![rows, samples].every((v) => Number.isSafeInteger(+v) && +v > 0)) {
  throw new Error("Usage: node bench/compare.mjs <built-baseline-directory> [rows] [samples]")
}
const current = fileURLToPath(new URL("../", import.meta.url))
const work = mkdtempSync(join(tmpdir(), "hucre-compare-"))
const scenarios = [
  ["read", "streamXlsxRows", "high-cardinality"],
  ["read", "readXlsx", "high-cardinality"],
  ["read", "streamXlsxRows", "low-cardinality"],
  ["read", "streamXlsxRowsMaxRows", "high-cardinality"],
  ["read", "readXlsx", "low-cardinality"],
  ["read", "openXlsx", "low-cardinality"],
  ["read", "editXlsx", "low-cardinality"],
  ["write", "writeXlsx"],
  ["write", "XlsxStreamWriter"],
  ["write", "writeXlsxStream"],
  ["read", "streamOdsRows", "low-cardinality"],
  ["read", "streamOdsRowsFile", "low-cardinality"],
  ["read", "streamXlsxRowsFile", "high-cardinality"],
]
function median(values) {
  values.sort((a, b) => a - b)
  return Math.round(
    (values[Math.floor(values.length / 2)] + values[Math.floor((values.length - 1) / 2)]) / 2,
  )
}
try {
  const fixtures = join(work, "fixtures")
  mkdirSync(fixtures)
  for (const [label, root] of [
    ["base", resolve(baseline)],
    ["candidate", current],
  ]) {
    statSync(join(root, "dist/index.mjs"))
    const dir = join(work, label, "bench")
    mkdirSync(dir, { recursive: true })
    symlinkSync(join(root, "dist"), join(work, label, "dist"), "junction")
    symlinkSync(fixtures, join(dir, ".fixtures"), "junction")
    for (const script of ["read.mjs", "write.mjs"])
      copyFileSync(join(current, "bench", script), join(dir, script))
  }
  console.log(
    `Node ${process.version}, ${rows} rows, ${samples} samples per build. Medians in ms and MiB.`,
  )
  console.log(
    "| Scenario | Wall base → candidate | CPU base → candidate | RSS base → candidate | First row base → candidate |",
  )
  console.log("| --- | ---: | ---: | ---: | ---: |")
  for (const [kind, ...args] of scenarios) {
    const results = { base: [], candidate: [] }
    for (let i = 0; i < Number(samples); i++) {
      for (const label of i % 2 ? ["candidate", "base"] : ["base", "candidate"]) {
        const output = execFileSync(
          process.execPath,
          [join(work, label, "bench", kind + ".mjs"), ...args, rows],
          { encoding: "utf8" },
        )
        console.error(label, output.trim())
        const match = output.match(
          /(\d+) ms\s+peakRSS\s+(\d+) MiB.*cpu (\d+) ms(?:\s+firstRow (\d+) ms)?/,
        )
        const expectedRows =
          args[0] === "streamXlsxRowsMaxRows" ? Math.min(Number(rows), 1000) : Number(rows)
        if (!match || (kind === "read" && !output.includes(" " + expectedRows + " rows ")))
          throw new Error(output)
        results[label].push(match.slice(1).map(Number))
      }
    }
    const cells = [0, 2, 1, 3].map((index) =>
      !Number.isFinite(results.base[0][index])
        ? "—"
        : [results.base, results.candidate]
            .map((data) => median(data.map((run) => run[index])))
            .join(" → "),
    )
    console.log(`| ${args.join(" ")} | ${cells.join(" | ")} |`)
  }
} finally {
  rmSync(work, { force: true, recursive: true })
}
