// ── Does LibreOffice open what hucre writes? ─────────────────────────
//
// Every write test in this repository reads the file back with hucre, so
// it answers "does hucre agree with itself". #687 is what that misses:
// `writeOdsStream` packages passed `unzip -t`, 7z, Python's zipfile and
// hucre's own reader, and LibreOffice refused every one of them, because
// it walks local headers and the stored `mimetype` entry had its sizes in
// a trailing data descriptor.
//
// So: write the same rows through every writer, have LibreOffice convert
// each file to CSV, and compare the cells. It runs the built bundle, as
// smoke.mjs does, and needs `soffice` on PATH (or SOFFICE=/path/to/it).
//
//   bun run build && node scripts/libreoffice.mjs

import { mkdtempSync, writeFileSync, readFileSync, existsSync, rmSync } from "node:fs"
import { spawnSync } from "node:child_process"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { pathToFileURL } from "node:url"
import {
  writeOds,
  writeOdsStream,
  OdsStreamWriter,
  writeXlsx,
  writeXlsxStream,
  XlsxStreamWriter,
} from "../dist/index.mjs"

const soffice = process.env.SOFFICE ?? "soffice"

const SMALL = [
  ["Name", "Amount", "Count"],
  ["Ada", 1234.5, 1],
  ["Grace", -0.25, 2],
]
// Enough rows that the streaming writers emit more than one chunk per part.
const BIG = [["Name", "Amount", "Count"]]
for (let i = 0; i < 2000; i++) BIG.push([`r${i}`, i * 1.5, i])

async function drain(stream) {
  return new Uint8Array(await new Response(stream).arrayBuffer())
}

function incremental(Writer, rows) {
  const writer = new Writer({ name: "S" })
  for (const row of rows) writer.addRow(row)
  return writer.finish()
}

const cases = []
for (const [label, rows] of [
  ["small", SMALL],
  ["big", BIG],
]) {
  const sheets = [{ name: "S", rows }]
  cases.push(
    [`writeOds-${label}.ods`, rows, () => writeOds({ sheets })],
    [`writeOdsStream-${label}.ods`, rows, () => drain(writeOdsStream(rows, { name: "S" }))],
    [
      `writeOdsStream-zip64-${label}.ods`,
      rows,
      () => drain(writeOdsStream(rows, { name: "S", zip64: true })),
    ],
    [`OdsStreamWriter-${label}.ods`, rows, () => incremental(OdsStreamWriter, rows)],
    [`writeXlsx-${label}.xlsx`, rows, () => writeXlsx({ sheets })],
    [`writeXlsxStream-${label}.xlsx`, rows, () => drain(writeXlsxStream(rows, { name: "S" }))],
    [
      `writeXlsxStream-zip64-${label}.xlsx`,
      rows,
      () => drain(writeXlsxStream(rows, { name: "S", zip64: true })),
    ],
    [`XlsxStreamWriter-${label}.xlsx`, rows, () => incremental(XlsxStreamWriter, rows)],
  )
}

// Formulas, by what LibreOffice computes from them. The cells hold 0, so one
// it cannot parse, or does not calculate, never matches by accident.
const FORMULAS = [
  ["IF(A1>1,2,3)", 2],
  ["ROUND(SUM(A1,A2)/3,1)", 3.7],
  ["INDEX({1,2;3,4},2,1)", 3],
  ["SUM((A1,A2),1)", 12],
]
const formulaRows = FORMULAS.map(([, result], i) => [i + 5, result])
const formulaSheets = [
  {
    name: "S",
    rows: FORMULAS.map((_, i) => [i + 5, 0]),
    cells: new Map(FORMULAS.map(([formula], i) => [`${i},1`, { formula }])),
  },
]
cases.push(
  ["writeOds-formulas.ods", formulaRows, () => writeOds({ sheets: formulaSheets })],
  ["writeXlsx-formulas.xlsx", formulaRows, () => writeXlsx({ sheets: formulaSheets })],
)

const work = mkdtempSync(join(tmpdir(), "hucre-libreoffice-"))
let failures = 0

try {
  const paths = []
  for (const [name, , write] of cases) {
    const path = join(work, name)
    writeFileSync(path, await write())
    paths.push(path)
  }

  // One process for every file: LibreOffice's start-up is most of the cost.
  // It exits non-zero when any file fails without saying which, so the
  // CSVs are the verdict; only a failure to start at all stops here.
  // A throwaway profile, so a desktop LibreOffice the developer has open
  // neither blocks the conversion nor gets its settings written over.
  const lo = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--convert-to",
      "csv",
      "--outdir",
      join(work, "csv"),
      ...paths,
    ],
    // LibreOffice writes numbers with the locale's decimal separator,
    // whatever the CSV filter options say: 1234.5 is "1234,5" under de_DE.
    { stdio: "inherit", env: { ...process.env, LANG: "en_US.UTF-8", LC_ALL: "en_US.UTF-8" } },
  )
  if (lo.error) throw lo.error

  for (const [name, rows] of cases) {
    const csv = join(work, "csv", name.replace(/\.\w+$/, ".csv"))
    if (!existsSync(csv)) {
      console.log(`  FAIL ${name}: LibreOffice could not load it`)
      failures++
      continue
    }
    const got = readFileSync(csv, "utf8").trimEnd().split(/\r?\n/)
    const want = rows.map((row) => row.map(String).join(","))
    const bad = want.findIndex((line, i) => got[i] !== line)
    if (bad !== -1 || got.length !== want.length) {
      const at = bad === -1 ? want.length : bad
      console.log(
        `  FAIL ${name}: row ${at + 1} is ${JSON.stringify(got[at])}, expected ${JSON.stringify(want[at])}`,
      )
      failures++
    } else {
      console.log(`  ok   ${name}`)
    }
  }
} finally {
  rmSync(work, { recursive: true, force: true })
}

if (failures > 0) {
  console.log(`\n${failures} file(s) failed`)
  throw new Error(`LibreOffice check failed: ${failures} file(s)`)
}
console.log("\nLibreOffice opened every file")
