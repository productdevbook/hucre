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

import { deepStrictEqual } from "node:assert"
import { mkdtempSync, writeFileSync, readFileSync, existsSync, rmSync } from "node:fs"
import { spawnSync } from "node:child_process"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { pathToFileURL } from "node:url"
import {
  readOds,
  streamOdsRows,
  readXlsx,
  streamXlsxRows,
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

  // CSV formatting hides fractional seconds. Check the stored dates after
  // Calc has parsed and re-encoded them, including a zero-padded year.
  const dates = [[new Date("2026-01-03T11:22:33.123Z"), new Date("0099-02-14T01:02:03.456Z")]]
  const ods = join(work, "dates.ods")
  writeFileSync(ods, await writeOds({ sheets: [{ name: "Dates", rows: dates }] }))
  const resave = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--convert-to",
      "ods",
      "--outdir",
      join(work, "resaved"),
      ods,
    ],
    { stdio: "inherit" },
  )
  if (resave.error) throw resave.error
  if (resave.status !== 0) throw new Error("Calc could not resave the ODS dates")
  const saved = readFileSync(join(work, "resaved", "dates.ods"))
  deepStrictEqual((await readOds(saved)).sheets[0].rows, dates)
  deepStrictEqual(await Array.fromAsync(streamOdsRows(saved), (row) => row.values), dates)
  console.log("  ok   Calc ODS dates via readOds and streamOdsRows")

  // Check the opposite direction with a producer independent of our writer.
  // Repeated text exercises shared string indices and escaped XML content.
  const expected = [
    ["Name", "Value"],
    ["İzmir & <A>", 12],
    ["İzmir & <A>", 13],
    ["東京", 14],
  ]
  const input = join(work, "calc.csv")
  writeFileSync(input, expected.map((row) => row.join(",")).join("\n"))
  const conversion = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--infilter=Text - txt - csv (StarCalc):44,34,76,1",
      "--convert-to",
      "xlsx",
      "--outdir",
      work,
      input,
    ],
    { stdio: "inherit" },
  )
  if (conversion.error) throw conversion.error
  if (conversion.status !== 0) throw new Error("Calc could not create the XLSX fixture")
  const data = readFileSync(join(work, "calc.xlsx"))
  deepStrictEqual((await readXlsx(data)).sheets[0].rows, expected)
  deepStrictEqual(await Array.fromAsync(streamXlsxRows(data), (row) => row.values), expected)
  console.log("  ok   Calc XLSX via readXlsx and streamXlsxRows")
} finally {
  rmSync(work, { recursive: true, force: true })
}

if (failures > 0) {
  console.log(`\n${failures} file(s) failed`)
  throw new Error(`LibreOffice check failed: ${failures} file(s)`)
}
console.log("\nLibreOffice opened every file")
