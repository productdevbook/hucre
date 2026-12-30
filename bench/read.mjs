// ── XLSX read paths ──────────────────────────────────────────────────
//
//   node bench/read.mjs [scenario] [fixture] [rows]
//
// The fixture is written here and read by a child process, so the read's
// peak RSS is not the write's. The two fixtures differ in one line — the
// number of *distinct* strings — which is what the streaming reader's
// memory actually tracks. See bench/README.md.

import { setTimeout as sleep } from "node:timers/promises"
import { Readable } from "node:stream"
import {
  createReadStream,
  statSync,
  mkdirSync,
  existsSync,
  writeFileSync,
  readFileSync,
} from "node:fs"
import { fileURLToPath } from "node:url"
import {
  openXlsx,
  saveXlsx,
  readXlsx,
  streamXlsxRows,
  writeXlsx,
  streamOdsRows,
  readOds,
  writeOds,
} from "../dist/index.mjs"

const SCENARIOS = [
  "readXlsx",
  "openXlsx",
  "editXlsx",
  "readOds",
  "streamOdsRows",
  "streamOdsRowsFile",
  "streamXlsxRowsFile",
  "readXlsxStyles",
  "readXlsxMaxRows",
  "streamXlsxRows",
  "streamXlsxRowsMaxRows",
  "streamXlsxRowsSlow",
]
const FIXTURES = ["high-cardinality", "low-cardinality"]

const scenario = process.argv[2] ?? "readXlsx"
const fixture = process.argv[3] ?? "high-cardinality"
const rowCount = Number(process.argv[4] ?? 100000)
const COLS = 12
const WORDS = [
  "alpha",
  "beta",
  "gamma",
  "delta",
  "epsilon",
  "zeta",
  "eta",
  "theta",
  "iota",
  "kappa",
]

const peakMb = () => Math.round(process.resourceUsage().maxRSS / 1024)
const nowMs = () => Number(process.hrtime.bigint() / 1000000n)

/**
 * The one line that matters. High cardinality gives every text cell its
 * own string, so `xl/sharedStrings.xml` holds ~400k entries; low
 * cardinality reuses ten.
 */
function makeRow(i, distinct) {
  const row = []
  for (let c = 0; c < COLS; c++) {
    row.push(
      c % 3 === 0
        ? distinct
          ? `text ${i}-${c}`
          : WORDS[(i + c) % WORDS.length]
        : c % 3 === 1
          ? i * c
          : new Date(Date.UTC(2024, 0, 1 + (i % 28))),
    )
  }
  return row
}

async function fixturePath() {
  const dir = fileURLToPath(new URL("./.fixtures/", import.meta.url))
  mkdirSync(dir, { recursive: true })
  const ods = scenario.includes("Ods")
  const path = `${dir}${fixture}-${rowCount}.${ods ? "ods" : "xlsx"}`
  if (!existsSync(path)) {
    const distinct = fixture === "high-cardinality"
    const rows = Array.from({ length: rowCount }, (_, i) => makeRow(i, distinct))
    const write = ods ? writeOds : writeXlsx
    writeFileSync(path, await write({ sheets: [{ name: "S", rows }] }))
  }
  return path
}

async function run() {
  const path = await fixturePath()

  // Building the fixture in this process would put its peak into our
  // measurement, so the parent builds and a child measures.
  if (process.env.HUCRE_BENCH_READY !== "1") {
    const { spawnSync } = await import("node:child_process")
    const result = spawnSync(
      process.execPath,
      [fileURLToPath(import.meta.url), scenario, fixture, String(rowCount)],
      { stdio: "inherit", env: { ...process.env, HUCRE_BENCH_READY: "1" } },
    )
    if (result.error) throw result.error
    if (result.signal) throw new Error(`Benchmark child terminated by ${result.signal}`)
    process.exitCode = result.status ?? 1
    return
  }

  const file = scenario.endsWith("File")
  const size = statSync(path).size
  const buf = file
    ? Readable.toWeb(createReadStream(path, { highWaterMark: 65536 }), {
        strategy: { highWaterMark: 1 },
      })
    : new Uint8Array(readFileSync(path))
  const cpu = process.cpuUsage()
  const started = nowMs()
  let saved
  let firstRow
  let rows
  if (scenario === "readXlsx") {
    rows = (await readXlsx(buf)).sheets[0].rows.length
  } else if (scenario === "readOds") {
    rows = (await readOds(buf)).sheets[0].rows.length
  } else if (scenario === "openXlsx") {
    rows = (await openXlsx(buf)).sheets[0].rows.length
  } else if (scenario === "editXlsx") {
    const book = await openXlsx(buf)
    const sheet = book.sheets[0]
    rows = sheet.rows.length
    // The third column is a date with a cell style and a row value.
    sheet.rows[0][2] = new Date(Date.UTC(2030, 0, 1))
    saved = await saveXlsx(book)
  } else if (scenario === "readXlsxStyles") {
    rows = (await readXlsx(buf, { readStyles: true })).sheets[0].rows.length
  } else if (scenario === "readXlsxMaxRows") {
    rows = (await readXlsx(buf, { maxRows: 1000 })).sheets[0].rows.length
  } else {
    rows = 0
    const stream = scenario.startsWith("streamOdsRows") ? streamOdsRows : streamXlsxRows
    const options = scenario === "streamXlsxRowsMaxRows" ? { maxRows: 1000 } : undefined
    for await (const _row of stream(buf, options)) {
      if (rows === 0) firstRow = nowMs() - started
      rows++
      if (scenario === "streamXlsxRowsSlow" && rows % 1000 === 0) await sleep(10)
    }
  }

  const ms = nowMs() - started
  const { user, system } = process.cpuUsage(cpu)
  const peak = peakMb()
  // Keep the verification read outside the time, CPU and peak RSS samples.
  if (saved) {
    const [first] = await Array.fromAsync(streamXlsxRows(saved, { maxRows: 1 }))
    if (first?.values[2]?.getTime() !== Date.UTC(2030, 0, 1)) throw new Error("Lost date edit")
  }
  const latency = firstRow === undefined ? "" : `  firstRow ${firstRow} ms`
  console.log(
    `${scenario.padEnd(18)} ${fixture.padEnd(17)} ${String(ms).padStart(6)} ms  ` +
      `peakRSS ${String(peak).padStart(5)} MiB  ${rows} rows  (${size} bytes in)  cpu ${Math.round((user + system) / 1000)} ms${latency}`,
  )
}

if (
  !SCENARIOS.includes(scenario) ||
  !FIXTURES.includes(fixture) ||
  !Number.isSafeInteger(rowCount) ||
  rowCount <= 0
) {
  console.error(
    `usage: node bench/read.mjs <${SCENARIOS.join("|")}> <${FIXTURES.join("|")}> [rows]`,
  )
  process.exitCode = 1
} else {
  await run()
}
