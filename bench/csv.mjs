// ── CSV and NDJSON paths ─────────────────────────────────────────────
//
//   node bench/csv.mjs [scenario] [fixture] [rows]
//
// Each row has four text fields, four numbers and four distinct UTC timestamps.
// One scenario per process. Read fixtures are written by the parent and
// read by a child, so the read's peak RSS is not the write's.

import { mkdirSync, existsSync, writeFileSync, readFileSync } from "node:fs"
import { fileURLToPath } from "node:url"
import {
  parseCsv,
  streamCsvRows,
  writeCsv,
  writeCsvStream,
  streamNdjsonRows,
  writeNdjsonStream,
} from "../dist/index.mjs"

const READERS = ["parseCsv", "streamCsvRows", "streamNdjsonRows"]
const SCENARIOS = [...READERS, "writeCsv", "writeCsvStream", "writeNdjsonStream"]
const FIXTURES = ["mixed", "quoted"]

const scenario = process.argv[2] ?? "parseCsv"
const fixture = process.argv[3] ?? "mixed"
const rowCount = Number(process.argv[4] ?? 100000)
const COLS = 12
const HEADERS = Array.from({ length: COLS }, (_, c) => `column${c}`)

function makeText(i, c) {
  if (fixture === "mixed") return `text ${i}-${c}`
  return `text ${i}, "column ${c}"\nsecond line of the field`
}

function makeRow(i) {
  const row = []
  for (let c = 0; c < COLS; c++) {
    row.push(
      c % 3 === 0
        ? makeText(i, c)
        : c % 3 === 1
          ? i * c
          : new Date(1_700_000_000_000 + i * 61_234 + c * 3 * 86_400_000),
    )
  }
  return row
}

function* makeRows() {
  for (let i = 0; i < rowCount; i++) yield makeRow(i)
}

const peakMb = () => Math.round(process.resourceUsage().maxRSS / 1024)
const nowMs = () => Number(process.hrtime.bigint() / 1000000n)

async function drain(stream) {
  let total = 0
  const reader = stream.getReader()
  for (;;) {
    const { done, value } = await reader.read()
    if (done) break
    total += value.length
  }
  return total
}

function chunked(bytes) {
  let at = 0
  return new ReadableStream({
    pull(controller) {
      if (at >= bytes.length) return controller.close()
      controller.enqueue(bytes.subarray(at, (at += 65536)))
    },
  })
}

async function fixturePath() {
  const dir = fileURLToPath(new URL("./.fixtures/", import.meta.url))
  mkdirSync(dir, { recursive: true })
  const ndjson = scenario === "streamNdjsonRows"
  const path = `${dir}timestamps-${fixture}-${rowCount}.${ndjson ? "ndjson" : "csv"}`
  if (!existsSync(path)) {
    if (ndjson) {
      const stream = writeNdjsonStream(makeRows(), { columns: HEADERS })
      writeFileSync(path, new Uint8Array(await new Response(stream).arrayBuffer()))
    } else {
      writeFileSync(path, writeCsv(Array.from(makeRows()), { headers: HEADERS }))
    }
  }
  return path
}

async function run() {
  let input
  if (READERS.includes(scenario)) {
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
    input = new Uint8Array(readFileSync(path))
  }
  // writeCsv takes the whole grid; building it is not what is being timed.
  const grid = scenario === "writeCsv" ? Array.from(makeRows()) : undefined

  const cpu = process.cpuUsage()
  const started = nowMs()
  let rows = 0
  let bytes = input?.length
  if (scenario === "parseCsv") {
    rows = parseCsv(input).length - 1
  } else if (scenario === "streamCsvRows") {
    for (const _row of streamCsvRows(input)) rows++
    rows-- // the header
  } else if (scenario === "streamNdjsonRows") {
    for await (const _row of streamNdjsonRows(chunked(input))) rows++
  } else if (scenario === "writeCsv") {
    bytes = writeCsv(grid, { headers: HEADERS }).length
    rows = rowCount
  } else {
    const write = scenario === "writeCsvStream" ? writeCsvStream : writeNdjsonStream
    const options = scenario === "writeCsvStream" ? { headers: HEADERS } : { columns: HEADERS }
    bytes = await drain(write(makeRows(), options))
    rows = rowCount
  }

  const ms = nowMs() - started
  const { user, system } = process.cpuUsage(cpu)
  console.log(
    `${scenario.padEnd(18)} ${fixture.padEnd(6)} ${String(ms).padStart(6)} ms  ` +
      `peakRSS ${String(peakMb()).padStart(5)} MiB  ${rows} rows  ${bytes} bytes  ` +
      `cpu ${Math.round((user + system) / 1000)} ms`,
  )
}

if (
  !SCENARIOS.includes(scenario) ||
  !FIXTURES.includes(fixture) ||
  !Number.isSafeInteger(rowCount) ||
  rowCount <= 0
) {
  console.error(`usage: node bench/csv.mjs <${SCENARIOS.join("|")}> <${FIXTURES.join("|")}> [rows]`)
  process.exitCode = 1
} else {
  await run()
}
