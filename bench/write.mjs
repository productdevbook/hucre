// ── XLSX and ODS write paths ─────────────────────────────────────────────────
//
//   node bench/write.mjs [scenario] [rows]
//
// One scenario per process, deliberately: maxRSS is a high-water mark for
// the whole process, so a second measurement in the same run inherits the
// first one's peak. See bench/README.md.

import {
  writeXlsx,
  writeXlsxStream,
  XlsxStreamWriter,
  writeOds,
  writeOdsStream,
  OdsStreamWriter,
} from "../dist/index.mjs"

const SCENARIOS = [
  "writeXlsx",
  "writeXlsxStream",
  "XlsxStreamWriter",
  "writeOds",
  "writeOdsStream",
  "OdsStreamWriter",
]

const scenario = process.argv[2] ?? "writeXlsxStream"
const rowCount = Number(process.argv[3] ?? 100000)
const COLS = 12

function makeRow(i) {
  const row = []
  for (let c = 0; c < COLS; c++) {
    const n = i * COLS + c
    row.push(
      c % 3 === 0
        ? `text ${i}-${c}`
        : c % 3 === 1
          ? (n * 7919) / 100
          : new Date(Date.UTC(2024, 0, 1) + n * 61_000),
    )
  }
  return row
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

async function run() {
  let cpu
  let started
  let bytes

  if (scenario === "writeXlsx" || scenario === "writeOds") {
    // The whole model is built first, which is the cost being measured —
    // so it is built before the clock starts.
    const rows = Array.from({ length: rowCount }, (_, i) => makeRow(i))
    cpu = process.cpuUsage()
    started = nowMs()
    const write = scenario === "writeOds" ? writeOds : writeXlsx
    bytes = (await write({ sheets: [{ name: "S", rows }] })).length
  } else if (scenario === "writeXlsxStream" || scenario === "writeOdsStream") {
    function* rows() {
      for (let i = 0; i < rowCount; i++) yield makeRow(i)
    }
    cpu = process.cpuUsage()
    started = nowMs()
    const write = scenario === "writeOdsStream" ? writeOdsStream : writeXlsxStream
    bytes = await drain(write(rows(), { name: "S" }))
  } else {
    cpu = process.cpuUsage()
    started = nowMs()
    const Writer = scenario === "OdsStreamWriter" ? OdsStreamWriter : XlsxStreamWriter
    const writer = new Writer({ name: "S" })
    for (let i = 0; i < rowCount; i++) writer.addRow(makeRow(i))
    bytes = (await writer.finish()).length
  }

  const ms = nowMs() - started
  const { user, system } = process.cpuUsage(cpu)
  console.log(
    `${scenario.padEnd(18)} rows=${String(rowCount).padStart(7)}  ` +
      `${String(ms).padStart(6)} ms  peakRSS ${String(peakMb()).padStart(5)} MiB  ` +
      `${Math.round((rowCount * COLS) / (ms / 1000)).toLocaleString("en-US")} cells/s  ` +
      `${bytes} bytes  cpu ${Math.round((user + system) / 1000)} ms`,
  )
}

if (!SCENARIOS.includes(scenario) || !Number.isSafeInteger(rowCount) || rowCount <= 0) {
  console.error(`usage: node bench/write.mjs <${SCENARIOS.join("|")}> [rows]`)
  process.exitCode = 1
} else {
  await run()
}
