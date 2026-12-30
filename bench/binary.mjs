// ── XLS and XLSB read paths ──────────────────────────────────────────
//
//   node bench/binary.mjs [readXls|readXlsb|streamXlsRows] [rows]
//
// One scenario per process. The parent writes the fixture and a child reads
// it, so the read's peak RSS is not the write's. hucre cannot write either
// format, so the records are generated here: a third of the cells are shared
// strings, a third RK integers and a third date-formatted doubles.

import { mkdirSync, existsSync, writeFileSync, readFileSync } from "node:fs"
import { fileURLToPath } from "node:url"
import { readXls, readXlsb, streamXlsRows } from "../dist/index.mjs"
import { writeCfb } from "../dist/xlsx/crypto/cfb.mjs"
import { ZipWriter } from "../dist/zip/writer.mjs"

const SCENARIOS = ["readXls", "readXlsb", "streamXlsRows"]
const COLS = 12

const scenario = process.argv[2] ?? "readXlsb"
const xls = scenario !== "readXlsb"
// BIFF8 rows are 16-bit.
const rowCount = Number(process.argv[3] ?? (xls ? 60000 : 100000))

const u16 = (n) => [n & 255, (n >>> 8) & 255]
const u32 = (n) => [...u16(n), ...u16(n >>> 16)]
const f64 = (n) => new Uint8Array(new Float64Array([n]).buffer)
const rk = (n) => u32(((n << 2) | 2) >>> 0)
const stringCount = rowCount * 4
const text = (i) => `text ${i}`
const serial = (row) => 45292 + (row % 28) + 0.5

class Bytes {
  data = new Uint8Array(1 << 20)
  length = 0
  push(part) {
    while (this.length + part.length > this.data.length) {
      const next = new Uint8Array(this.data.length * 2)
      next.set(this.data)
      this.data = next
    }
    this.data.set(part, this.length)
    this.length += part.length
  }
  take() {
    return this.data.subarray(0, this.length)
  }
}

// ── BIFF8 ──

function record(out, id, body) {
  out.push([...u16(id), ...u16(body.length)])
  out.push(body)
}

function xlsFile() {
  const bof = (type) => [...u16(0x0600), ...u16(type), ...u32(0), ...u32(0), ...u32(0x0600)]
  const chars = (s) => Array.from(s, (c) => c.charCodeAt(0))

  const sheet = new Bytes()
  record(sheet, 0x0809, bof(0x10))
  record(sheet, 0x0200, [...u32(0), ...u32(rowCount), ...u16(0), ...u16(COLS), ...u16(0)])
  for (let row = 0; row < rowCount; row++) {
    for (let col = 0; col < COLS; col++) {
      const at = [...u16(row), ...u16(col)]
      if (col % 3 === 0) record(sheet, 0x00fd, [...at, ...u16(0), ...u32(row * 4 + col / 3)])
      else if (col % 3 === 1) record(sheet, 0x027e, [...at, ...u16(0), ...rk(row * col)])
      else record(sheet, 0x0203, [...at, ...u16(1), ...f64(serial(row))])
    }
  }
  record(sheet, 0x000a, [])

  const globals = (position) => {
    const out = new Bytes()
    record(out, 0x0809, bof(0x05))
    record(out, 0x0042, u16(1200))
    for (const format of [0, 14]) {
      record(out, 0x00e0, [...u16(0), ...u16(format), ...Array.from({ length: 16 }, () => 0)])
    }
    record(out, 0x0085, [...u32(position), 0, 0, 1, 0, ...chars("S")])
    let body = [...u32(stringCount), ...u32(stringCount)]
    let id = 0x00fc
    for (let i = 0; i < stringCount; i++) {
      const s = text(i)
      if (body.length + s.length + 3 > 8224) {
        record(out, id, body)
        id = 0x003c
        body = []
      }
      body.push(...u16(s.length), 0, ...chars(s))
    }
    record(out, id, body)
    record(out, 0x000a, [])
    return out.take()
  }

  const head = globals(globals(0).length)
  const stream = new Uint8Array(head.length + sheet.length)
  stream.set(head)
  stream.set(sheet.take(), head.length)
  return writeCfb([{ name: "Workbook", data: stream }])
}

// ── BIFF12 ──

function brt(out, id, body = []) {
  const head = id < 128 ? [id] : [(id & 127) | 128, id >> 7]
  let size = body.length
  do {
    head.push((size & 127) | (size > 127 ? 128 : 0))
    size >>>= 7
  } while (size)
  out.push(head)
  out.push(body)
}

const wide = (s) => [...u32(s.length), ...Array.from(s, (c) => u16(c.charCodeAt(0))).flat()]

async function xlsbFile() {
  const sheet = new Bytes()
  brt(sheet, 129)
  brt(sheet, 148, [...u32(0), ...u32(rowCount - 1), ...u32(0), ...u32(COLS - 1)])
  brt(sheet, 145)
  for (let row = 0; row < rowCount; row++) {
    brt(sheet, 0, [...u32(row), ...u32(0), ...u16(300), 0, 0, 0, ...u32(0)])
    for (let col = 0; col < COLS; col++) {
      const at = [...u32(col), ...u32(col % 3 === 2 ? 1 : 0)]
      if (col % 3 === 0) brt(sheet, 7, [...at, ...u32(row * 4 + col / 3)])
      else if (col % 3 === 1) brt(sheet, 2, [...at, ...rk(row * col)])
      else brt(sheet, 5, [...at, ...f64(serial(row))])
    }
  }
  brt(sheet, 146)
  brt(sheet, 130)

  const strings = new Bytes()
  brt(strings, 159, [...u32(stringCount), ...u32(stringCount)])
  for (let i = 0; i < stringCount; i++) brt(strings, 19, [0, ...wide(text(i))])
  brt(strings, 160)

  const styles = new Bytes()
  brt(styles, 278)
  brt(styles, 617, u32(2))
  for (const format of [0, 14]) {
    brt(styles, 47, [...u16(0), ...u16(format), ...Array.from({ length: 12 }, () => 0)])
  }
  brt(styles, 618)
  brt(styles, 279)

  const workbook = new Bytes()
  brt(workbook, 131)
  brt(workbook, 143)
  brt(workbook, 156, [...u32(0), ...u32(1), ...wide("rId1"), ...wide("S")])
  brt(workbook, 144)
  brt(workbook, 132)

  const zip = new ZipWriter()
  const xml = (path, body) => zip.add(path, new TextEncoder().encode(body))
  const relationships = (list) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list
      .map(
        ([id, type, target]) =>
          `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`,
      )
      .join("")}</Relationships>`
  const part = (name, type) =>
    `<Override PartName="/xl/${name}" ContentType="application/vnd.ms-excel.${type}"/>`
  xml(
    "[Content_Types].xml",
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="bin" ContentType="application/vnd.ms-excel.sheet.binary.macroEnabled.main"/>' +
      part("worksheets/sheet1.bin", "worksheet") +
      part("sharedStrings.bin", "sharedStrings") +
      part("styles.bin", "styles") +
      "</Types>",
  )
  xml("_rels/.rels", relationships([["rId1", "officeDocument", "xl/workbook.bin"]]))
  xml(
    "xl/_rels/workbook.bin.rels",
    relationships([
      ["rId1", "worksheet", "worksheets/sheet1.bin"],
      ["rId2", "sharedStrings", "sharedStrings.bin"],
      ["rId3", "styles", "styles.bin"],
    ]),
  )
  zip.add("xl/workbook.bin", workbook.take())
  zip.add("xl/worksheets/sheet1.bin", sheet.take())
  zip.add("xl/sharedStrings.bin", strings.take())
  zip.add("xl/styles.bin", styles.take())
  return zip.build()
}

const peakMb = () => Math.round(process.resourceUsage().maxRSS / 1024)
const nowMs = () => Number(process.hrtime.bigint() / 1000000n)

async function run() {
  const dir = fileURLToPath(new URL("./.fixtures/", import.meta.url))
  mkdirSync(dir, { recursive: true })
  const path = `${dir}binary-${rowCount}.${xls ? "xls" : "xlsb"}`
  if (!existsSync(path)) writeFileSync(path, xls ? xlsFile() : await xlsbFile())

  // Building the fixture in this process would put its peak into our
  // measurement, so the parent builds and a child measures.
  if (process.env.HUCRE_BENCH_READY !== "1") {
    const { spawnSync } = await import("node:child_process")
    const result = spawnSync(
      process.execPath,
      [fileURLToPath(import.meta.url), scenario, String(rowCount)],
      { stdio: "inherit", env: { ...process.env, HUCRE_BENCH_READY: "1" } },
    )
    if (result.error) throw result.error
    if (result.signal) throw new Error(`Benchmark child terminated by ${result.signal}`)
    process.exitCode = result.status ?? 1
    return
  }

  const input = new Uint8Array(readFileSync(path))
  const cpu = process.cpuUsage()
  const started = nowMs()
  let rows = 0
  if (scenario === "streamXlsRows") {
    for await (const _row of streamXlsRows(input)) rows++
  } else {
    rows = (await (xls ? readXls : readXlsb)(input)).sheets[0].rows.length
  }
  const ms = nowMs() - started
  const { user, system } = process.cpuUsage(cpu)
  console.log(
    `${scenario.padEnd(18)} ${String(ms).padStart(6)} ms  peakRSS ${String(peakMb()).padStart(5)} MiB  ` +
      `${rows} rows  ${input.length} bytes  cpu ${Math.round((user + system) / 1000)} ms`,
  )
}

if (
  !SCENARIOS.includes(scenario) ||
  !Number.isSafeInteger(rowCount) ||
  rowCount <= 0 ||
  (xls && rowCount > 65536)
) {
  console.error(`usage: node bench/binary.mjs <${SCENARIOS.join("|")}> [rows]`)
  process.exitCode = 1
} else {
  await run()
}
