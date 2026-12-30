// Run against the built library and ONLYOFFICE Desktop Editors' converter.
// X2T=/path/to/converter/x2t node scripts/onlyoffice.mjs
import { deepStrictEqual } from "node:assert"
import { execFileSync } from "node:child_process"
import { mkdtempSync, writeFileSync, readFileSync, rmSync } from "node:fs"
import { tmpdir } from "node:os"
import { join } from "node:path"
import {
  readXlsx,
  streamXlsxRows,
  writeXlsx,
  writeOds,
  writeOdsStream,
  writeXlsxStream,
} from "../dist/index.mjs"

const converter = process.env.X2T ?? "x2t"
const work = mkdtempSync(join(tmpdir(), "hucre-onlyoffice-"))
const rows = [
  ["Name", "Amount"],
  ["İzmir & <A>", 12],
  ["İzmir & <A>", -13],
  ["東京", 40],
]
const csv = rows.map((row) => row.join(",")).join("\n")
const sheets = [{ name: "Data", rows }]
async function drain(stream) {
  return new Uint8Array(await new Response(stream).arrayBuffer())
}
function convert(input, output) {
  execFileSync(converter, [join(work, input), join(work, output)], { timeout: 60000 })
  return readFileSync(join(work, output))
}
try {
  for (const [name, write] of [
    ["batch.xlsx", () => writeXlsx({ sheets })],
    ["stream.xlsx", () => drain(writeXlsxStream(rows, { name: "Data" }))],
    ["batch.ods", () => writeOds({ sheets })],
    ["stream.ods", () => drain(writeOdsStream(rows, { name: "Data" }))],
  ]) {
    writeFileSync(join(work, name), await write())
    const result = convert(name, name + ".csv").toString("utf8")
    deepStrictEqual(
      result
        .replace(/^\uFEFF/, "")
        .replaceAll("\r\n", "\n")
        .trimEnd(),
      csv,
    )
    console.log("ok", name)
  }
  writeFileSync(join(work, "source.csv"), "\uFEFF" + csv)
  const data = convert("source.csv", "converted.xlsx")
  deepStrictEqual((await readXlsx(data)).sheets[0].rows, rows)
  deepStrictEqual(await Array.fromAsync(streamXlsxRows(data), (row) => row.values), rows)
  console.log("ok ONLYOFFICE XLSX via readXlsx and streamXlsxRows")
} finally {
  rmSync(work, { recursive: true, force: true })
}
