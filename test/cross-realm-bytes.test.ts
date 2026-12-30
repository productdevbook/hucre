import { runInNewContext } from "node:vm"
import { expect, it } from "vitest"
import { jsonToWorkbook, readXlsx, streamXlsxRows, writeXlsx } from "../src/index"
import { ZipReader } from "../src/zip/reader"
import { zipStream } from "../src/zip/stream-writer"
import { ZipWriter } from "../src/zip/writer"

const ForeignBytes: Uint8ArrayConstructor = runInNewContext("Uint8Array")
const payload = new TextEncoder().encode('[{"name":"Tokyo"}]')
const bytes = ForeignBytes.of(0, ...payload, 0).subarray(1, -1)

it("decodes a foreign byte view as JSON", () => {
  expect(jsonToWorkbook(bytes).sheets[0]!.rows).toEqual([["name"], ["Tokyo"]])
})

it("accepts foreign byte views in the workbook reader", async () => {
  const data = await writeXlsx({ sheets: [{ name: "Sheet", rows: [[42]] }] })
  expect((await readXlsx(new ForeignBytes(data))).sheets[0]!.rows).toEqual([[42]])
})

it("accepts foreign byte views in the streaming workbook reader", async () => {
  const data = await writeXlsx({ sheets: [{ name: "Sheet", rows: [[42]] }] })
  expect(await Array.fromAsync(streamXlsxRows(new ForeignBytes(data)))).toEqual(
    await Array.fromAsync(streamXlsxRows(data)),
  )
})

it("distinguishes a foreign byte view from a list of ZIP chunks", async () => {
  const writer = new ZipWriter()
  writer.add("part", bytes)
  expect(await new ZipReader(await writer.build()).extract("part")).toEqual(payload)
})

it.each([true, false])("streams a foreign ZIP byte view with compress=%s", async (compress) => {
  const stream = zipStream([{ path: "part", data: bytes, compress }])
  const data = new Uint8Array(await new Response(stream).arrayBuffer())
  if (!compress) expect(data[6]! & 8).toBe(0)
  expect(await new ZipReader(data).extract("part")).toEqual(payload)
})
