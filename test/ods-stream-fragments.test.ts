import { afterEach, expect, it, vi } from "vitest"
import { XmlError, ZipError } from "../src/errors"
import { streamOdsRows } from "../src/ods/stream"
import { ZipReader, ZipWriter } from "../src/zip"

const encode = (s: string) => new TextEncoder().encode(s)
const open = "<office:body><office:spreadsheet><table:table>"
const close = "</table:table></office:spreadsheet></office:body>"
const row = (text: string, repeat = 1) =>
  `<table:table-row table:number-rows-repeated="${repeat}"><table:table-cell office:value-type="string"><text:p>${text}</text:p></table:table-cell></table:table-row>`

async function ods(xml: string, compress = true) {
  const zip = new ZipWriter()
  zip.add("content.xml", encode(xml), { compress })
  zip.add("mimetype", encode("application/vnd.oasis.opendocument.spreadsheet"))
  return zip.build()
}

async function collect(bytes: Uint8Array) {
  const rows = []
  for await (const r of streamOdsRows(bytes)) rows.push(r)
  return rows
}

afterEach(() => {
  vi.restoreAllMocks()
})

it("retains UTF-8, escapes and markup across one-byte fragments", async () => {
  const text = 'İzmir&amp;東京🚲&#13;<text:s text:c="2"/>end'
  const xml = open + row(text) + close
  const bytes = encode(xml)
  let at = 0
  const stream = new ReadableStream<Uint8Array>({
    pull(c) {
      if (at === bytes.length) c.close()
      else c.enqueue(bytes.subarray(at, ++at))
    },
  })
  const read = vi.spyOn(ZipReader.prototype, "extractStream").mockReturnValue(stream)
  expect(await collect(await ods(xml))).toEqual([
    { index: 0, sheetIndex: 0, values: ["İzmir&東京🚲\r  end"] },
  ])
  expect(read).toHaveBeenCalledWith("content.xml", { verifyCrc: true })
  expect(stream.locked).toBe(false)
})

it.each(["break", "maxRows"])(
  "does not pull past a paused repeat and cancels at %s",
  async (mode) => {
    const xml = open + row("A", 50000) + row("B") + close
    let pulls = 0
    let cancelled = false
    const stream = new ReadableStream<Uint8Array>(
      {
        pull(c) {
          pulls++
          if (pulls === 1) c.enqueue(encode(open + row("A", 50000)))
          else c.error(new Error("unrequested input"))
        },
        cancel() {
          cancelled = true
        },
      },
      { highWaterMark: 0 },
    )
    vi.spyOn(ZipReader.prototype, "extractStream").mockReturnValue(stream)
    const rows = streamOdsRows(await ods(xml), mode === "maxRows" ? { maxRows: 2 } : {})
    const first = (await rows.next()).value!
    first.values[0] = "changed"
    await Promise.resolve()
    expect(pulls).toBe(1)
    expect((await rows.next()).value).toEqual({ index: 1, sheetIndex: 0, values: ["A"] })
    if (mode === "break") await rows.return(undefined)
    else expect((await rows.next()).done).toBe(true)
    expect(cancelled).toBe(true)
    expect(stream.locked).toBe(false)
  },
)

it.each(["<text:p", "<table:table-row>", "</office:body>"])(
  "rejects malformed or truncated XML ending in %s",
  async (tail) => {
    await expect(collect(await ods(open + row("ok") + tail))).rejects.toThrow(XmlError)
  },
)

it.each([true, false])("verifies the CRC on a complete read (compress %s)", async (compress) => {
  const bytes = await ods(open + row("a".repeat(20000)) + close, compress)
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  view.setUint32(view.getUint32(bytes.length - 6, true) + 16, 42, true)
  await expect(collect(bytes)).rejects.toThrow(ZipError)
})

it("keeps holes before a value and drops repeated trailing padding across rows", async () => {
  const padded =
    '<table:table-row><table:covered-table-cell table:number-columns-repeated="2"/><table:table-cell/><table:table-cell office:value-type="float" office:value="1"/><table:table-cell table:number-columns-repeated="16380"/></table:table-row>'
  const bytes = await ods(open + padded + row("next") + close)
  expect((await collect(bytes)).map((r) => r.values)).toEqual([[null, null, null, 1], ["next"]])
})
