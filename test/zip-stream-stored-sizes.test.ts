import { describe, expect, it } from "vitest"
import { zipStreamChunks } from "../src/zip/stream-writer"
import { writeOdsStream } from "../src/ods/stream-writer"
import { readOds } from "../src/ods/reader"
import { crc32 } from "../src/zip/deflate"

const enc = new TextEncoder()

async function collect(
  stream: ReadableStream<Uint8Array> | AsyncIterable<Uint8Array>,
): Promise<Uint8Array> {
  const chunks: Uint8Array[] = []
  for await (const chunk of stream as AsyncIterable<Uint8Array>) chunks.push(chunk)
  const out = new Uint8Array(chunks.reduce((n, c) => n + c.length, 0))
  let offset = 0
  for (const chunk of chunks) {
    out.set(chunk, offset)
    offset += chunk.length
  }
  return out
}

function localHeader(buf: Uint8Array, offset = 0) {
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength)
  expect(view.getUint32(offset, true)).toBe(0x04034b50)
  return {
    flags: view.getUint16(offset + 6, true),
    method: view.getUint16(offset + 8, true),
    crc: view.getUint32(offset + 14, true),
    compressedSize: view.getUint32(offset + 18, true),
    uncompressedSize: view.getUint32(offset + 22, true),
    nameLength: view.getUint16(offset + 26, true),
    extraLength: view.getUint16(offset + 28, true),
  }
}

describe("zipStreamChunks: stored entries with known bytes", () => {
  it("writes the sizes and CRC in the local header, without a data descriptor", async () => {
    const data = enc.encode("application/vnd.oasis.opendocument.spreadsheet")
    const zip = await collect(
      zipStreamChunks([
        { path: "mimetype", data, compress: false },
        { path: "next.txt", data: enc.encode("next") },
      ]),
    )
    const header = localHeader(zip)
    expect(header.flags & 0x0008).toBe(0)
    expect(header.method).toBe(0)
    expect(header.crc).toBe(crc32(data))
    expect(header.compressedSize).toBe(data.length)
    expect(header.uncompressedSize).toBe(data.length)
    // The next local header follows the data directly, with no descriptor in between.
    localHeader(zip, 30 + header.nameLength + header.extraLength + data.length)
  })

  it("does the same in zip64 mode", async () => {
    const data = enc.encode("stored")
    const zip = await collect(
      zipStreamChunks([{ path: "a", data, compress: false }], { zip64: true }),
    )
    const header = localHeader(zip)
    expect(header.flags & 0x0008).toBe(0)
    expect(header.compressedSize).toBe(data.length)
  })
})

describe("writeOdsStream: mimetype entry", () => {
  it("stores mimetype first, with its size in the local header, as ODF requires", async () => {
    const ods = await collect(writeOdsStream([["a", 1]], { name: "data" }))
    const header = localHeader(ods)
    const name = new TextDecoder().decode(ods.subarray(30, 30 + header.nameLength))
    expect(name).toBe("mimetype")
    expect(header.extraLength).toBe(0)
    expect(header.flags & 0x0008).toBe(0)
    expect(header.compressedSize).toBe("application/vnd.oasis.opendocument.spreadsheet".length)
    const wb = await readOds(ods)
    expect(wb.sheets[0].rows).toEqual([["a", 1]])
  })
})
