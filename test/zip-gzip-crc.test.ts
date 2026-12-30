import { afterEach, expect, it, vi } from "vitest"
import { crc32 } from "../src/zip/deflate"
import { deflateWithCrc } from "../src/zip/deflate-crc"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

const encoder = new TextEncoder()
const data = encoder.encode("spreadsheet İ 東京 ".repeat(5000))

afterEach(() => vi.unstubAllGlobals())

it.each([1, 7, 8, 9, 4096])(
  "strips the gzip framing when it arrives in %i byte chunks",
  async (size) => {
    const Native = CompressionStream
    class Rechunked {
      readable: ReadableStream<Uint8Array>
      writable: WritableStream<BufferSource>
      constructor(format: CompressionFormat) {
        const native = new Native(format)
        this.writable = native.writable
        this.readable = native.readable.pipeThrough(
          new TransformStream<Uint8Array, Uint8Array>({
            transform(chunk, controller) {
              for (let at = 0; at < chunk.length; at += size) {
                controller.enqueue(chunk.slice(at, at + size))
              }
            },
          }),
        )
      }
    }
    vi.stubGlobal("CompressionStream", Rechunked)

    const out = { crc: 0 }
    const chunks: Uint8Array[] = []
    for await (const chunk of deflateWithCrc([data], out)) chunks.push(chunk.slice())

    expect(out.crc).toBe(crc32(data))
    const inflated = new Response(
      new Blob(chunks as BlobPart[]).stream().pipeThrough(new DecompressionStream("deflate-raw")),
    )
    expect(new Uint8Array(await inflated.arrayBuffer())).toEqual(data)
  },
)

it.each([true, false])(
  "writes an entry given in pieces as one (compress: %s)",
  async (compress) => {
    const whole = new ZipWriter()
    whole.add("part", data, { compress })
    const pieces = new ZipWriter()
    pieces.add("part", [data.subarray(0, 3), new Uint8Array(0), data.subarray(3)], { compress })

    const built = await pieces.build()
    expect(built).toEqual(await whole.build())
    const read = new ZipReader(built).extractStream("part", { verifyCrc: true })
    expect(new Uint8Array(await new Response(read).arrayBuffer())).toEqual(data)
  },
)
