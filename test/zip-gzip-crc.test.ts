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

it("skips optional gzip fields across chunks and releases body bytes before close", async () => {
  const gzip = new Uint8Array(
    await new Response(
      new Blob([data]).stream().pipeThrough(new CompressionStream("gzip")),
    ).arrayBuffer(),
  )
  const header = Uint8Array.of(...gzip.subarray(0, 10), 4, 0, 65, 66, 0, 0, 97, 0, 98, 0)
  header[3] = 31
  const crc = crc32(header)
  const { promise, resolve } = Promise.withResolvers<void>()
  vi.stubGlobal(
    "CompressionStream",
    class extends TransformStream<Uint8Array, Uint8Array> {
      constructor() {
        super({
          transform(_, controller) {
            for (const byte of [...header, crc, crc >>> 8]) controller.enqueue(Uint8Array.of(byte))
            controller.enqueue(gzip.subarray(10, -8))
          },
          flush(controller) {
            controller.enqueue(gzip.subarray(-8))
          },
        })
      }
    },
  )
  async function* source() {
    yield data
    await promise
  }
  const out = { crc: 0 }
  const chunks = deflateWithCrc(source(), out)
  const first = chunks.next()
  const timer = setTimeout(() => resolve(), 1000)
  try {
    const { value } = await first
    expect(value).toEqual(gzip.slice(10, -16))
  } finally {
    clearTimeout(timer)
    resolve()
  }
  expect(await Array.fromAsync(chunks)).toEqual([gzip.slice(-16, -8)])
  expect(out.crc).toBe(crc32(data))
})

it("uses raw compression if gzip is unavailable", async () => {
  const Native = CompressionStream
  vi.stubGlobal(
    "CompressionStream",
    class extends Native {
      constructor(format: CompressionFormat) {
        if (format === "gzip") throw new TypeError("Unsupported format")
        super(format)
      }
    },
  )
  const out = { crc: 0 }
  const chunks = await Array.fromAsync(deflateWithCrc([data], out))
  expect(out.crc).toBe(crc32(data))
  const stream = new Blob(chunks as BlobPart[])
    .stream()
    .pipeThrough(new DecompressionStream("deflate-raw"))
  expect(new Uint8Array(await new Response(stream).arrayBuffer())).toEqual(data)
})

it("preserves a falsy source rejection across compression", async () => {
  async function* source() {
    yield data
    throw 0
  }
  await expect(Array.fromAsync(deflateWithCrc(source(), { crc: 0 }))).rejects.toBe(0)
})

it.each([[0], [31, 139, 8, 32], [31, 139, 8, 0, 0, 0, 0, 0, 0, 0, 3, 0]])(
  "rejects malformed or truncated gzip framing (%i)",
  async (...bytes) => {
    vi.stubGlobal(
      "CompressionStream",
      class extends TransformStream<Uint8Array, Uint8Array> {
        constructor() {
          super({
            transform(_, controller) {
              controller.enqueue(Uint8Array.from(bytes))
            },
          })
        }
      },
    )
    await expect(Array.fromAsync(deflateWithCrc([data], { crc: 0 }))).rejects.toThrow(/gzip/)
  },
)
