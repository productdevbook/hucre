import { describe, expect, it } from "vitest"
import { streamNdjsonRows } from "../src/json/stream"

const encoder = new TextEncoder()

const chunked = (...chunks: Uint8Array[]) =>
  new ReadableStream<Uint8Array>({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(chunk)
      controller.close()
    },
  })

describe("streamNdjsonRows chunk boundaries", () => {
  it("keeps a split character in its own stream when two streams interleave", async () => {
    const open = () => {
      const bytes = encoder.encode('{"a":1}\n{"a":"é"}\n')
      const split = bytes.indexOf(0xc3) + 1
      return streamNdjsonRows(chunked(bytes.subarray(0, split), bytes.subarray(split)))
    }
    const one = open()
    const two = open()
    await one.next()
    await two.next()

    expect((await one.next()).value).toEqual({ a: "é" })
    expect((await two.next()).value).toEqual({ a: "é" })
  })

  it("does not carry an abandoned stream's partial character into the next one", async () => {
    const abandoned = streamNdjsonRows(chunked(new Uint8Array([...encoder.encode("{}\n"), 0xc3])))
    await abandoned.next()
    await abandoned.return()

    const rows = await Array.fromAsync(streamNdjsonRows(chunked(encoder.encode('{"a":1}'))))
    expect(rows).toEqual([{ a: 1 }])
  })

  it("splits lines the same way at every chunk boundary", async () => {
    const bytes = encoder.encode('\uFEFF{"a":"é€😀"}\r\n\r\n{"a":2}\n{"a":3}')
    for (let split = 1; split < bytes.length; split++) {
      const stream = chunked(bytes.subarray(0, split), bytes.subarray(split))
      expect(await Array.fromAsync(streamNdjsonRows(stream))).toEqual([
        { a: "é€😀" },
        { a: 2 },
        { a: 3 },
      ])
    }
  })
})
