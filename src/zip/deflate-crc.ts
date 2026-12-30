import { ZipError } from "../errors"

const GZIP_HEADER = 10
const GZIP_TRAILER = 8

/**
 * Raw DEFLATE of `source`, with the input's CRC-32 left in `out.crc`. Both come
 * from the platform's gzip encoder, whose body is the deflate-raw stream and
 * whose trailer holds the checksum, so no byte is summed in JavaScript.
 */
export async function* deflateWithCrc(
  source: AsyncIterable<Uint8Array> | Iterable<Uint8Array>,
  out: { crc: number },
): AsyncGenerator<Uint8Array> {
  const cs = new CompressionStream("gzip")
  const writer = cs.writable.getWriter()

  let pumpError: unknown
  const pump = (async () => {
    try {
      for await (const chunk of source) {
        // `ready` is what makes the producer wait when the consumer
        // stops pulling — this is the backpressure hinge.
        await writer.ready
        await writer.write(chunk as unknown as BufferSource)
      }
      await writer.close()
    } catch (err) {
      pumpError = err
      try {
        await writer.abort(err)
      } catch {
        // Already errored — nothing to salvage.
      }
    }
  })()

  const reader = cs.readable.getReader()
  let drained = false
  let header = 0
  let flags = 0
  // The trailer may straddle chunks, so hold back until 8 bytes follow.
  const held: Uint8Array[] = []
  let heldBytes = 0
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) {
        drained = true
        break
      }
      let chunk = value as Uint8Array
      if (header < GZIP_HEADER) {
        const skip = Math.min(GZIP_HEADER - header, chunk.length)
        if (header <= 3 && header + skip > 3) flags = chunk[3 - header]!
        header += skip
        chunk = chunk.subarray(skip)
      }
      if (chunk.length === 0) continue
      held.push(chunk)
      heldBytes += chunk.length
      while (heldBytes - held[0]!.length >= GZIP_TRAILER) {
        heldBytes -= held[0]!.length
        yield held.shift()!
      }
    }
  } finally {
    if (!drained) {
      try {
        await reader.cancel()
      } catch {
        // Consumer walked away; the pump rejection is swallowed above.
      }
    }
  }

  await pump
  if (pumpError) throw pumpError
  // Optional header fields would have shifted the body; no gzip encoder sets them here.
  if (flags !== 0) throw new ZipError("Unsupported gzip header from CompressionStream")

  const tail = new Uint8Array(heldBytes)
  let offset = 0
  for (const chunk of held) {
    tail.set(chunk, offset)
    offset += chunk.length
  }
  if (tail.length < GZIP_TRAILER) throw new ZipError("Truncated gzip stream from CompressionStream")
  out.crc = new DataView(tail.buffer).getUint32(tail.length - GZIP_TRAILER, true)
  if (tail.length > GZIP_TRAILER) yield tail.subarray(0, -GZIP_TRAILER)
}
