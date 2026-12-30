// ── Decompressed-size ceiling for streaming ZIP paths ────────────────
//
// The buffered decompressors count bytes as they go and stop at
// `MAX_DECOMPRESSED_BYTES` (or the entry's declared uncompressed size,
// whichever is smaller). The streaming paths hand a native
// `DecompressionStream` straight to the consumer, which counts nothing —
// so the exact same zip bomb that the buffered reader rejects expanded
// without limit as soon as the caller used a stream. This transform puts
// the two paths back on the same footing.
//
// The check has to be on the running total, not on each chunk: a bomb
// arrives as an endless sequence of perfectly ordinary 64 KiB chunks.

import { HucreError, ZipError } from "../errors"

/** STORE entries already know their exact output size before reading the body. */
export function assertByteLimit(total: number, maxBytes: number): void {
  if (total > maxBytes) {
    throw new ZipError(`Decompressed size exceeds limit of ${maxBytes} bytes (possible zip bomb)`)
  }
}

/**
 * A pass-through {@link TransformStream} that errors the stream once more
 * than `maxBytes` decompressed bytes have flowed through it. Erroring
 * (rather than truncating) means the consumer sees a typed
 * {@link ZipError} instead of a silently short read.
 */
export function byteLimitStream(maxBytes: number): TransformStream<Uint8Array, Uint8Array> {
  let total = 0
  return new TransformStream<Uint8Array, Uint8Array>({
    transform(chunk, controller) {
      total += chunk.length
      assertByteLimit(total, maxBytes)
      controller.enqueue(chunk)
    },
  })
}

/**
 * How much of an already-in-memory entry one chunk of its stream holds.
 *
 * `DecompressionStream` hands back pieces of its own accord, but the two
 * paths that do not decompress — a STORE entry, and the fallback inflate
 * that returns a whole buffer — had nothing to divide and enqueued the
 * entry in one go. A consumer that accumulates what it is given then
 * gets the entire entry as one chunk: `parseSaxStream` does
 * `buf += decoder.decode(chunk)`, so a 589 MB stored worksheet rebuilt
 * the 512 MB string the streaming path exists to avoid, and the reader
 * for the files in #503 would have failed on exactly the ones it was
 * added for. Nothing here is copied — each chunk is a `subarray` view.
 *
 * 1 MiB is small enough to keep any one string far from the ceiling and
 * large enough that the per-chunk overhead does not show up in a
 * measurement.
 */
export const STREAM_CHUNK_BYTES: number = 1024 * 1024

/** Emit an in-memory buffer as a stream of {@link STREAM_CHUNK_BYTES} pieces. */
export function chunkedStream(
  data: Uint8Array,
  maxBytes: number = data.length,
): ReadableStream<Uint8Array> {
  let offset = 0
  return new ReadableStream<Uint8Array>({
    pull(controller) {
      if (offset === 0) assertByteLimit(data.length, maxBytes)
      if (offset >= data.length) {
        controller.close()
        return
      }
      const end = Math.min(offset + STREAM_CHUNK_BYTES, data.length)
      controller.enqueue(data.subarray(offset, end))
      offset = end
    },
  })
}

/** Enforce the buffered reader's byte and error contracts while inflating.
 * Native decoders may reject malformed DEFLATE data with a bare TypeError.
 * Only catch reads, so errors from downstream XML handlers are untouched. */
export function inflateStream(
  input: ReadableStream<Uint8Array>,
  maxBytes: number,
  path: string,
): ReadableStream<Uint8Array> {
  const reader = input
    .pipeThrough(
      new DecompressionStream("deflate-raw") as unknown as ReadableWritablePair<
        Uint8Array,
        Uint8Array
      >,
    )
    .getReader()
  let total = 0
  return new ReadableStream<Uint8Array>({
    async pull(controller) {
      try {
        const { done, value } = await reader.read()
        if (done) {
          controller.close()
          return
        }
        total += value.length
        assertByteLimit(total, maxBytes)
        controller.enqueue(value)
      } catch (cause) {
        controller.error(
          cause instanceof HucreError
            ? cause
            : new ZipError(`Failed to decompress ${path}`, { cause }),
        )
        await reader.cancel().catch(() => {})
      }
    },
    cancel(reason) {
      return reader.cancel(reason)
    },
  })
}
