// ── Streaming inflate for a ZIP entry body ───────────────────────────
// Turns a stream of an entry's *compressed* bytes into a stream of its
// decompressed bytes, under the same ceiling the buffered readers apply.
//
// The local-header streaming reader and the random-access reader both
// pull compressed bytes from somewhere that is not memory, and both need
// exactly this: the native `DecompressionStream` where there is one, a
// buffered pure-TS inflate where there is not, and `byteLimitStream` on
// either branch so a bomb cannot stream out unbounded.

import { byteLimitStream, STREAM_CHUNK_BYTES } from "./byte-limit"
import { canInflateRaw } from "./capability"
import { inflate } from "./deflate"
import { HucreError, ZipError } from "../errors"

/**
 * Inflate `raw` (a raw-DEFLATE body) as a stream, failing with a
 * {@link ZipError} once more than `cap` bytes have come out.
 *
 * Neither the native decompressor nor the pure-TS fallback starts reading
 * from `raw` until the consumer's first pull, so an unused stream fetches
 * nothing. Upstream read errors from `raw` propagate unchanged rather than
 * being misclassified as corrupt DEFLATE.
 *
 * `name` is the entry path, used only in error messages.
 */
export function inflateRawStream(
  raw: ReadableStream<Uint8Array>,
  cap: number,
  name: string,
): ReadableStream<Uint8Array> {
  if (canInflateRaw()) {
    return lazyNativeInflate(raw, cap, name)
  }
  return lazyBufferedInflate(raw, cap)
}

/**
 * Native `DecompressionStream("deflate-raw")` wrapped in a zero-HWM outer
 * stream so `pipeThrough` does not start pulling from `raw` until the
 * consumer pulls, while distinguishing upstream source read rejections from
 * actual DEFLATE errors.
 */
function lazyNativeInflate(
  raw: ReadableStream<Uint8Array>,
  cap: number,
  name: string,
): ReadableStream<Uint8Array> {
  let reader: ReadableStreamDefaultReader<Uint8Array> | null = null
  let rawReader: ReadableStreamDefaultReader<Uint8Array> | null = null
  let hasUpstreamError = false
  let upstreamError: unknown
  let cancelled = false

  return new ReadableStream<Uint8Array>(
    {
      async pull(controller) {
        if (!reader) {
          const upstream = raw.getReader()
          rawReader = upstream
          const trackedRaw = new ReadableStream<Uint8Array>(
            {
              async pull(rawController) {
                try {
                  const { value, done } = await upstream.read()
                  if (done) rawController.close()
                  else rawController.enqueue(value)
                } catch (err) {
                  hasUpstreamError = true
                  upstreamError = err
                  rawController.error(err)
                }
              },
              cancel(reason) {
                return upstream.cancel(reason)
              },
            },
            { highWaterMark: 0 },
          )
          const inflated = (
            trackedRaw.pipeThrough(
              new DecompressionStream("deflate-raw") as unknown as ReadableWritablePair<
                Uint8Array,
                Uint8Array
              >,
            ) as ReadableStream<Uint8Array>
          ).pipeThrough(byteLimitStream(cap))
          reader = inflated.getReader()
        }
        try {
          const { value, done } = await reader.read()
          if (cancelled) return
          if (done) controller.close()
          else controller.enqueue(value)
        } catch (err) {
          if (cancelled) return
          // Re-raise source I/O rejections unchanged; wrap bare TypeErrors
          // from DecompressionStream as typed ZipErrors.
          if (hasUpstreamError) {
            controller.error(upstreamError)
          } else if (err instanceof HucreError) {
            controller.error(err)
          } else {
            controller.error(new ZipError(`Invalid DEFLATE data in ${name}`, { cause: err }))
          }
        }
      },
      cancel(reason) {
        cancelled = true
        // Cancel the upstream raw reader directly so cancellation reaches
        // the source synchronously instead of waiting for microtask hops
        // back through byteLimitStream and DecompressionStream.
        const up = rawReader
          ? rawReader.cancel(reason).catch(() => {})
          : raw.cancel(reason).catch(() => {})
        const down = reader ? reader.cancel(reason).catch(() => {}) : Promise.resolve()
        return Promise.all([up, down]).then(() => {})
      },
    },
    { highWaterMark: 0 },
  )
}

/**
 * Pure-TS fallback for runtimes without `DecompressionStream("deflate-raw")`.
 *
 * Buffers and inflates on the first consumer pull (never eagerly in `start`),
 * then hands the inflated bytes on in `STREAM_CHUNK_BYTES` pieces per pull so
 * downstream SAX parsing does not rebuild one giant string (see #503).
 * Cancellation stops further reads before inflation runs.
 */
function lazyBufferedInflate(
  raw: ReadableStream<Uint8Array>,
  cap: number,
): ReadableStream<Uint8Array> {
  let rawReader: ReadableStreamDefaultReader<Uint8Array> | null = null
  let inflated: Uint8Array | null = null
  let offset = 0
  let cancelled = false

  return new ReadableStream<Uint8Array>(
    {
      async pull(controller) {
        if (!inflated) {
          rawReader = raw.getReader()
          const chunks: Uint8Array[] = []
          for (;;) {
            const { value, done } = await rawReader.read()
            if (cancelled) return
            if (done) break
            if (value) chunks.push(value)
          }
          if (cancelled) return
          inflated = inflate(concat(chunks), cap)
        }
        if (cancelled) return
        if (offset >= inflated.length) {
          controller.close()
          return
        }
        const end = Math.min(offset + STREAM_CHUNK_BYTES, inflated.length)
        controller.enqueue(inflated.subarray(offset, end))
        offset = end
        if (offset >= inflated.length) controller.close()
      },
      cancel(reason) {
        cancelled = true
        if (rawReader) return rawReader.cancel(reason)
        return raw.cancel(reason)
      },
    },
    { highWaterMark: 0 },
  )
}

export function concat(chunks: Uint8Array[]): Uint8Array {
  if (chunks.length === 1) return chunks[0]!
  let total = 0
  for (const c of chunks) total += c.length
  const out = new Uint8Array(total)
  let off = 0
  for (const c of chunks) {
    out.set(c, off)
    off += c.length
  }
  return out
}
