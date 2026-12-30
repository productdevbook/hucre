import { ZipError } from "../errors"
import { CRC32_INIT, crc32Final, crc32Update } from "./deflate"

const GZIP_TRAILER = 8

// RFC 1952 optional fields may cross any number of output chunks.
function* gzipHeader(): Generator<void, void, number> {
  for (const byte of [31, 139, 8]) {
    if ((yield) !== byte) throw new ZipError("Invalid gzip header from CompressionStream")
  }
  const flags = yield
  if (flags & 224) throw new ZipError("Reserved gzip flags from CompressionStream")
  for (let i = 0; i < 6; i++) yield
  if (flags & 4) {
    const length = (yield) | ((yield) << 8)
    for (let i = 0; i < length; i++) yield
  }
  for (const flag of [8, 16]) {
    if (flags & flag) while (yield) continue
  }
  if (flags & 2) {
    yield
    yield
  }
}

export async function* deflateWithCrc(
  source: AsyncIterable<Uint8Array> | Iterable<Uint8Array>,
  out: { crc: number },
): AsyncGenerator<Uint8Array> {
  let cs: CompressionStream
  let raw = false
  let crc = CRC32_INIT
  try {
    cs = new CompressionStream("gzip")
  } catch {
    cs = new CompressionStream("deflate-raw")
    raw = true
  }
  const writer = cs.writable.getWriter()
  let failure: { reason: unknown } | undefined
  const pump = (async () => {
    try {
      for await (const chunk of source) {
        await writer.ready
        if (raw) crc = crc32Update(crc, chunk)
        await writer.write(chunk as BufferSource)
      }
      await writer.close()
    } catch (reason) {
      failure = { reason }
      await writer.abort(reason).catch(() => {})
    }
  })()

  const reader = cs.readable.getReader()
  const header = gzipHeader()
  header.next()
  let inHeader = true
  let drained = false
  let tail: Uint8Array = new Uint8Array(0)
  try {
    for (;;) {
      const { done, value } = await reader.read()
      if (done) {
        drained = true
        break
      }
      if (!value.length) continue
      if (raw) {
        yield value
        continue
      }
      let start = 0
      while (inHeader && start < value.length) {
        inHeader = !header.next(value[start++]!).done
      }
      if (start === value.length) continue
      const chunk = start ? value.subarray(start) : value
      // Release all but the last eight bytes even if the producer pauses.
      if (chunk.length >= GZIP_TRAILER) {
        if (tail.length) yield tail
        tail = new Uint8Array(chunk.subarray(-GZIP_TRAILER))
        if (chunk.length > GZIP_TRAILER) yield chunk.subarray(0, -GZIP_TRAILER)
      } else {
        const joined = new Uint8Array(tail.length + chunk.length)
        joined.set(tail)
        joined.set(chunk, tail.length)
        tail = joined.slice(-GZIP_TRAILER)
        if (joined.length > GZIP_TRAILER) yield joined.subarray(0, -GZIP_TRAILER)
      }
    }
  } catch (error) {
    throw failure ? failure.reason : error
  } finally {
    if (!drained) await reader.cancel().catch(() => {})
  }

  await pump
  if (failure) throw failure.reason
  if (raw) out.crc = crc32Final(crc)
  else {
    if (tail.length < GZIP_TRAILER)
      throw new ZipError("Truncated gzip stream from CompressionStream")
    out.crc = new DataView(tail.buffer, tail.byteOffset).getUint32(0, true)
  }
}
