// ── Streaming ZIP Reader ─────────────────────────────────────────────
// Parses a ZIP archive front-to-back from a ReadableStream of bytes,
// reading each entry's *local file header* instead of the central
// directory (which lives at the end of the file and would force the whole
// archive into memory).
//
// This enables true streaming for the common case: an XLSX reader can pull
// the small metadata parts (content types, rels, workbook, shared strings,
// styles) and then pipe a single target worksheet straight into a SAX
// parser without ever holding the full archive — or the full worksheet —
// in memory.
//
// Local-header streaming only works when the entry's compressed size is
// known up front (general-purpose flag bit 3 clear) and the data isn't
// Zip64-escaped. When an entry violates those assumptions the caller can
// recover the bytes consumed so far via {@link ZipStreamReader.drainToBuffer}
// and fall back to the random-access {@link ZipReader}.

import { inflateStream, assertByteLimit, byteLimitStream, STREAM_CHUNK_BYTES } from "./byte-limit"
import { verifyStreamCrc } from "./checksum"
import { inflate } from "./deflate"
import { ParseError, ZipError } from "../errors"
import { MAX_DECOMPRESSED_BYTES, MAX_INPUT_BYTES } from "../limits"
import { canInflateRaw } from "./capability"

const SIG_LOCAL_FILE = 0x04034b50
const SIG_CENTRAL_DIR = 0x02014b50
const ZIP64_SENTINEL = 0xffffffff
const FLAG_DATA_DESCRIPTOR = 0x0008

const EMPTY = new Uint8Array(0)

/**
 * Compressed bytes read from the source per pull of an entry stream.
 *
 * The stream queues one pull ahead and the decompressor holds more, so a
 * consumer that stops reading still has about this much times a few
 * already taken from the source. At 1 MiB that was 2 MiB of a 3.4 MiB
 * worksheet before backpressure could act. See #668.
 */
const ENTRY_PULL_BYTES = 64 * 1024

/** One local-file-header record surfaced by {@link ZipStreamReader.nextEntry}. */
export interface ZipStreamEntry {
  /** Entry path (e.g. `xl/worksheets/sheet1.xml`). */
  name: string
  /** Compression method — 0 (stored) or 8 (DEFLATE). */
  compressionMethod: number
  /** Compressed byte length from the local header (0 / unreliable if {@link streamable} is false). */
  compressedSize: number
  /** Uncompressed byte length from the local header. */
  uncompressedSize: number
  /** CRC of the uncompressed entry from its local header. */
  crc32: number
  /** General-purpose bit flags. */
  flags: number
  /**
   * Whether this entry can be streamed by local header alone: compressed
   * size is known (no trailing data descriptor), not Zip64-escaped, and a
   * supported compression method. When false the caller should fall back.
   */
  streamable: boolean
}

/**
 * Pull-based ZIP reader over a byte {@link ReadableStream}.
 *
 * Usage: call {@link nextEntry}; for each non-null entry, consume its body
 * with one of {@link readEntryBytes} / {@link deferEntry} / {@link entryStream} /
 * {@link skipEntry} before calling {@link nextEntry} again. {@link nextEntry}
 * returns `null` once the central directory is reached (end of entries).
 */
export class ZipStreamReader {
  private reader: ReadableStreamDefaultReader<Uint8Array>
  private leftover: Uint8Array = EMPTY
  private buffered = 0
  private readonly inputLimit: number
  /** Raw chunks pulled from the source, retained for {@link drainToBuffer}. */
  private fallbackLog: Uint8Array[] | null = []
  private borrowed: Uint8Array | null = null
  /** Bytes of the current entry's body still to be consumed. */
  private pendingBody = 0
  private bodyConsumed = true

  constructor(
    stream: ReadableStream<Uint8Array>,
    private readonly maxDecompressedBytes: number = MAX_DECOMPRESSED_BYTES,
    maxInputBytes: number = MAX_INPUT_BYTES,
  ) {
    this.inputLimit =
      Number.isFinite(maxInputBytes) && maxInputBytes > 0 ? maxInputBytes : MAX_INPUT_BYTES
    this.reader = stream.getReader()
  }

  /** Pull one more chunk from the source, logging it for fallback. */
  private async pull(): Promise<Uint8Array | null> {
    this.own()
    const { value, done } = await this.reader.read()
    if (done || !value) {
      return null
    }
    if (this.fallbackLog && value.length) {
      this.buffered += value.length
      checkInputLimit(this.buffered, this.inputLimit)
      this.fallbackLog.push(value)
    }
    this.borrowed = value
    return value
  }

  // The producer may reuse its buffer on the next pull, so whatever still
  // refers to the last chunk has to move to a copy before then.
  private own(): void {
    const source = this.borrowed
    this.borrowed = null
    const log = this.fallbackLog
    if (!source || !log) return
    const copy = new Uint8Array(source)
    if (log.at(-1) === source) log[log.length - 1] = copy
    if (this.leftover.length) {
      const at = this.leftover.byteOffset - source.byteOffset
      this.leftover = copy.subarray(at, at + this.leftover.length)
    }
  }

  /** Read exactly `n` bytes, or return null if the source ends first. */
  private async readExact(n: number, owned = false): Promise<Uint8Array | null> {
    if (n === 0) return EMPTY
    // Collect only the requested bytes. Merging each new chunk copied the
    // prefix repeatedly and could duplicate a whole archive for a split header.
    // Wait for all parts before allocating a size supplied by a local header.
    let parts: Uint8Array[] | undefined
    while (this.leftover.length < n) {
      if (this.leftover.length) {
        parts ??= []
        this.own()
        parts.push(this.fallbackLog ? this.leftover : new Uint8Array(this.leftover))
        n -= this.leftover.length
      }
      const chunk = await this.pull()
      if (!chunk) return null
      this.leftover = chunk
    }
    const out = this.leftover.subarray(0, n)
    this.leftover = this.leftover.subarray(n)
    if (parts) {
      parts.push(out)
      return concat(parts)
    }
    // Buffer.slice() aliases the source in Node.
    return owned ? new Uint8Array(out) : out
  }

  /**
   * Read the next local file header. Returns null at the central directory
   * (no more entries). Throws if the body of the previous entry was not
   * consumed.
   */
  async nextEntry(): Promise<ZipStreamEntry | null> {
    if (!this.bodyConsumed) {
      throw new ZipError("ZipStreamReader: previous entry body not consumed")
    }
    const sigBytes = await this.readExact(4)
    if (!sigBytes) return null
    const sig = readU32(sigBytes, 0)
    if (sig === SIG_CENTRAL_DIR || sig !== SIG_LOCAL_FILE) {
      // Central directory (or anything that isn't another local header) —
      // we're past the entry list.
      return null
    }
    const rest = await this.readExact(26)
    if (!rest) throw new ZipError("ZipStreamReader: truncated local file header")
    const flags = readU16(rest, 2)
    const compressionMethod = readU16(rest, 4)
    const crc32 = readU32(rest, 10)
    const compressedSize = readU32(rest, 14)
    const uncompressedSize = readU32(rest, 18)
    const nameLen = readU16(rest, 22)
    const extraLen = readU16(rest, 24)
    const nameBytes = await this.readExact(nameLen)
    if (!nameBytes) throw new ZipError("ZipStreamReader: truncated entry name")
    const name = new TextDecoder("utf-8").decode(nameBytes)
    if (extraLen > 0) {
      const extra = await this.readExact(extraLen)
      if (!extra) throw new ZipError("ZipStreamReader: truncated extra field")
    }

    const streamable =
      (flags & FLAG_DATA_DESCRIPTOR) === 0 &&
      compressedSize !== ZIP64_SENTINEL &&
      uncompressedSize !== ZIP64_SENTINEL &&
      (compressionMethod === 0 || compressionMethod === 8)

    this.pendingBody = compressedSize
    this.bodyConsumed = false

    return { name, compressionMethod, compressedSize, uncompressedSize, crc32, flags, streamable }
  }

  /** Skip the current entry's body without decompressing it. */
  async skipEntry(): Promise<void> {
    if (this.bodyConsumed) return
    await this.consumeBody()
  }

  /** Skip bytes in place, optionally retaining views for deferred decoding. */
  private async consumeBody(chunks?: Uint8Array[]): Promise<void> {
    let remaining = this.pendingBody
    while (remaining > 0) {
      while (!this.leftover.length) {
        const chunk = await this.pull()
        if (!chunk) throw new ZipError("ZipStreamReader: truncated entry body")
        this.leftover = chunk
      }
      const n = Math.min(remaining, ENTRY_PULL_BYTES, this.leftover.length)
      if (chunks) this.own() // deferred views outlive later pulls
      chunks?.push(this.leftover.subarray(0, n))
      this.leftover = this.leftover.subarray(n)
      remaining -= n
    }
    this.bodyConsumed = true
  }

  /** Read and (if DEFLATE) inflate the current entry's full body into memory. */
  async readEntryBytes(entry: ZipStreamEntry): Promise<Uint8Array> {
    if (this.bodyConsumed) throw new ZipError("ZipStreamReader: entry body already consumed")
    // Reject oversized STORE metadata before readExact joins its chunks.
    const stored = entry.compressionMethod === 0
    if (stored) assertByteLimit(this.pendingBody, this.maxDecompressedBytes)
    const compressed = await this.readExact(this.pendingBody, stored)
    if (!compressed) throw new ZipError("ZipStreamReader: truncated entry body")
    this.bodyConsumed = true
    if (stored) return compressed
    const cap =
      entry.uncompressedSize > 0
        ? Math.min(entry.uncompressedSize, this.maxDecompressedBytes)
        : this.maxDecompressedBytes
    return inflate(compressed, cap)
  }

  /**
   * Keep compressed bytes until relationships identify which part
   * to decode. Metadata can arrive before the relationships or before an
   * entry that forces fallback, so the raw archive log must stay alive.
   */
  async deferEntry(entry: ZipStreamEntry): Promise<() => ReadableStream<Uint8Array>> {
    if (this.bodyConsumed) throw new ZipError("ZipStreamReader: entry body already consumed")
    const chunks: Uint8Array[] = []
    await this.consumeBody(chunks)
    return () => {
      let at = 0
      return this.decodeEntryStream(
        entry,
        new ReadableStream<Uint8Array>({
          pull(controller) {
            if (at === chunks.length) controller.close()
            else controller.enqueue(chunks[at++])
          },
        }),
      )
    }
  }

  /**
   * Return a {@link ReadableStream} of the current entry's *decompressed*
   * bytes, pulled lazily from the source. Calling this commits to streaming
   * (the fallback log is released), so it must only be used once all
   * fallback conditions have been cleared.
   */
  entryStream(entry: ZipStreamEntry): ReadableStream<Uint8Array> {
    if (this.bodyConsumed) throw new ZipError("ZipStreamReader: entry body already consumed")
    this.fallbackLog = null // committed to streaming — stop retaining bytes
    let remaining = this.pendingBody
    // Queued chunks must be copies only if this entry needs another pull.
    const owned = this.leftover.length < remaining
    const raw = new ReadableStream<Uint8Array>({
      pull: async (controller) => {
        if (remaining <= 0) {
          this.bodyConsumed = true
          controller.close()
          return
        }
        const take = await this.readExact(Math.min(remaining, ENTRY_PULL_BYTES), owned)
        if (!take) {
          this.bodyConsumed = true
          controller.error(new ZipError("ZipStreamReader: truncated entry body"))
          return
        }
        remaining -= take.length
        controller.enqueue(take)
        if (remaining <= 0) {
          this.bodyConsumed = true
          controller.close()
        }
      },
    })
    return this.decodeEntryStream(entry, raw)
  }

  private decodeEntryStream(
    entry: ZipStreamEntry,
    raw: ReadableStream<Uint8Array>,
  ): ReadableStream<Uint8Array> {
    return verifyStreamCrc(this.decompress(entry, raw), entry.name, entry.crc32)
  }

  private decompress(
    entry: ZipStreamEntry,
    raw: ReadableStream<Uint8Array>,
  ): ReadableStream<Uint8Array> {
    if (entry.compressionMethod === 0)
      return raw.pipeThrough(byteLimitStream(this.maxDecompressedBytes))
    // Same ceiling on both branches: the declared uncompressed size when the
    // header states one, the absolute cap otherwise. The native path used to
    // enforce neither, so a bomb streamed out unbounded.
    const cap =
      entry.uncompressedSize > 0
        ? Math.min(entry.uncompressedSize, this.maxDecompressedBytes)
        : this.maxDecompressedBytes
    if (canInflateRaw()) {
      return inflateStream(raw, cap, entry.name)
    }
    // No DecompressionStream — buffer the compressed body and inflate once.
    // The result is handed on in pieces rather than as one enqueue: a
    // consumer that accumulates what it is given (`parseSaxStream` does
    // `buf += decoder.decode(chunk)`) would otherwise rebuild the very
    // string the streaming path exists to avoid, and this is the branch
    // the browser/Workers claims rest on. Same reason as the twin
    // paths in `reader.ts`. See #503.
    return new ReadableStream<Uint8Array>({
      async start(controller) {
        const chunks: Uint8Array[] = []
        const r = raw.getReader()
        for (;;) {
          const { value, done } = await r.read()
          if (done) break
          if (value) chunks.push(value)
        }
        const inflated = inflate(concat(chunks), cap)
        for (let at = 0; at < inflated.length; at += STREAM_CHUNK_BYTES) {
          controller.enqueue(
            inflated.subarray(at, Math.min(at + STREAM_CHUNK_BYTES, inflated.length)),
          )
        }
        controller.close()
      },
    })
  }

  /**
   * Reconstruct the full archive bytes (everything pulled so far plus the
   * rest of the source) so the caller can fall back to a random-access
   * reader. Only valid while the fallback log is intact (before
   * {@link entryStream} has been called).
   *
   * Buffering is bounded by `maxBytes` (default {@link MAX_INPUT_BYTES}):
   * this is the one place the streaming reader gives up on streaming and
   * holds the whole archive, so it needs the same ceiling as the buffered
   * entry points.
   */
  async drainToBuffer(maxBytes: number = this.inputLimit): Promise<Uint8Array> {
    if (!this.fallbackLog) {
      throw new ZipError("ZipStreamReader: cannot fall back after streaming started")
    }
    const cap = Number.isFinite(maxBytes) && maxBytes > 0 ? maxBytes : MAX_INPUT_BYTES
    const chunks = this.fallbackLog
    this.own()
    this.fallbackLog = null
    let total = this.buffered
    try {
      // The first pull can already have supplied the entire archive.
      // Check the logged prefix as well as each subsequent chunk.
      for (;;) {
        checkInputLimit(total, cap)
        const { value, done } = await this.reader.read()
        if (done) break
        total += value.length
        chunks.push(new Uint8Array(value))
      }
      return concat(chunks)
    } finally {
      await this.close()
    }
  }

  /**
   * Cancel the source and release the underlying reader lock. Safe to call
   * more than once, and on an already-exhausted stream. Callers must invoke
   * it when they abandon the reader (an error mid-parse, most commonly),
   * otherwise the source stays locked and whatever backs it — a socket, a
   * file handle — is never released.
   */
  async close(): Promise<void> {
    this.leftover = EMPTY
    this.fallbackLog = null
    // A tee'd branch's cancel() settles only once its sibling cancels or ends.
    this.reader.cancel().catch(() => {})
    try {
      this.reader.releaseLock()
    } catch {
      // ignore
    }
  }
}

function readU16(b: Uint8Array, off: number): number {
  return b[off] | (b[off + 1] << 8)
}

function readU32(b: Uint8Array, off: number): number {
  return (b[off] | (b[off + 1] << 8) | (b[off + 2] << 16) | (b[off + 3] << 24)) >>> 0
}

function concat(chunks: Uint8Array[]): Uint8Array {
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

function checkInputLimit(total: number, cap: number): void {
  if (total > cap) {
    throw new ParseError(
      `Input stream exceeds the maximum of ${cap} bytes. ` +
        "Raise `maxInputBytes` if the file really is this large.",
    )
  }
}
