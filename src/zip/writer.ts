// ── ZIP Archive Writer ──────────────────────────────────────────────
// Creates ZIP files from entries (path → Uint8Array).
// Supports STORE (method 0) and DEFLATE (method 8).

import { crc32, crc32Final, crc32Update, CRC32_INIT, deflate } from "./deflate"
import { canDeflateRaw } from "./capability"
import { ZipError } from "../errors"

// ── ZIP Signatures ──────────────────────────────────────────────────

const SIG_LOCAL_FILE = 0x04034b50
const SIG_CENTRAL_DIR = 0x02014b50
const SIG_END_OF_CENTRAL_DIR = 0x06054b50

// ── Compression ─────────────────────────────────────────────────────

/** An entry's bytes, whole or as consecutive pieces that are never concatenated. */
export type ZipData = Uint8Array | readonly Uint8Array[]

function concat(parts: readonly Uint8Array[]): Uint8Array {
  if (parts.length === 1) return parts[0]!
  let length = 0
  for (const part of parts) length += part.length
  const result = new Uint8Array(length)
  let offset = 0
  for (const part of parts) {
    result.set(part, offset)
    offset += part.length
  }
  return result
}

/**
 * Raw DEFLATE plus CRC-32. The platform's gzip body is the deflate-raw stream
 * between a 10-byte header and a trailer that starts with the checksum, so no
 * byte is summed in JavaScript.
 */
async function compressDeflateRaw(
  parts: readonly Uint8Array[],
): Promise<{ data: Uint8Array; crc: number }> {
  if (canDeflateRaw()) {
    try {
      // Pipe input while draining output. Leaving write() and close() promises
      // unobserved leaked rejections even after a successful TS fallback.
      const reader = new ReadableStream<Uint8Array>({
        start(controller) {
          for (const part of parts) controller.enqueue(part)
          controller.close()
        },
      })
        .pipeThrough(
          new CompressionStream("gzip") as unknown as ReadableWritablePair<Uint8Array, Uint8Array>,
        )
        .getReader()

      const chunks: Uint8Array[] = []
      for (;;) {
        const { done, value } = await reader.read()
        if (done) break
        chunks.push(value)
      }

      const gzip = concat(chunks)
      const view = new DataView(gzip.buffer, gzip.byteOffset, gzip.byteLength)
      // Optional header fields would have shifted the body; no gzip encoder sets them here.
      if (view.getUint8(3) === 0) {
        return { data: gzip.subarray(10, -8), crc: view.getUint32(gzip.length - 8, true) }
      }
    } catch {
      // Fall through to pure TS
    }
  }

  const data = concat(parts)
  return { data: deflate(data), crc: crc32(data) }
}

// ── Types ───────────────────────────────────────────────────────────

interface PendingEntry {
  path: string
  parts: readonly Uint8Array[]
  compress: boolean
}

// ── ZipWriter ───────────────────────────────────────────────────────

export class ZipWriter {
  private entries: PendingEntry[] = []
  private paths = new Set<string>()

  /** Add a file entry to the archive */
  add(path: string, data: ZipData, options?: { compress?: boolean }): void {
    // An OOXML package with two parts of one name is a file Excel refuses
    // to open, and `extract` would quietly hand back whichever came last.
    // The streaming writer has always refused this; the buffered one
    // accepted it silently. See #439 §AY.
    if (this.paths.has(path)) {
      throw new ZipError(`Duplicate ZIP entry: "${path}"`)
    }
    this.paths.add(path)
    const compress = options?.compress ?? true
    this.entries.push({ path, parts: Array.isArray(data) ? data : [data as Uint8Array], compress })
  }

  /** Build the ZIP archive */
  async build(): Promise<Uint8Array> {
    // First pass: compress all entries
    const prepared: Array<{
      path: string
      size: number
      chunks: readonly Uint8Array[]
      compressedSize: number
      method: number
      entryCrc32: number
    }> = []

    for (const entry of this.entries) {
      let size = 0
      for (const part of entry.parts) size += part.length
      let chunks = entry.parts
      let compressedSize = size
      let method = 0 // STORE
      let entryCrc32: number | undefined

      if (entry.compress && size > 0) {
        const deflated = await compressDeflateRaw(entry.parts)
        entryCrc32 = deflated.crc
        // If compressed is larger, use STORE instead
        if (deflated.data.length < size) {
          chunks = [deflated.data]
          compressedSize = deflated.data.length
          method = 8 // DEFLATE
        }
      }

      if (entryCrc32 === undefined) {
        let state = CRC32_INIT
        for (const part of entry.parts) state = crc32Update(state, part)
        entryCrc32 = crc32Final(state)
      }

      prepared.push({ path: entry.path, size, chunks, compressedSize, method, entryCrc32 })
    }

    // Calculate total size
    const encoder = new TextEncoder()
    const encodedPaths = prepared.map((e) => encoder.encode(e.path))

    // Local file headers + data
    let localSize = 0
    for (let i = 0; i < prepared.length; i++) {
      localSize += 30 + encodedPaths[i].length + prepared[i].compressedSize
    }

    // Central directory
    let centralSize = 0
    for (let i = 0; i < prepared.length; i++) {
      centralSize += 46 + encodedPaths[i].length
    }

    // End of central directory
    const eocdSize = 22

    const totalSize = localSize + centralSize + eocdSize
    const output = new Uint8Array(totalSize)
    const view = new DataView(output.buffer)

    // Write local file headers + data
    let offset = 0
    const localOffsets: number[] = []

    for (let i = 0; i < prepared.length; i++) {
      const entry = prepared[i]
      const pathBytes = encodedPaths[i]

      localOffsets.push(offset)

      // Local file header
      view.setUint32(offset, SIG_LOCAL_FILE, true)
      view.setUint16(offset + 4, 20, true) // Version needed (2.0)
      view.setUint16(offset + 6, 0, true) // General purpose flag
      view.setUint16(offset + 8, entry.method, true) // Compression method
      view.setUint16(offset + 10, 0, true) // Mod time
      view.setUint16(offset + 12, 0x0021, true) // Mod date (1980-01-01)
      view.setUint32(offset + 14, entry.entryCrc32, true)
      view.setUint32(offset + 18, entry.compressedSize, true)
      view.setUint32(offset + 22, entry.size, true)
      view.setUint16(offset + 26, pathBytes.length, true)
      view.setUint16(offset + 28, 0, true) // Extra field length

      output.set(pathBytes, offset + 30)
      offset += 30 + pathBytes.length

      for (const chunk of entry.chunks) {
        output.set(chunk, offset)
        offset += chunk.length
      }
    }

    // Write central directory
    const centralDirOffset = offset

    for (let i = 0; i < prepared.length; i++) {
      const entry = prepared[i]
      const pathBytes = encodedPaths[i]

      view.setUint32(offset, SIG_CENTRAL_DIR, true)
      view.setUint16(offset + 4, 20, true) // Version made by (2.0)
      view.setUint16(offset + 6, 20, true) // Version needed (2.0)
      view.setUint16(offset + 8, 0, true) // General purpose flag
      view.setUint16(offset + 10, entry.method, true) // Compression method
      view.setUint16(offset + 12, 0, true) // Mod time
      view.setUint16(offset + 14, 0x0021, true) // Mod date (1980-01-01)
      view.setUint32(offset + 16, entry.entryCrc32, true)
      view.setUint32(offset + 20, entry.compressedSize, true)
      view.setUint32(offset + 24, entry.size, true)
      view.setUint16(offset + 28, pathBytes.length, true)
      view.setUint16(offset + 30, 0, true) // Extra field length
      view.setUint16(offset + 32, 0, true) // File comment length
      view.setUint16(offset + 34, 0, true) // Disk number start
      view.setUint16(offset + 36, 0, true) // Internal file attributes
      view.setUint32(offset + 38, 0, true) // External file attributes
      view.setUint32(offset + 42, localOffsets[i], true)

      output.set(pathBytes, offset + 46)
      offset += 46 + pathBytes.length
    }

    const centralDirSize = offset - centralDirOffset

    // Write End of Central Directory
    view.setUint32(offset, SIG_END_OF_CENTRAL_DIR, true)
    view.setUint16(offset + 4, 0, true) // Disk number
    view.setUint16(offset + 6, 0, true) // Disk with central dir
    view.setUint16(offset + 8, prepared.length, true) // Entries on this disk
    view.setUint16(offset + 10, prepared.length, true) // Total entries
    view.setUint32(offset + 12, centralDirSize, true)
    view.setUint32(offset + 16, centralDirOffset, true)
    view.setUint16(offset + 20, 0, true) // Comment length

    return output
  }
}
