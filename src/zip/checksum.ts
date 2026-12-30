import { ZipError } from "../errors"
import { crc32Update, crc32Final, CRC32_INIT } from "./deflate"

/** Validate a fully consumed part without retaining its decompressed chunks. */
export function verifyStreamCrc(
  stream: ReadableStream<Uint8Array>,
  path: string,
  expectedCrc: number,
): ReadableStream<Uint8Array> {
  if (!expectedCrc) return stream
  let state = CRC32_INIT
  let hasData = false
  return stream.pipeThrough(
    new TransformStream<Uint8Array, Uint8Array>({
      transform(chunk, controller) {
        if (chunk.length > 0) hasData = true
        state = crc32Update(state, chunk)
        controller.enqueue(chunk)
      },
      flush() {
        if (hasData) checkCrc(path, expectedCrc, crc32Final(state))
      },
    }),
  )
}

export function checkCrc(path: string, expected: number, actual: number): void {
  if (actual !== expected) {
    throw new ZipError(
      `CRC-32 mismatch for ${path}: expected 0x${expected.toString(16)}, got 0x${actual.toString(16)}`,
    )
  }
}
