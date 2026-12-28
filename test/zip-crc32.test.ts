import { describe, expect, it } from "vitest"
import { CRC32_INIT, crc32, crc32Final, crc32Update } from "../src/zip/deflate"

/** The definition, a bit at a time — no tables to share a mistake with. */
function referenceCrc32(data: Uint8Array): number {
  let crc = 0xffffffff
  for (const byte of data) {
    crc ^= byte
    for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1
  }
  return (crc ^ 0xffffffff) >>> 0
}

/** Bytes with every value in them, high bits included. */
function bytes(length: number): Uint8Array {
  return Uint8Array.from({ length }, (_, i) => (i * 167 + (i >> 3) * 31 + 13) & 0xff)
}

// crc32Update folds eight bytes at a time and finishes with a byte loop, so
// what can go wrong sits around multiples of eight and where chunks are cut.
describe("crc32", () => {
  it("matches the standard check value", () => {
    expect(crc32(new TextEncoder().encode("123456789"))).toBe(0xcbf43926)
  })

  it("matches the definition at every length around the eight-byte step", () => {
    for (let length = 0; length <= 40; length++) {
      const data = bytes(length)
      expect(crc32(data), `${length} bytes`).toBe(referenceCrc32(data))
    }
    const large = bytes(70_001)
    expect(crc32(large)).toBe(referenceCrc32(large))
  })

  it("gives the same result wherever the data is cut into chunks", () => {
    const data = bytes(41)
    const whole = crc32(data)
    for (let cut = 0; cut <= data.length; cut++) {
      const head = crc32Update(CRC32_INIT, data.subarray(0, cut))
      expect(crc32Final(crc32Update(head, data.subarray(cut))), `cut at ${cut}`).toBe(whole)
    }
  })
})
