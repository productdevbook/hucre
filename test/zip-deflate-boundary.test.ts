// ── DeflateBoundaryScanner ───────────────────────────────────────────
// The scanner must report the exact byte where a raw-DEFLATE stream ends,
// however the input is chunked, and must reject malformed framing loudly
// instead of guessing a boundary. Valid streams come from
// CompressionStream or are hand-built and checked against
// DecompressionStream; malformed ones are hand-built bit by bit so each
// hits one specific RFC 1951 violation.

import { describe, expect, it } from "vitest"
import { ZipError } from "../src/errors"
import { DeflateBoundaryScanner } from "../src/zip/deflate-boundary"

/** LSB-first bit packer, as RFC 1951 §3.1.1 lays bits into bytes. */
class Bits {
  private readonly out: number[] = []
  private acc = 0
  private n = 0

  /** Write a non-Huffman field (value LSB first). */
  put(value: number, count: number): this {
    for (let i = 0; i < count; i++) {
      this.acc |= ((value >>> i) & 1) << this.n
      if (++this.n === 8) {
        this.out.push(this.acc)
        this.acc = 0
        this.n = 0
      }
    }
    return this
  }

  /** Write a Huffman code (MSB of the code first). */
  code(value: number, len: number): this {
    for (let i = len - 1; i >= 0; i--) this.put((value >>> i) & 1, 1)
    return this
  }

  bytes(): Uint8Array {
    return new Uint8Array(this.n > 0 ? [...this.out, this.acc] : this.out)
  }
}

/** Fixed-Huffman literal/length code (RFC 1951 §3.2.6). */
function fixedLit(b: Bits, sym: number): Bits {
  if (sym < 144) return b.code(0x30 + sym, 8)
  if (sym < 256) return b.code(0x190 + sym - 144, 9)
  if (sym < 280) return b.code(sym - 256, 7)
  return b.code(0xc0 + sym - 280, 8)
}

const CODE_LENGTH_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15]

/**
 * Start a dynamic block whose code-length alphabet is complete (so zlib
 * accepts it): symbols 0..12 get 4-bit codes 0..12, symbols 13..18 get
 * 5-bit codes 26..31.
 */
function dynHeader(bfinal: 0 | 1, hlit: number, hdist: number): Bits {
  const b = new Bits().put(bfinal, 1).put(2, 2)
  b.put(hlit - 257, 5)
    .put(hdist - 1, 5)
    .put(19 - 4, 4)
  for (const sym of CODE_LENGTH_ORDER) b.put(sym < 13 ? 4 : 5, 3)
  return b
}
const cl = (b: Bits, sym: number, extraBits = 0, extra = 0): Bits => {
  if (sym < 13) b.code(sym, 4)
  else b.code(26 + sym - 13, 5)
  if (extraBits) b.put(extra, extraBits)
  return b
}
/** Emit `count` zero code lengths using symbol 18 (11..138 each). */
function zeros(b: Bits, count: number): Bits {
  while (count > 0) {
    const n = Math.min(count, 138)
    if (n < 11) throw new Error("test helper: remainder below 11")
    cl(b, 18, 7, n - 11)
    count -= n
  }
  return b
}

/** Feed `bytes` in `chunk`-sized pieces; return the absolute end offset or null. */
function scan(bytes: Uint8Array, chunk = bytes.length || 1): number | null {
  const s = new DeflateBoundaryScanner()
  for (let at = 0; at < bytes.length; at += chunk) {
    const r = s.feed(bytes.subarray(at, at + chunk))
    if (r !== null) return at + r
  }
  return null
}

function scanError(bytes: Uint8Array): string {
  try {
    scan(bytes)
  } catch (e) {
    expect(e).toBeInstanceOf(ZipError)
    return (e as Error).message
  }
  throw new Error("expected the scanner to throw")
}

async function pipe(bytes: Uint8Array, t: CompressionStream | DecompressionStream) {
  const out = await new Response(new Blob([bytes.slice()]).stream().pipeThrough(t)).arrayBuffer()
  return new Uint8Array(out)
}
const deflate = (b: Uint8Array) => pipe(b, new CompressionStream("deflate-raw"))
const inflate = (b: Uint8Array) => pipe(b, new DecompressionStream("deflate-raw"))

function withJunk(bytes: Uint8Array): Uint8Array<ArrayBuffer> {
  const out = new Uint8Array(bytes.length + 5)
  out.set(bytes)
  out.set([0x50, 0x4b, 0x07, 0x08, 0xff], bytes.length)
  return out
}

/** Deterministic xorshift PRNG so failures reproduce. */
function rng(seed: number): () => number {
  let x = seed >>> 0 || 1
  return () => {
    x ^= x << 13
    x ^= x >>> 17
    x ^= x << 5
    return (x >>> 0) / 0x1_0000_0000
  }
}

describe("DeflateBoundaryScanner: valid streams", () => {
  it("finds the end of stored blocks of incompressible bytes, one byte at a time", async () => {
    const r = rng(1)
    const raw = new Uint8Array(70_000).map(() => (r() * 256) | 0)
    const z = await deflate(raw)
    // Stored framing: compressed is barely larger than the input.
    expect(z.length).toBeLessThan(raw.length + 64)
    expect(scan(withJunk(z), 1)).toBe(z.length)
    expect(scan(withJunk(z), 4093)).toBe(z.length)
  })

  it("decodes long (>9-bit) Huffman codes, split across 1-byte chunks", async () => {
    // A steep geometric distribution over all 256 byte values gives rare
    // symbols codes longer than the 9-bit fast table.
    const r = rng(7)
    const raw = new Uint8Array(200_000).map(() =>
      Math.min(255, Math.floor(-Math.log(1 - r()) * 12)),
    )
    const z = await deflate(raw)
    expect(z.length).toBeLessThan(raw.length * 0.8) // Huffman-coded, not stored
    expect(scan(withJunk(z), 1)).toBe(z.length)
    expect(scan(withJunk(z), 3)).toBe(z.length)
    expect(scan(withJunk(z))).toBe(z.length)
  })

  it("handles empty stored blocks, non-final and final", async () => {
    const z = new Uint8Array([0x00, 0x00, 0x00, 0xff, 0xff, 0x01, 0x00, 0x00, 0xff, 0xff])
    expect(await inflate(z)).toEqual(new Uint8Array(0))
    expect(scan(withJunk(z), 1)).toBe(10)
    expect(scan(withJunk(z))).toBe(10)
  })

  it("continues past a non-final fixed block's end-of-block", async () => {
    const b = new Bits().put(0, 1).put(1, 2)
    fixedLit(b, 256)
    b.put(1, 1).put(1, 2)
    fixedLit(b, 0x41)
    fixedLit(b, 256)
    const z = b.bytes()
    expect(new TextDecoder().decode(await inflate(z))).toBe("A")
    expect(scan(withJunk(z), 1)).toBe(z.length)
  })

  it("decodes a dynamic block using the repeat-previous code (16)", async () => {
    // 65..71 and 256 get length 3 (a complete 8-code tree); one distance code.
    const b = dynHeader(1, 257, 1)
    zeros(b, 65)
    cl(b, 3)
    cl(b, 16, 2, 3) // repeat 3 six more times: 66..71
    zeros(b, 184)
    cl(b, 3) // 256
    cl(b, 1) // single distance code
    for (const sym of [65, 66, 67]) b.code(sym - 65, 3)
    b.code(7, 3) // end-of-block
    const z = b.bytes()
    expect(new TextDecoder().decode(await inflate(z))).toBe("ABC")
    expect(scan(withJunk(z), 1)).toBe(z.length)
    expect(scan(withJunk(z))).toBe(z.length)
  })

  it("decodes a 10-bit end-of-block code through the slow path", async () => {
    // Only symbol 256, length 10: an incomplete tree zlib may refuse, but
    // the scanner accepts under-subscribed sets and must still decode it.
    const b = dynHeader(1, 257, 1)
    zeros(b, 256)
    cl(b, 10)
    cl(b, 0)
    b.code(0, 10)
    const z = b.bytes()
    expect(scan(withJunk(z), 1)).toBe(z.length)
    expect(scan(withJunk(z))).toBe(z.length)
  })

  it("keeps returning offset 0 once the stream has ended", () => {
    const s = new DeflateBoundaryScanner()
    expect(s.feed(new Uint8Array([0x03, 0x00, 0xaa]))).toBe(2)
    expect(s.feed(new Uint8Array([1, 2, 3]))).toBe(0)
  })
})

describe("DeflateBoundaryScanner: malformed streams", () => {
  it("rejects block type 3", () => {
    expect(scanError(new Uint8Array([0x07]))).toMatch(/block type 3/)
  })

  it("rejects a stored length whose complement does not match", () => {
    expect(scanError(new Uint8Array([0x01, 0x05, 0x00, 0x00, 0x00]))).toMatch(/stored block length/)
  })

  it("rejects HLIT above 286", () => {
    const b = new Bits().put(1, 1).put(2, 2).put(30, 5).put(0, 5).put(0, 4)
    expect(scanError(b.bytes())).toMatch(/Invalid HLIT/)
  })

  it("rejects an all-zero code-length alphabet", () => {
    const b = new Bits().put(1, 1).put(2, 2).put(0, 5).put(0, 5).put(0, 4)
    b.put(0, 12)
    expect(scanError(b.bytes())).toMatch(/Empty code-length Huffman tree/)
  })

  it("rejects an over-subscribed code-length alphabet", () => {
    // Three code-length symbols of length 1.
    const b = new Bits().put(1, 1).put(2, 2).put(0, 5).put(0, 5).put(0, 4)
    b.put(1, 3).put(1, 3).put(1, 3).put(0, 3)
    expect(scanError(b.bytes())).toMatch(/Over-subscribed/)
  })

  it("rejects repeat-previous (16) as the first code length", () => {
    const b = dynHeader(1, 257, 1)
    cl(b, 16, 2, 0)
    expect(scanError(b.bytes())).toMatch(/repeat code at start/)
  })

  it("rejects code-length repeats that run past HLIT + HDIST", () => {
    const b = dynHeader(1, 257, 1)
    cl(b, 18, 7, 127)
    cl(b, 18, 7, 127)
    expect(scanError(b.bytes())).toMatch(/exceed declared count/)
  })

  it("rejects a dynamic block with no end-of-block code", () => {
    const b = dynHeader(1, 257, 1)
    zeros(b, 257)
    cl(b, 0)
    expect(scanError(b.bytes())).toMatch(/missing end-of-block/)
  })

  it("rejects a length symbol when the distance tree is empty", () => {
    // 256 and 257 get length 1 (codes 0 and 1); the only distance length is 0.
    const b = dynHeader(1, 258, 1)
    zeros(b, 256)
    cl(b, 1)
    cl(b, 1)
    cl(b, 0)
    b.code(1, 1) // symbol 257
    expect(scanError(b.bytes())).toMatch(/empty distance tree/)
  })

  it("rejects a bit pattern that matches no code", () => {
    // Same 10-bit-only tree as above, fed all ones.
    const b = dynHeader(1, 257, 1)
    zeros(b, 256)
    cl(b, 10)
    cl(b, 0)
    b.put(0xffff, 16)
    expect(scanError(b.bytes())).toMatch(/Invalid Huffman code/)
  })

  it.each([286, 287])("rejects fixed-block literal/length symbol %i", (sym) => {
    const b = new Bits().put(1, 1).put(1, 2)
    fixedLit(b, sym)
    b.put(0, 16)
    expect(scanError(b.bytes())).toMatch(/Invalid literal\/length symbol/)
  })

  it.each([30, 31])("rejects fixed-block distance symbol %i", (dist) => {
    const b = new Bits().put(1, 1).put(1, 2)
    fixedLit(b, 257)
    b.code(dist, 5)
    b.put(0, 16)
    expect(scanError(b.bytes())).toMatch(/Invalid distance symbol/)
  })
})
