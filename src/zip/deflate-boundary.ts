// ── Streaming raw-DEFLATE (RFC 1951) boundary scanner ────────────────
// Finds the exact byte offset where a raw-DEFLATE bitstream terminates
// without decompressing or buffering the payload.
//
// Why this exists: ZIP entries with general-purpose bit 3 set do not state
// their compressed size in the local header, and some producers omit the
// trailing data descriptor altogether (recording sizes only in the central
// directory). `DecompressionStream("deflate-raw")` rejects any byte past
// the final DEFLATE block as "Trailing junk" and does not report where the
// stream ended. Scanning the block framing on the fly lets `entryStream`
// cut the compressed stream at its true RFC 1951 end in O(1) memory,
// whether a data descriptor follows or not, and without ever being fooled
// by descriptor signatures inside the payload.

import { ZipError } from "../errors"

const FAST_BITS = 9
const FAST_SIZE = 1 << FAST_BITS
const FAST_MASK = FAST_SIZE - 1

const CODE_LENGTH_ORDER = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15]

const LEN_EXTRA = [
  0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0,
]

const DIST_EXTRA = [
  0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13,
]

interface FastHuffman {
  /** Indexed by 9-bit LSB-first peek; entry is `(symbol << 4) | bitLength`, or 0 for >9-bit codes. */
  fast: Int32Array
  counts: Uint16Array
  symbols: Uint16Array
  maxBits: number
}

function reverseBits(code: number, len: number): number {
  let rev = 0
  for (let i = 0; i < len; i++) {
    rev = (rev << 1) | (code & 1)
    code >>>= 1
  }
  return rev
}

function buildFastHuffman(lengths: Uint8Array, numSymbols: number): FastHuffman {
  const counts = new Uint16Array(16)
  let maxBits = 0
  for (let i = 0; i < numSymbols; i++) {
    const len = lengths[i]!
    if (len > 15) throw new ZipError("Invalid Huffman code length in DEFLATE stream")
    if (len > 0) {
      counts[len]!++
      if (len > maxBits) maxBits = len
    }
  }

  const fast = new Int32Array(FAST_SIZE)
  if (maxBits === 0) {
    return { fast, counts, symbols: new Uint16Array(0), maxBits: 0 }
  }

  // Reject over-subscribed code length sets (RFC 1951 §3.2.2).
  // Under-subscribed sets (e.g. a single 1-bit distance code) are valid.
  let left = 1
  for (let b = 1; b <= maxBits; b++) {
    left = (left << 1) - counts[b]!
    if (left < 0) throw new ZipError("Over-subscribed Huffman tree in DEFLATE stream")
  }

  const offsets = new Uint16Array(16)
  const nextCode = new Uint16Array(16)
  let code = 0
  let total = 0
  for (let b = 1; b <= maxBits; b++) {
    offsets[b] = total
    total += counts[b]!
    code = (code + counts[b - 1]!) << 1
    nextCode[b] = code
  }

  const symbols = new Uint16Array(total)
  for (let sym = 0; sym < numSymbols; sym++) {
    const len = lengths[sym]!
    if (len === 0) continue
    const idx = offsets[len]!
    offsets[len] = idx + 1
    symbols[idx] = sym
    const c = nextCode[len]!
    nextCode[len] = c + 1
    if (len <= FAST_BITS) {
      const rev = reverseBits(c, len)
      const val = (sym << 4) | len
      const step = 1 << len
      for (let i = rev; i < FAST_SIZE; i += step) fast[i] = val
    }
  }

  return { fast, counts, symbols, maxBits }
}

const FIXED_LIT_TABLE: FastHuffman = /* @__PURE__ */ (() => {
  const lens = new Uint8Array(288)
  lens.fill(8, 0, 144)
  lens.fill(9, 144, 256)
  lens.fill(7, 256, 280)
  lens.fill(8, 280, 288)
  return buildFastHuffman(lens, 288)
})()

const FIXED_DIST_TABLE: FastHuffman = /* @__PURE__ */ (() => {
  const lens = new Uint8Array(32)
  lens.fill(5)
  return buildFastHuffman(lens, 32)
})()

const enum State {
  BlockHeader = 0,
  StoredHeader = 1,
  StoredBody = 2,
  DynCounts = 3,
  DynCodeLenLengths = 4,
  DynCodeLengths = 5,
  DynRepeat = 6,
  Sym = 7,
  LenExtra = 8,
  Dist = 9,
  DistExtra = 10,
  Done = 11,
}

/**
 * Stateful RFC 1951 raw-DEFLATE boundary scanner.
 *
 * Feed consecutive compressed chunks via {@link feed}. Returns `null` while
 * the DEFLATE stream is still open, or the exact byte offset within the
 * current chunk at which the stream ends (never over-reading past that byte).
 */
export class DeflateBoundaryScanner {
  private state: State = State.BlockHeader
  private bitBuf = 0
  private bitCount = 0
  private bfinal = 0

  // Stored block state
  private readonly storedHeader = new Uint8Array(4)
  private storedHeaderPos = 0
  private storedRemaining = 0

  // Dynamic Huffman header state
  private hlit = 0
  private hdist = 0
  private hclen = 0
  private readonly clLengths = new Uint8Array(19)
  private clIdx = 0
  private clTable: FastHuffman = FIXED_LIT_TABLE
  private readonly codeLengths = new Uint8Array(320)
  private codeIdx = 0
  private totalCodes = 0
  private repeatSym = 0

  // Active block Huffman tables
  private litTable: FastHuffman = FIXED_LIT_TABLE
  private distTable: FastHuffman = FIXED_DIST_TABLE
  private extraBits = 0

  /**
   * Advance the scanner over `chunk`. Returns the byte offset inside `chunk`
   * immediately following the end of the DEFLATE stream, or `null` if more
   * bytes are needed.
   */
  feed(chunk: Uint8Array): number | null {
    const len = chunk.length
    let pos = 0

    const readBits = (n: number): number => {
      while (this.bitCount < n) {
        if (pos >= len) return -1
        this.bitBuf |= chunk[pos++]! << this.bitCount
        this.bitCount += 8
      }
      const val = this.bitBuf & ((1 << n) - 1)
      this.bitBuf >>>= n
      this.bitCount -= n
      return val
    }

    // Decode one Huffman symbol without ever pulling a byte past the symbol's
    // final bit (so at BFINAL + EOB, `pos` is the exact stream end offset).
    const decode = (table: FastHuffman): number => {
      for (;;) {
        if (this.bitCount > 0) {
          const e = table.fast[this.bitBuf & FAST_MASK]!
          if (e !== 0) {
            const bits = e & 15
            if (bits <= this.bitCount) {
              this.bitBuf >>>= bits
              this.bitCount -= bits
              return e >>> 4
            }
          } else if (this.bitCount >= FAST_BITS) {
            break
          }
        }
        if (pos >= len) return -1
        this.bitBuf |= chunk[pos++]! << this.bitCount
        this.bitCount += 8
      }

      // Code length 10..15: canonical bit-by-bit decode on the buffered bits.
      let b = this.bitBuf
      let n = this.bitCount
      let code = 0
      let first = 0
      let index = 0
      for (let bitLen = 1; bitLen <= table.maxBits; bitLen++) {
        if (n === 0) {
          if (pos >= len) return -1
          const byte = chunk[pos++]!
          this.bitBuf |= byte << this.bitCount
          this.bitCount += 8
          b = byte
          n = 8
        }
        code = (code << 1) | (b & 1)
        b >>>= 1
        n--
        const count = table.counts[bitLen]!
        if (code - count < first) {
          this.bitBuf >>>= bitLen
          this.bitCount -= bitLen
          return table.symbols[index + (code - first)]!
        }
        index += count
        first = (first + count) << 1
      }
      throw new ZipError("Invalid Huffman code in DEFLATE stream")
    }

    for (;;) {
      switch (this.state) {
        case State.BlockHeader: {
          const hdr = readBits(3)
          if (hdr < 0) return null
          this.bfinal = hdr & 1
          const btype = hdr >>> 1
          if (btype === 0) {
            // Stored block: discard padding bits to align to byte boundary.
            this.bitBuf = 0
            this.bitCount = 0
            this.storedHeaderPos = 0
            this.state = State.StoredHeader
          } else if (btype === 1) {
            this.litTable = FIXED_LIT_TABLE
            this.distTable = FIXED_DIST_TABLE
            this.state = State.Sym
          } else if (btype === 2) {
            this.state = State.DynCounts
          } else {
            throw new ZipError("Invalid DEFLATE block type 3")
          }
          break
        }

        case State.StoredHeader: {
          while (this.storedHeaderPos < 4) {
            if (pos >= len) return null
            this.storedHeader[this.storedHeaderPos++] = chunk[pos++]!
          }
          const blen = this.storedHeader[0]! | (this.storedHeader[1]! << 8)
          const bnlen = this.storedHeader[2]! | (this.storedHeader[3]! << 8)
          if ((blen ^ bnlen) !== 0xffff) {
            throw new ZipError("Invalid stored block length in DEFLATE stream")
          }
          this.storedRemaining = blen
          if (blen === 0) {
            if (this.bfinal) {
              this.state = State.Done
              return pos
            }
            this.state = State.BlockHeader
          } else {
            this.state = State.StoredBody
          }
          break
        }

        case State.StoredBody: {
          const skip = Math.min(this.storedRemaining, len - pos)
          pos += skip
          this.storedRemaining -= skip
          if (this.storedRemaining > 0) return null
          if (this.bfinal) {
            this.state = State.Done
            return pos
          }
          this.state = State.BlockHeader
          break
        }

        case State.DynCounts: {
          const counts = readBits(14)
          if (counts < 0) return null
          this.hlit = (counts & 0x1f) + 257
          this.hdist = ((counts >>> 5) & 0x1f) + 1
          this.hclen = (counts >>> 10) + 4
          if (this.hlit > 286) {
            throw new ZipError("Invalid HLIT count in dynamic DEFLATE block")
          }
          this.clLengths.fill(0)
          this.clIdx = 0
          this.state = State.DynCodeLenLengths
          break
        }

        case State.DynCodeLenLengths: {
          while (this.clIdx < this.hclen) {
            const v = readBits(3)
            if (v < 0) return null
            this.clLengths[CODE_LENGTH_ORDER[this.clIdx++]!] = v
          }
          this.clTable = buildFastHuffman(this.clLengths, 19)
          if (this.clTable.maxBits === 0) {
            throw new ZipError("Empty code-length Huffman tree in DEFLATE stream")
          }
          this.totalCodes = this.hlit + this.hdist
          this.codeLengths.fill(0, 0, this.totalCodes)
          this.codeIdx = 0
          this.state = State.DynCodeLengths
          break
        }

        case State.DynCodeLengths: {
          while (this.codeIdx < this.totalCodes) {
            const sym = decode(this.clTable)
            if (sym < 0) return null
            if (sym < 16) {
              this.codeLengths[this.codeIdx++] = sym
            } else {
              this.repeatSym = sym
              this.state = State.DynRepeat
              break
            }
          }
          if (this.state === State.DynRepeat) break
          if (this.codeLengths[256] === 0) {
            throw new ZipError("Dynamic DEFLATE block missing end-of-block symbol")
          }
          this.litTable = buildFastHuffman(this.codeLengths.subarray(0, this.hlit), this.hlit)
          this.distTable = buildFastHuffman(
            this.codeLengths.subarray(this.hlit, this.totalCodes),
            this.hdist,
          )
          this.state = State.Sym
          break
        }

        case State.DynRepeat: {
          let repeat: number
          let val: number
          if (this.repeatSym === 16) {
            const extra = readBits(2)
            if (extra < 0) return null
            if (this.codeIdx === 0) {
              throw new ZipError("Invalid repeat code at start of DEFLATE code lengths")
            }
            repeat = extra + 3
            val = this.codeLengths[this.codeIdx - 1]!
          } else if (this.repeatSym === 17) {
            const extra = readBits(3)
            if (extra < 0) return null
            repeat = extra + 3
            val = 0
          } else {
            const extra = readBits(7)
            if (extra < 0) return null
            repeat = extra + 11
            val = 0
          }
          if (this.codeIdx + repeat > this.totalCodes) {
            throw new ZipError("DEFLATE dynamic code lengths exceed declared count")
          }
          this.codeLengths.fill(val, this.codeIdx, this.codeIdx + repeat)
          this.codeIdx += repeat
          this.state = State.DynCodeLengths
          break
        }

        case State.Sym: {
          const sym = decode(this.litTable)
          if (sym < 0) return null
          if (sym < 256) continue
          if (sym === 256) {
            if (this.bfinal) {
              this.bitBuf = 0
              this.bitCount = 0
              this.state = State.Done
              return pos
            }
            this.state = State.BlockHeader
            break
          }
          if (sym > 285) {
            throw new ZipError("Invalid literal/length symbol in DEFLATE stream")
          }
          const extra = LEN_EXTRA[sym - 257]!
          if (extra > 0) {
            this.extraBits = extra
            this.state = State.LenExtra
          } else {
            this.state = State.Dist
          }
          break
        }

        case State.LenExtra: {
          if (readBits(this.extraBits) < 0) return null
          this.state = State.Dist
          break
        }

        case State.Dist: {
          if (this.distTable.maxBits === 0) {
            throw new ZipError("Distance symbol in DEFLATE block with empty distance tree")
          }
          const distSym = decode(this.distTable)
          if (distSym < 0) return null
          if (distSym > 29) {
            throw new ZipError("Invalid distance symbol in DEFLATE stream")
          }
          const extra = DIST_EXTRA[distSym]!
          if (extra > 0) {
            this.extraBits = extra
            this.state = State.DistExtra
          } else {
            this.state = State.Sym
          }
          break
        }

        case State.DistExtra: {
          if (readBits(this.extraBits) < 0) return null
          this.state = State.Sym
          break
        }

        case State.Done: {
          return pos
        }
      }
    }
  }
}
