// ── XLSB Binary Record Stream ────────────────────────────────────────
// XLSB `.bin` parts are a flat sequence of records:
//   record id (1–2 bytes, 7-bit varint) + size (1–4 bytes, 7-bit varint)
//   + `size` bytes of payload.
// See [MS-XLSB] §2.1.4.

import { ParseError } from "../../errors"
import { decodeChars, Reader } from "../../xls/biff"

/**
 * Walks a `.bin` part, one record at a time, reading the current one's
 * payload in place.
 */
export class RecordReader extends Reader {
  id = 0
  private following = 0

  /** Move to the next record and bound the reads by its payload. */
  next(): boolean {
    const bin = this.buf
    let pos = this.following
    if (pos >= bin.length) return false
    let id = bin[pos++]!
    if (id & 0x80) id = (id & 0x7f) | ((bin[pos++]! & 0x7f) << 7)
    let size = 0
    for (let k = 0; k < 4; k++) {
      const b = bin[pos++]!
      size |= (b & 0x7f) << (7 * k)
      if ((b & 0x80) === 0) break
    }
    if (pos + size > bin.length) {
      throw new ParseError("Invalid XLSB: record runs past the end of its part")
    }
    this.id = id
    this.pos = pos
    this.end = this.following = pos + size
    return true
  }

  /** XLWideString: UInt32 char count + UTF-16LE units. */
  wideString(count: number = this.u32()): string {
    if (count * 2 > this.remaining()) {
      throw new ParseError("Invalid XLSB: string runs past the end of its record")
    }
    const text = decodeChars(this.buf, this.pos, count, false)
    this.skip(count * 2)
    return text
  }

  /** XLNullableWideString: like {@link wideString} but 0xFFFFFFFF means absent. */
  nullableWideString(): string {
    const count = this.u32()
    return count === 0xffffffff ? "" : this.wideString(count)
  }
}
