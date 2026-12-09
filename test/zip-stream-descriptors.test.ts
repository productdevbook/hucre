// ── ZipStreamReader and data descriptors ─────────────────────────────
// An entry with general-purpose bit 3 set states no sizes in its local
// header; they follow the body. The reader finds the body's end by
// scanning for the descriptor (see `bodyUntilDescriptor`). These pin the
// forms it must recognise and the ways a wrong boundary must fail loudly
// rather than yield wrong bytes.

import { describe, expect, it } from "vitest"
import { ZipError } from "../src/errors"
import { crc32 } from "../src/zip/deflate"
import { DeflateBoundaryScanner } from "../src/zip/deflate-boundary"
import { zipStream } from "../src/zip/stream-writer"
import { DataDescriptorUnresolved, ZipStreamReader } from "../src/zip/stream-reader"

const enc = new TextEncoder()
const dec = new TextDecoder()

function toStream(bytes: Uint8Array, chunk = 7): ReadableStream<Uint8Array> {
  // Small, odd-sized chunks, so descriptors and signatures straddle them.
  let at = 0
  return new ReadableStream({
    pull(c) {
      if (at >= bytes.length) return c.close()
      c.enqueue(bytes.slice(at, at + chunk))
      at += chunk
    },
  })
}

async function drain(s: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  return new Uint8Array(await new Response(s).arrayBuffer())
}

async function written(
  parts: Record<string, string>,
  zip64 = false,
  compress = true,
): Promise<Uint8Array> {
  const entries = Object.entries(parts).map(([path, s]) => ({
    path,
    data: enc.encode(s),
    compress,
  }))
  return drain(zipStream(entries, { zip64 }))
}

/** Read every entry: the first `whole` read whole, the rest streamed. */
async function readAll(bytes: Uint8Array): Promise<Record<string, string>> {
  const zr = new ZipStreamReader(toStream(bytes))
  const out: Record<string, string> = {}
  let n = 0
  for (let e = await zr.nextEntry(); e; e = await zr.nextEntry()) {
    expect(e.streamable).toBe(true)
    out[e.name] =
      n++ % 2 === 0
        ? dec.decode(await zr.readEntryBytes(e))
        : dec.decode(await drain(zr.entryStream(e)))
  }
  return out
}

/** Drop the optional `PK\x07\x08` from every descriptor — the other spelling. */
function withoutDescriptorSignatures(bytes: Uint8Array): Uint8Array {
  const out: number[] = []
  for (let i = 0; i < bytes.length; i++) {
    if (
      bytes[i] === 0x50 &&
      bytes[i + 1] === 0x4b &&
      bytes[i + 2] === 0x07 &&
      bytes[i + 3] === 0x08
    ) {
      i += 3
      continue
    }
    out.push(bytes[i]!)
  }
  return new Uint8Array(out)
}

const PARTS = {
  "a.xml": "<a>" + "alpha ".repeat(300) + "</a>",
  "b.xml": "<b/>",
  "empty.txt": "",
  "c.xml": "<c>" + "gamma ".repeat(3000) + "</c>",
}

describe("ZipStreamReader reads data-descriptor entries", () => {
  it("with the descriptor signature", async () => {
    expect(await readAll(await written(PARTS))).toEqual(PARTS)
  })

  it("without it", async () => {
    // The CD offsets are now wrong, which this reader never looks at.
    expect(await readAll(withoutDescriptorSignatures(await written(PARTS)))).toEqual(PARTS)
  })

  it("in the ZIP64 form, with and without the signature", async () => {
    const bytes = await written(PARTS, true)
    expect(await readAll(bytes)).toEqual(PARTS)
    expect(await readAll(withoutDescriptorSignatures(bytes))).toEqual(PARTS)
  })

  it("skips them", async () => {
    const zr = new ZipStreamReader(toStream(await written(PARTS)))
    const names: string[] = []
    for (let e = await zr.nextEntry(); e; e = await zr.nextEntry()) {
      names.push(e.name)
      if (e.name === "c.xml") expect(dec.decode(await zr.readEntryBytes(e))).toBe(PARTS["c.xml"])
      else await zr.skipEntry()
    }
    expect(names).toEqual(Object.keys(PARTS))
  })

  it("does not stream a STORE entry with a descriptor", async () => {
    // No end of its own, so a wrong boundary could not be noticed.
    const zr = new ZipStreamReader(toStream(await written(PARTS, false, false)))
    const e = await zr.nextEntry()
    expect(e?.compressionMethod).toBe(0)
    expect(e?.streamable).toBe(false)
  })
})

// ── Hand-built entries ───────────────────────────────────────────────

/** A DEFLATE stream of one stored block: the payload appears verbatim. */
function storedDeflate(payload: Uint8Array): Uint8Array {
  const out = new Uint8Array(5 + payload.length)
  out[0] = 0x01 // BFINAL, BTYPE=00
  out[1] = payload.length & 0xff
  out[2] = payload.length >>> 8
  out[3] = ~payload.length & 0xff
  out[4] = (~payload.length >>> 8) & 0xff
  out.set(payload, 5)
  return out
}

function u32(n: number): number[] {
  return [n & 0xff, (n >>> 8) & 0xff, (n >>> 16) & 0xff, (n >>> 24) & 0xff]
}

/** One bit-3 DEFLATE entry, its descriptor, then the start of a central directory. */
function descriptorEntry(name: string, body: Uint8Array, d: { crc: number; usize: number }) {
  const nameBytes = enc.encode(name)
  const header = [
    ...u32(0x04034b50),
    20,
    0,
    0x08,
    0, // flags: bit 3
    8,
    0, // DEFLATE
    0,
    0,
    0,
    0,
    ...u32(0),
    ...u32(0),
    ...u32(0),
    nameBytes.length,
    0,
    0,
    0,
  ]
  const descriptor = [...u32(0x08074b50), ...u32(d.crc), ...u32(body.length), ...u32(d.usize)]
  return new Uint8Array([
    ...header,
    ...nameBytes,
    ...body,
    ...descriptor,
    ...u32(0x02014b50),
    ...Array.from({ length: 42 }, () => 0),
  ])
}

/**
 * What a seekable ZIP64 writer leaves: bit 3 clear, the sizes in extra
 * field 0x0001, and whichever 32-bit fields `sentinel` names left at
 * 0xFFFFFFFF. zipStream always sets bit 3, so this is built by hand.
 */
function zip64LocalEntry(sentinel: { compressed: boolean; uncompressed: boolean }) {
  const payload = enc.encode("<z>" + "zeta ".repeat(200) + "</z>")
  const body = storedDeflate(payload)
  const nameBytes = enc.encode("z.xml")
  // A local header's ZIP64 extra carries both sizes whenever either is
  // the sentinel (APPNOTE 4.5.3), uncompressed first.
  const extra = new Uint8Array(4 + 16)
  const ev = new DataView(extra.buffer)
  ev.setUint16(0, 0x0001, true)
  ev.setUint16(2, 16, true)
  ev.setBigUint64(4, BigInt(payload.length), true)
  ev.setBigUint64(12, BigInt(body.length), true)
  const header = new Uint8Array(30)
  const hv = new DataView(header.buffer)
  hv.setUint32(0, 0x04034b50, true)
  hv.setUint16(8, 8, true)
  hv.setUint32(14, crc32(payload), true)
  hv.setUint32(18, sentinel.compressed ? 0xffffffff : body.length, true)
  hv.setUint32(22, sentinel.uncompressed ? 0xffffffff : payload.length, true)
  hv.setUint16(26, nameBytes.length, true)
  hv.setUint16(28, extra.length, true)
  const bytes = new Uint8Array([
    ...header,
    ...nameBytes,
    ...extra,
    ...body,
    ...u32(0x02014b50),
    ...Array.from({ length: 42 }, () => 0),
  ])
  return { bytes, payload, body }
}

describe("ZIP64 local headers with their sizes stated", () => {
  for (const [label, sentinel] of [
    ["both sizes", { compressed: true, uncompressed: true }],
    ["only the compressed size", { compressed: true, uncompressed: false }],
    ["only the uncompressed size", { compressed: false, uncompressed: true }],
  ] as const) {
    it(`streams an entry whose header leaves ${label} at the sentinel`, async () => {
      const { bytes, payload, body } = zip64LocalEntry(sentinel)
      for (const whole of [true, false]) {
        const zr = new ZipStreamReader(toStream(bytes))
        const e = (await zr.nextEntry())!
        expect(e).toMatchObject({ streamable: true, dataDescriptor: false })
        expect(e.compressedSize).toBe(body.length)
        expect(e.uncompressedSize).toBe(payload.length)
        const out = whole ? await zr.readEntryBytes(e) : await drain(zr.entryStream(e))
        expect(out).toEqual(payload)
        expect(await zr.nextEntry()).toBeNull()
      }
    })
  }

  it("refuses a sized entry read whole whose compressed size exceeds maxInputBytes before pulling its body", async () => {
    const { bytes, body } = zip64LocalEntry({ compressed: true, uncompressed: true })
    let pulled = 0
    let at = 0
    const src = new ReadableStream<Uint8Array>(
      {
        pull(c) {
          if (at >= bytes.length) return c.close()
          const end = Math.min(at + 64, bytes.length)
          pulled = end
          c.enqueue(bytes.slice(at, end))
          at = end
        },
      },
      { highWaterMark: 0 },
    )
    const cap = Math.floor(body.length / 2)
    const zr = new ZipStreamReader(src, 1024 * 1024, cap)
    const e = (await zr.nextEntry())!
    expect(e.compressedSize).toBeGreaterThan(cap)
    const before = pulled
    await expect(zr.readEntryBytes(e)).rejects.toThrow(
      new RegExp(`Input stream exceeds the maximum of ${cap} bytes`),
    )
    expect(pulled).toBe(before)
  })
})

describe("a wrong boundary fails loudly", () => {
  it("is not fooled by header signatures inside the body", async () => {
    // Stored blocks carry their payload verbatim, so the compressed body
    // itself contains `PK\x03\x04` and `PK\x07\x08` — but no size field
    // that equals its own offset.
    const payload = enc.encode("x PK\x03\x04 y PK\x07\x08 z PK\x01\x02 w")
    const body = storedDeflate(payload)
    const bytes = descriptorEntry("s.xml", body, { crc: crc32(payload), usize: payload.length })
    const zr = new ZipStreamReader(toStream(bytes, 3))
    const e = (await zr.nextEntry())!
    expect(await zr.readEntryBytes(e)).toEqual(payload)
    expect(await zr.nextEntry()).toBeNull()
  })

  it("rejects a part whose bytes do not match its descriptor", async () => {
    const payload = enc.encode("hello")
    const bytes = descriptorEntry("s.xml", storedDeflate(payload), { crc: 0x1234, usize: 5 })
    const zr = new ZipStreamReader(toStream(bytes))
    // Unresolved rather than plain damage: before the sheet the stream path
    // still holds every byte, and falls back to the buffered reader on it.
    const read = zr.readEntryBytes((await zr.nextEntry())!)
    await expect(read).rejects.toThrow(DataDescriptorUnresolved)
    await expect(read).rejects.toThrow(/does not match its data descriptor/)
  })

  it("rejects a forged descriptor inside the body instead of yielding a truncated part", async () => {
    // The payload plants a descriptor that claims to close the body at its
    // own offset, followed by a header signature — the one shape the scan
    // can be fooled by. The boundary it finds is wrong, and that has to be
    // an error, not a short read.
    const prefix = enc.encode("aaaa")
    // Body so far at the forged descriptor: 5 (block header) + prefix.
    const forgedAt = 5 + prefix.length
    const forged = new Uint8Array([
      ...u32(0x08074b50),
      ...u32(0),
      ...u32(forgedAt),
      ...u32(4),
      ...u32(0x04034b50),
    ])
    const payload = new Uint8Array([...prefix, ...forged, ...enc.encode("tail")])
    const body = storedDeflate(payload)
    const bytes = descriptorEntry("s.xml", body, { crc: crc32(payload), usize: payload.length })

    // Read whole, the cut-short body fails in the inflater before the CRC
    // can be checked. That is still the boundary being wrong, not the
    // archive, so it is Unresolved too: the stream path falls back on it.
    const whole = new ZipStreamReader(toStream(bytes))
    const read = whole.readEntryBytes((await whole.nextEntry())!)
    await expect(read).rejects.toThrow(DataDescriptorUnresolved)
    await expect(read).rejects.toMatchObject({ cause: expect.any(ZipError) })

    // Streamed, the DEFLATE boundary scanner follows the RFC 1951 block
    // framing rather than looking for a descriptor, so the forged bytes
    // inside the stored block are never mistaken for the end of the body.
    const streamed = new ZipStreamReader(toStream(bytes))
    const e = (await streamed.nextEntry())!
    expect(await drain(streamed.entryStream(e))).toEqual(payload)
    expect(await streamed.nextEntry()).toBeNull()

    // Skipped, nothing inflates the body to catch the forgery, so the skip
    // has to find the end the way a streamed body does. Cut at the forged
    // descriptor, the walk would read a "local header" out of the payload.
    const skipped = new ZipStreamReader(toStream(bytes))
    await skipped.nextEntry()
    await skipped.skipEntry()
    expect(await skipped.nextEntry()).toBeNull()
  })

  it("reads a ZIP64 descriptor as 64-bit when the local header has a ZIP64 extra", async () => {
    // The 32-bit signed form ends 8 bytes into the 64-bit one. If the
    // uncompressed size's low word spells PK\x03\x04, that form "matches"
    // too, and taking it put the walk inside the descriptor.
    const payload = enc.encode("zip64 ".repeat(20))
    const body = storedDeflate(payload)
    const name = enc.encode("a.xml")
    const extra = [0x01, 0x00, 16, 0x00, ...Array.from({ length: 16 }, () => 0)]
    const header = [
      ...u32(0x04034b50),
      45,
      0,
      0x08,
      0, // flags: bit 3
      8,
      0, // DEFLATE
      0,
      0,
      0,
      0,
      ...u32(0),
      ...u32(0xffffffff),
      ...u32(0xffffffff),
      name.length,
      0,
      extra.length,
      0,
    ]
    const descriptor = [
      ...u32(0x08074b50),
      ...u32(crc32(payload)),
      ...u32(body.length),
      ...u32(0),
      ...u32(0x04034b50), // uncompressed size, low word: a header signature
      ...u32(0),
    ]
    const first = [...header, ...name, ...extra, ...body, ...descriptor]
    const second = descriptorEntry("b.xml", storedDeflate(enc.encode("<b/>")), {
      crc: crc32(enc.encode("<b/>")),
      usize: 4,
    })
    const bytes = new Uint8Array([...first, ...second])

    const zr = new ZipStreamReader(toStream(bytes))
    const a = (await zr.nextEntry())!
    expect(dec.decode(await drain(zr.entryStream(a)))).toBe("zip64 ".repeat(20))
    const b = (await zr.nextEntry())!
    expect(b.name).toBe("b.xml")
    expect(dec.decode(await drain(zr.entryStream(b)))).toBe("<b/>")
  })

  it("needs all four signature bytes to take a boundary after a streamed entry", async () => {
    // An unsigned ZIP64 descriptor with no ZIP64 extra in the header, so
    // both widths are tried. The 12-byte form ends where the uncompressed
    // size's low word is ??\x4b\x03\x04: one byte short of a signature.
    const payload = enc.encode("unsigned ".repeat(20))
    const body = storedDeflate(payload)
    const full = descriptorEntry("a.xml", body, { crc: crc32(payload), usize: payload.length })
    const headerAndBody = full.subarray(0, 30 + "a.xml".length + body.length)
    const descriptor = [
      ...u32(crc32(payload)),
      ...u32(body.length),
      ...u32(0),
      ...u32(0x04034b00),
      ...u32(0),
    ]
    const second = descriptorEntry("b.xml", storedDeflate(enc.encode("<b/>")), {
      crc: crc32(enc.encode("<b/>")),
      usize: 4,
    })
    const bytes = new Uint8Array([...headerAndBody, ...descriptor, ...second])

    const zr = new ZipStreamReader(toStream(bytes))
    const a = (await zr.nextEntry())!
    expect(dec.decode(await drain(zr.entryStream(a)))).toBe("unsigned ".repeat(20))
    expect((await zr.nextEntry())?.name).toBe("b.xml")
  })

  it("reports a skipped bit-3 entry that is not valid DEFLATE as DataDescriptorUnresolved", async () => {
    // BTYPE=11 is reserved. The buffered reader never inflates a part it
    // does not need, so the walk failing here must leave it the fallback.
    const bytes = descriptorEntry("junk.bin", new Uint8Array([0x07, 0, 0, 0]), { crc: 0, usize: 0 })
    const zr = new ZipStreamReader(toStream(bytes))
    await zr.nextEntry()
    await expect(zr.skipEntry()).rejects.toThrow(DataDescriptorUnresolved)
  })

  it("streams a bit-3 entry with no descriptor and still advances to the next entry", async () => {
    const bytes = await written({ "a.xml": "<a>" + "alpha ".repeat(100) + "</a>", "b.xml": "<b/>" })
    const noDesc = withoutDescriptors(bytes)
    const zr = new ZipStreamReader(toStream(noDesc, 5))
    const first = (await zr.nextEntry())!
    expect(first.name).toBe("a.xml")
    expect(dec.decode(await drain(zr.entryStream(first)))).toBe(
      "<a>" + "alpha ".repeat(100) + "</a>",
    )
    const second = (await zr.nextEntry())!
    expect(second.name).toBe("b.xml")
    expect(dec.decode(await drain(zr.entryStream(second)))).toBe("<b/>")
    expect(await zr.nextEntry()).toBeNull()
  })

  it("rejects truncated or malformed DEFLATE in a streamed bit-3 entry", async () => {
    const payload = enc.encode("hello world ".repeat(50))
    const full = await drain(
      new Blob([payload]).stream().pipeThrough(new CompressionStream("deflate-raw")),
    )
    const truncated = descriptorEntry("s.xml", full.subarray(0, full.length - 4), {
      crc: 0,
      usize: payload.length,
    })
    // Cut off before the descriptor so the stream ends mid-DEFLATE.
    const cut = truncated.subarray(0, truncated.indexOf(0x50, 10))
    const zr = new ZipStreamReader(toStream(cut))
    const e = (await zr.nextEntry())!
    await expect(drain(zr.entryStream(e))).rejects.toThrow(ZipError)
  })

  it("reports a missing descriptor as DataDescriptorUnresolved, for the caller to fall back on", async () => {
    // Bit 3 set, sizes in the header, no descriptor written.
    const bytes = await written({ "a.xml": "<a/>" })
    const zr = new ZipStreamReader(toStream(withoutDescriptors(bytes)))
    const e = (await zr.nextEntry())!
    await expect(zr.readEntryBytes(e)).rejects.toThrow(DataDescriptorUnresolved)
  })
})

describe("DeflateBoundaryScanner finds the exact RFC 1951 end byte", () => {
  async function deflateRaw(data: Uint8Array): Promise<Uint8Array> {
    return drain(
      new Blob([data as Uint8Array<ArrayBuffer>])
        .stream()
        .pipeThrough(new CompressionStream("deflate-raw")),
    )
  }

  function scanInChunks(bytes: Uint8Array, chunkSize: number): number | null {
    const scanner = new DeflateBoundaryScanner()
    let total = 0
    for (let at = 0; at < bytes.length; at += chunkSize) {
      const slice = bytes.subarray(at, Math.min(at + chunkSize, bytes.length))
      const end = scanner.feed(slice)
      if (end !== null) return total + end
      total += slice.length
    }
    return null
  }

  it("matches exact end across empty, fixed, dynamic, stored, and multi-block streams at 1-byte granularity", async () => {
    const trailer = new Uint8Array([0x50, 0x4b, 0x01, 0x02, 0xff, 0xfe, 0x00, 0x01])
    // Multi-block: non-final stored block followed by final fixed-Huffman block (empty EOB).
    const p1 = enc.encode("stored block")
    const multiBlock = new Uint8Array([
      0x00, // BFINAL=0, BTYPE=00
      p1.length & 0xff,
      p1.length >>> 8,
      ~p1.length & 0xff,
      (~p1.length >>> 8) & 0xff,
      ...p1,
      0x03, // BFINAL=1, BTYPE=01, EOB=0000000
      0x00,
    ])
    // Dynamic Huffman with >9-bit codes (skewed byte frequencies over 256 symbols).
    const skewed: number[] = []
    for (let sym = 0; sym < 256; sym++) {
      const count = sym < 10 ? 400 : sym < 40 ? 40 : 1
      for (let k = 0; k < count; k++) skewed.push(sym)
    }
    const cases: Uint8Array[] = [
      await deflateRaw(new Uint8Array(0)),
      await deflateRaw(enc.encode("short")),
      await deflateRaw(enc.encode("alpha beta gamma ".repeat(500))),
      await deflateRaw(new Uint8Array(skewed)),
      storedDeflate(enc.encode("verbatim payload")),
      multiBlock,
    ]
    for (const body of cases) {
      const withTrailer = new Uint8Array([...body, ...trailer])
      for (const chunkSize of [1, 2, 3, 7, 64, withTrailer.length]) {
        expect(scanInChunks(withTrailer, chunkSize)).toBe(body.length)
      }
    }
  })

  it("rejects invalid DEFLATE framing", () => {
    // BTYPE = 3 (reserved)
    expect(() => new DeflateBoundaryScanner().feed(new Uint8Array([0x07]))).toThrow(ZipError)
    // Stored block with mismatched NLEN
    expect(() =>
      new DeflateBoundaryScanner().feed(new Uint8Array([0x01, 0x05, 0x00, 0x00, 0x00])),
    ).toThrow(ZipError)
  })
})

/** Cut every 16-byte signed descriptor out. Leaves bit 3 set and nothing after the bodies. */
function withoutDescriptors(bytes: Uint8Array): Uint8Array {
  const out: number[] = []
  for (let i = 0; i < bytes.length; i++) {
    if (
      bytes[i] === 0x50 &&
      bytes[i + 1] === 0x4b &&
      bytes[i + 2] === 0x07 &&
      bytes[i + 3] === 0x08
    ) {
      i += 15
      continue
    }
    out.push(bytes[i]!)
  }
  return new Uint8Array(out)
}
