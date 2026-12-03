import { describe, expect, it, vi } from "vitest"
import { ParseError, ZipError } from "../src/errors"
import { MAX_CENTRAL_DIRECTORY_BYTES } from "../src/limits"
import type { RandomAccessInput } from "../src/_types"
import { readCentralDirectory, readEocd } from "../src/zip/central-directory"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { zipStream } from "../src/zip/stream-writer"
import { ZipStreamReader } from "../src/zip/stream-reader"
import {
  RANDOM_ACCESS_WINDOW_BYTES,
  RandomAccessZip,
  randomAccessFromBlob,
} from "../src/zip/random-access"

const enc = new TextEncoder()
const dec = new TextDecoder()

/** A source over bytes in memory that records every read it serves. */
function counting(bytes: Uint8Array): RandomAccessInput & {
  reads: Array<[number, number]>
} {
  const reads: Array<[number, number]> = []
  return {
    size: bytes.length,
    reads,
    async read(offset, length) {
      reads.push([offset, length])
      return bytes.slice(offset, offset + length)
    },
  }
}

/**
 * A source that claims `size` bytes but holds only the regions planted in
 * it — zeros everywhere else. This is what a sparse file or a fabricated
 * source looks like, and why `size` cannot be what bounds an allocation.
 */
function sparse(size: number, planted: Array<[number, Uint8Array]>) {
  const reads: Array<[number, number]> = []
  return {
    size,
    reads,
    async read(offset: number, length: number): Promise<Uint8Array> {
      reads.push([offset, length])
      const out = new Uint8Array(length)
      for (const [at, bytes] of planted) {
        const from = Math.max(at, offset)
        const to = Math.min(at + bytes.length, offset + length)
        if (from < to) out.set(bytes.subarray(from - at, to - at), from - offset)
      }
      return out
    },
  }
}

/**
 * Incompressible bytes from xorshift32 with a fixed seed, so runs are
 * reproducible. (An LCG's top byte is not: DEFLATE took 200 KB of it to
 * 17 KB, which would let a window test pass without testing anything.)
 */
function noise(n: number): Uint8Array {
  const out = new Uint8Array(n)
  let x = 0x9e3779b9
  for (let i = 0; i < n; i++) {
    x ^= x << 13
    x ^= x >>> 17
    x ^= x << 5
    out[i] = x & 0xff
  }
  return out
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false
  return true
}

async function drain(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  return new Uint8Array(await new Response(stream).arrayBuffer())
}

function eocd(fields: { count: number; cdSize: number; cdOffset: number }): Uint8Array {
  const b = new Uint8Array(22)
  const v = new DataView(b.buffer)
  v.setUint32(0, 0x06054b50, true)
  v.setUint16(8, Math.min(fields.count, 0xffff), true)
  v.setUint16(10, Math.min(fields.count, 0xffff), true)
  v.setUint32(12, fields.cdSize, true)
  v.setUint32(16, fields.cdOffset, true)
  return b
}

/**
 * ZIP64 record + locator claiming the given bounds, then a sentinel EOCD —
 * 98 bytes, to be planted at the very end of a source of `size` bytes.
 */
function zip64Tail(
  size: number,
  fields: { count: number; cdSize: number; cdOffset: number },
): Uint8Array {
  const recordOffset = size - 98
  const record = new Uint8Array(56)
  const rv = new DataView(record.buffer)
  rv.setUint32(0, 0x06064b50, true)
  rv.setBigUint64(24, BigInt(fields.count), true)
  rv.setBigUint64(32, BigInt(fields.count), true)
  rv.setBigUint64(40, BigInt(fields.cdSize), true)
  rv.setBigUint64(48, BigInt(fields.cdOffset), true)
  const locator = new Uint8Array(20)
  const lv = new DataView(locator.buffer)
  lv.setUint32(0, 0x07064b50, true)
  lv.setBigUint64(8, BigInt(recordOffset), true)
  const end = eocd({ count: 0xffff, cdSize: 0xffffffff, cdOffset: 0xffffffff })
  const out = new Uint8Array(56 + 20 + 22)
  out.set(record, 0)
  out.set(locator, 56)
  out.set(end, 76)
  return out
}

function sampleParts(): Record<string, Uint8Array> {
  return {
    "a.txt": enc.encode("hello"),
    "dir/b.xml": enc.encode("<x>" + "row ".repeat(5000) + "</x>"),
    "empty.bin": new Uint8Array(0),
  }
}

async function viaStreamWriter(
  parts: Record<string, Uint8Array>,
  zip64 = false,
): Promise<Uint8Array> {
  const entries = Object.entries(parts).map(([path, data]) => ({ path, data }))
  return drain(zipStream(entries, { zip64 }))
}

describe("RandomAccessZip — reads what ZipReader reads", () => {
  const layouts: Array<[string, () => Promise<Uint8Array>]> = [
    [
      "sizes in the local headers",
      async () => {
        const z = new ZipWriter()
        for (const [p, d] of Object.entries(sampleParts())) z.add(p, d)
        return z.build()
      },
    ],
    ["data descriptors on every entry", () => viaStreamWriter(sampleParts())],
    ["ZIP64 records throughout", () => viaStreamWriter(sampleParts(), true)],
  ]

  for (const [label, make] of layouts) {
    it(label, async () => {
      const bytes = await make()
      const buffered = new ZipReader(bytes)
      const zip = await RandomAccessZip.open(counting(bytes))
      for (const path of buffered.entries()) {
        expect(zip.has(path)).toBe(true)
        expect(await zip.extract(path)).toEqual(await buffered.extract(path))
        expect(await drain(zip.extractStream(path))).toEqual(await buffered.extract(path))
      }
    })
  }

  it("works through randomAccessFromBlob", async () => {
    const bytes = await viaStreamWriter(sampleParts())
    const zip = await RandomAccessZip.open(
      randomAccessFromBlob(new Blob([bytes as Uint8Array<ArrayBuffer>])),
    )
    expect(dec.decode(await zip.extract("a.txt"))).toBe("hello")
  })

  it("streams a large entry one window at a time, only as it is read", async () => {
    // Incompressible, so the compressed body is many windows long.
    const big = noise(RANDOM_ACCESS_WINDOW_BYTES * 5)
    const bytes = await viaStreamWriter({ "big.bin": big, "small.txt": enc.encode("s") })
    expect(bytes.length).toBeGreaterThan(big.length * 0.99)
    const src = counting(bytes)
    const zip = await RandomAccessZip.open(src)
    const opened = src.reads.length

    const reader = zip.extractStream("big.bin").getReader()
    expect(src.reads.length).toBe(opened) // nothing fetched before the first pull
    await reader.read()
    const afterFirst = src.reads.slice(opened).reduce((n, [, len]) => n + len, 0)
    expect(afterFirst).toBeLessThan(RANDOM_ACCESS_WINDOW_BYTES * 3)
    await reader.cancel()

    // A byte loop: vitest's deep equality takes seconds on 5 MiB.
    expect(sameBytes(await drain(zip.extractStream("big.bin")), big)).toBe(true)
    for (const [, len] of src.reads) expect(len).toBeLessThanOrEqual(RANDOM_ACCESS_WINDOW_BYTES)
  })
})

describe("RandomAccessZip — a hostile directory cannot buy an allocation", () => {
  const HUGE = 2 ** 50

  it("refuses a directory larger than the cap before reading it", async () => {
    const cdSize = 0xfffffff0
    const src = sparse(HUGE, [
      [HUGE - 22, eocd({ count: 10, cdSize, cdOffset: HUGE - 22 - cdSize - 100 })],
    ])
    // A 32-bit offset cannot point that far — use ZIP64 to place it.
    const tail = zip64Tail(HUGE, {
      count: 10,
      cdSize,
      cdOffset: HUGE - 4000 - cdSize,
    })
    const src64 = sparse(HUGE, [[HUGE - tail.length, tail]])
    await expect(RandomAccessZip.open(src64)).rejects.toThrow(
      new RegExp(`exceeds the limit of ${MAX_CENTRAL_DIRECTORY_BYTES} bytes`),
    )
    expect(Math.max(...src64.reads.map(([, n]) => n))).toBeLessThanOrEqual(
      RANDOM_ACCESS_WINDOW_BYTES,
    )
    expect(src64.reads.length).toBeLessThanOrEqual(2) // the tail, the ZIP64 record
    // The 32-bit form points before the start of the file, and says so.
    await expect(RandomAccessZip.open(src)).rejects.toThrow(ZipError)
  })

  it("refuses an entry count the directory's size cannot hold", async () => {
    const tail = zip64Tail(HUGE, { count: 2 ** 40, cdSize: 4096, cdOffset: HUGE - 8192 })
    const src = sparse(HUGE, [[HUGE - tail.length, tail]])
    await expect(RandomAccessZip.open(src)).rejects.toThrow(/claims 1099511627776 entries/)
    expect(src.reads.length).toBeLessThanOrEqual(2)
  })

  it("refuses a directory that runs past the end of the source", async () => {
    const end = eocd({ count: 1, cdSize: 1000, cdOffset: 500 })
    const src = sparse(1000, [[1000 - 22, end]])
    await expect(RandomAccessZip.open(src)).rejects.toThrow(/Central Directory extends beyond file/)
  })

  it("holds the directory to maxBufferedBytes too", async () => {
    const bytes = await viaStreamWriter(sampleParts())
    const src = counting(bytes)
    // Admits the tail read (bytes.length), then rejects tail + centralDirSize
    // before issuing the central-directory read.
    await expect(RandomAccessZip.open(src, { maxBufferedBytes: bytes.length })).rejects.toThrow(
      /Raise `maxInputBytes`/,
    )
    expect(src.reads).toEqual([[0, bytes.length]])
  })

  it("refuses an entry whose stated size would exceed the buffer budget, before reading it", async () => {
    // Bigger than the 64 KiB tail read, so the budget can admit the tail
    // and the directory and still be short of this entry.
    const bytes = await viaStreamWriter({ "a.txt": enc.encode("a"), "dir/b.xml": noise(200_000) })
    const src = counting(bytes)
    const zip = await RandomAccessZip.open(src, { maxBufferedBytes: 70_000 })
    const before = src.reads.length
    // Past the budget once the directory is counted.
    await expect(zip.extract("dir/b.xml")).rejects.toThrow(/Raise `maxInputBytes`/)
    // Only the local header was read, not the body.
    expect(src.reads.slice(before).every(([, n]) => n <= 30)).toBe(true)
  })

  it("refuses an entry whose body runs past the end of the source", async () => {
    // Patch the directory record's compressed size to something enormous.
    const bytes = await viaStreamWriter({ "a.txt": enc.encode("hello") })
    const out = bytes.slice()
    const v = new DataView(out.buffer)
    for (let i = out.length - 22; i >= 0; i--) {
      if (v.getUint32(i, true) === 0x02014b50) {
        v.setUint32(i + 20, 0x7fffffff, true)
        break
      }
    }
    const zip = await RandomAccessZip.open(counting(out))
    await expect(zip.extract("a.txt")).rejects.toThrow(/extends beyond file/)
    await expect(drain(zip.extractStream("a.txt"))).rejects.toThrow(/extends beyond file/)
  })

  it("bounds the read loop for a lying source by the entry, and stops on bad data", async () => {
    // A directory entry claiming a 1 GiB DEFLATE body in a 2^50-byte source
    // of zeros. Zeros are not valid DEFLATE, so the inflater fails on the
    // first window instead of the reader pulling a gigabyte.
    const name = enc.encode("s.xml")
    const cd = new Uint8Array(46 + name.length)
    const cv = new DataView(cd.buffer)
    cv.setUint32(0, 0x02014b50, true)
    cv.setUint16(10, 8, true)
    cv.setUint32(20, 2 ** 30, true)
    cv.setUint32(24, 2 ** 31, true)
    cv.setUint16(28, name.length, true)
    cv.setUint32(42, 0, true)
    cd.set(name, 46)
    const local = new Uint8Array(30)
    new DataView(local.buffer).setUint32(0, 0x04034b50, true)
    const cdOffset = 2 ** 31
    const tail = zip64Tail(HUGE, { count: 1, cdSize: cd.length, cdOffset })
    const src = sparse(HUGE, [
      [0, local],
      [cdOffset, cd],
      [HUGE - tail.length, tail],
    ])
    const zip = await RandomAccessZip.open(src)
    const before = src.reads.length
    await expect(drain(zip.extractStream("s.xml"))).rejects.toThrow(ZipError)
    expect(src.reads.length - before).toBeLessThan(5)
  })
})

describe("RandomAccessZip — a stored entry is held to the decompression ceiling", () => {
  /** A sparse source whose directory holds one STORE entry of the given sizes. */
  function storedEntrySource(compressedSize: number, uncompressedSize: number) {
    const HUGE = 2 ** 50
    const name = enc.encode("s.xml")
    const cd = new Uint8Array(46 + name.length + 4 + 16)
    const cv = new DataView(cd.buffer)
    cv.setUint32(0, 0x02014b50, true)
    cv.setUint16(10, 0, true) // STORE
    cv.setUint32(20, 0xffffffff, true)
    cv.setUint32(24, 0xffffffff, true)
    cv.setUint16(28, name.length, true)
    cv.setUint16(30, 4 + 16, true)
    cd.set(name, 46)
    cv.setUint16(46 + name.length, 0x0001, true)
    cv.setUint16(46 + name.length + 2, 16, true)
    cv.setBigUint64(46 + name.length + 4, BigInt(uncompressedSize), true)
    cv.setBigUint64(46 + name.length + 12, BigInt(compressedSize), true)
    const local = new Uint8Array(30)
    new DataView(local.buffer).setUint32(0, 0x04034b50, true)
    const cdOffset = HUGE - 4096
    const tail = zip64Tail(HUGE, { count: 1, cdSize: cd.length, cdOffset })
    return sparse(HUGE, [
      [0, local],
      [cdOffset, cd],
      [HUGE - tail.length, tail],
    ])
  }

  it("refuses one larger than the ceiling without reading its body", async () => {
    const src = storedEntrySource(2 ** 40, 2 ** 40)
    const zip = await RandomAccessZip.open(src)
    const before = src.reads.length
    await expect(drain(zip.extractStream("s.xml"))).rejects.toThrow(/possible zip bomb/)
    expect(src.reads.length).toBe(before)
  })

  it("stops one that runs past its declared size after a window", async () => {
    const src = storedEntrySource(2 ** 30, 10)
    const zip = await RandomAccessZip.open(src)
    const before = src.reads.length
    await expect(drain(zip.extractStream("s.xml"))).rejects.toThrow(/possible zip bomb/)
    expect(src.reads.length - before).toBeLessThanOrEqual(3)
  })

  it("holds extract to the ceiling as extractStream is, without reading the body", async () => {
    const src = storedEntrySource(5000, 5000)
    const zip = await RandomAccessZip.open(src, { maxDecompressedBytes: 1000 })
    const before = src.reads.length
    await expect(zip.extract("s.xml")).rejects.toThrow(/limit of 1000 bytes/)
    expect(src.reads.length).toBe(before)
  })

  it("is refused the same way by every reader, whole or streamed", async () => {
    // A stored entry "decompresses" to its own size, so the ceiling is a
    // ceiling on it too. Otherwise a stored part over the limit read from
    // a Uint8Array or a stream and failed from a RandomAccessInput.
    const z = new ZipWriter()
    z.add("s.xml", noise(5000), { compress: false })
    const bytes = await z.build()
    const limit = /limit of 1000 bytes/
    const buffered = new ZipReader(bytes, 1000)
    await expect(buffered.extract("s.xml")).rejects.toThrow(limit)
    expect(() => buffered.extractStream("s.xml")).toThrow(limit)
    const random = await RandomAccessZip.open(counting(bytes), { maxDecompressedBytes: 1000 })
    await expect(random.extract("s.xml")).rejects.toThrow(limit)
    await expect(drain(random.extractStream("s.xml"))).rejects.toThrow(limit)
    for (const whole of [true, false]) {
      const walk = new ZipStreamReader(new Blob([bytes as Uint8Array<ArrayBuffer>]).stream(), 1000)
      const entry = (await walk.nextEntry())!
      const read = whole ? walk.readEntryBytes(entry) : drain(walk.entryStream(entry))
      await expect(read).rejects.toThrow(limit)
    }
  })

  it("honours a lower maxDecompressedBytes", async () => {
    const src = storedEntrySource(2 ** 30, 2 ** 30)
    const zip = await RandomAccessZip.open(src, { maxDecompressedBytes: 1000 })
    await expect(drain(zip.extractStream("s.xml"))).rejects.toThrow(/limit of 1000 bytes/)
  })
})

describe("RandomAccessZip — the remaining shapes", () => {
  it("reads a part larger than one window whole, one window per read", async () => {
    const big = noise(RANDOM_ACCESS_WINDOW_BYTES * 2 + 123)
    const bytes = await viaStreamWriter({ "big.bin": big })
    const src = counting(bytes)
    const zip = await RandomAccessZip.open(src)
    expect(sameBytes(await zip.extract("big.bin"), big)).toBe(true)
    for (const [, len] of src.reads) expect(len).toBeLessThanOrEqual(RANDOM_ACCESS_WINDOW_BYTES)
  })

  it("reads an empty DEFLATE entry and a stored one", async () => {
    const z = new ZipWriter()
    z.add("empty.xml", new Uint8Array(0))
    z.add("stored.bin", enc.encode("ab"), { compress: false })
    const raw = await z.build()
    // ZipWriter writes empty inputs as STORE (method 0); set empty.xml's
    // compression method to DEFLATE (8) in both headers so the zero-size
    // DEFLATE branches in extract and extractStream are actually exercised.
    const bytes = raw.slice()
    const v = new DataView(bytes.buffer)
    v.setUint16(8, 8, true)
    const eocdRec = readEocd(bytes, 0)
    v.setUint16(eocdRec.centralDirOffset + 10, 8, true)
    const [emptyEntry, storedEntry] = readCentralDirectory(
      bytes,
      eocdRec.centralDirOffset,
      eocdRec.entryCount,
    )
    expect(emptyEntry).toMatchObject({
      fileName: "empty.xml",
      compressionMethod: 8,
      compressedSize: 0,
      uncompressedSize: 0,
    })
    expect(storedEntry).toMatchObject({ fileName: "stored.bin", compressionMethod: 0 })

    const zip = await RandomAccessZip.open(counting(bytes))
    for (const path of ["empty.xml", "stored.bin"]) {
      const expected = await new ZipReader(bytes).extract(path)
      expect(await zip.extract(path)).toEqual(expected)
      expect(await drain(zip.extractStream(path))).toEqual(expected)
    }
  })

  it("reports what ZipReader reports for a missing entry, a bad method and a bad CRC", async () => {
    const bytes = await viaStreamWriter({ "a.txt": enc.encode("hello") })
    const zip = await RandomAccessZip.open(counting(bytes))
    expect(zip.canExtract("nope")).toBe(false)
    await expect(zip.extract("nope")).rejects.toThrow(/Entry not found: nope/)

    const patched = (patch: (v: DataView, cd: number) => void) => {
      const out = bytes.slice()
      const v = new DataView(out.buffer)
      for (let i = out.length - 22; i >= 0; i--) {
        if (v.getUint32(i, true) === 0x02014b50) {
          patch(v, i)
          return out
        }
      }
      throw new Error("no directory record")
    }
    const method = await RandomAccessZip.open(
      counting(patched((v, cd) => v.setUint16(cd + 10, 99, true))),
    )
    expect(method.canExtract("a.txt")).toBe(false)
    await expect(method.extract("a.txt")).rejects.toThrow(/Unsupported compression method 99/)

    const crc = await RandomAccessZip.open(
      counting(patched((v, cd) => v.setUint32(cd + 16, 1, true))),
    )
    await expect(crc.extract("a.txt")).rejects.toThrow(/CRC-32 mismatch for a\.txt/)

    const offset = await RandomAccessZip.open(
      counting(patched((v, cd) => v.setUint32(cd + 42, bytes.length - 10, true))),
    )
    await expect(offset.extract("a.txt")).rejects.toThrow(/Local file header extends beyond file/)

    const signature = await RandomAccessZip.open(
      counting(patched((v, cd) => v.setUint32(cd + 42, 1, true))),
    )
    await expect(signature.extract("a.txt")).rejects.toThrow(/Invalid local file header signature/)
  })

  it("refuses ZIP64 end records that point nowhere", async () => {
    // A sentinel EOCD with no locator in front of it.
    const lone = new Uint8Array(22)
    lone.set(eocd({ count: 0xffff, cdSize: 0xffffffff, cdOffset: 0xffffffff }))
    await expect(RandomAccessZip.open(counting(lone))).rejects.toThrow(/locator not found/)
    // A locator pointing past the end of the source.
    const tail = zip64Tail(1000, { count: 0, cdSize: 0, cdOffset: 0 })
    new DataView(tail.buffer).setBigUint64(56 + 8, 10_000n, true)
    await expect(RandomAccessZip.open(sparse(1000, [[1000 - 98, tail]]))).rejects.toThrow(
      /record extends beyond file/,
    )
  })

  it("accepts bytes that are a view but not a Uint8Array", async () => {
    const bytes = await viaStreamWriter({ "a.txt": enc.encode("hello") })
    const src = {
      size: bytes.length,
      async read(o: number, n: number) {
        const copy = bytes.slice(o, o + n)
        return new DataView(copy.buffer) as unknown as Uint8Array
      },
    }
    expect(dec.decode(await (await RandomAccessZip.open(src)).extract("a.txt"))).toBe("hello")
    const notBytes = { size: bytes.length, read: async () => "nope" as unknown as Uint8Array }
    await expect(RandomAccessZip.open(notBytes)).rejects.toThrow(/returned string/)
  })
})

describe("the central directory is read within its bounds, by both readers", () => {
  /** Open with both readers; each must agree on the outcome. */
  async function both(bytes: Uint8Array): Promise<Array<{ has(path: string): boolean }>> {
    return [new ZipReader(bytes), await RandomAccessZip.open(counting(bytes))]
  }

  async function bothReject(bytes: Uint8Array, message: RegExp): Promise<void> {
    expect(() => new ZipReader(bytes)).toThrow(message)
    await expect(RandomAccessZip.open(counting(bytes))).rejects.toThrow(message)
  }

  async function sample(): Promise<Uint8Array> {
    const z = new ZipWriter()
    for (const [p, d] of Object.entries(sampleParts())) z.add(p, d)
    return z.build()
  }

  it("skips an EOCD signature inside the archive comment", async () => {
    // The comment is the signature, 18 zero bytes and one more: an EOCD
    // with an empty directory whose own comment does not reach the end.
    const zip = await sample()
    const comment = new Uint8Array(23)
    new DataView(comment.buffer).setUint32(0, 0x06054b50, true)
    const bytes = new Uint8Array(zip.length + comment.length)
    bytes.set(zip, 0)
    bytes.set(comment, zip.length)
    new DataView(bytes.buffer).setUint16(zip.length - 2, comment.length, true)
    for (const reader of await both(bytes)) expect(reader.has("a.txt")).toBe(true)
  })

  it("still reads an archive with bytes after its EOCD", async () => {
    const zip = await sample()
    const bytes = new Uint8Array(zip.length + 9)
    bytes.set(zip, 0)
    for (const reader of await both(bytes)) expect(reader.has("a.txt")).toBe(true)
  })

  it("refuses a record whose name, extra and comment run past the directory", async () => {
    // The last record claims one more byte of name than the directory
    // holds. The random-access reader holds only the directory, so it
    // indexed the name cut short. Refused, streamXlsxRows falls back to
    // ZipReader, whose bytes run on into the EOCD: it is bounded by the
    // file, not by a directory size it has never trusted.
    const z = new ZipWriter()
    z.add("a.txt", enc.encode("hello"))
    const bytes = await z.build()
    const view = new DataView(bytes.buffer)
    const cdOffset = view.getUint32(bytes.length - 6, true)
    view.setUint16(cdOffset + 28, view.getUint16(cdOffset + 28, true) + 1, true)
    await expect(RandomAccessZip.open(counting(bytes))).rejects.toThrow(
      /Central Directory entry extends beyond file/,
    )
  })

  it("refuses a ZIP64 extra field whose payload runs past its declared length", async () => {
    // One STORE entry whose directory record leaves the compressed size at
    // the sentinel. Its extra field is only the 0x0001 header, claiming 8
    // bytes the field does not have; the 8-byte comment after it holds
    // the true size, which a read past the field would take.
    const payload = enc.encode("hello")
    const name = enc.encode("a.txt")
    const local = new Uint8Array(30 + name.length + payload.length)
    const lv = new DataView(local.buffer)
    lv.setUint32(0, 0x04034b50, true)
    lv.setUint16(26, name.length, true)
    local.set(name, 30)
    local.set(payload, 30 + name.length)
    const cd = new Uint8Array(46 + name.length + 4 + 8)
    const cv = new DataView(cd.buffer)
    cv.setUint32(0, 0x02014b50, true)
    cv.setUint32(20, 0xffffffff, true)
    cv.setUint32(24, payload.length, true)
    cv.setUint16(28, name.length, true)
    cv.setUint16(30, 4, true)
    cv.setUint16(32, 8, true)
    cd.set(name, 46)
    cv.setUint16(46 + name.length, 0x0001, true)
    cv.setUint16(46 + name.length + 2, 8, true)
    cv.setBigUint64(46 + name.length + 4, BigInt(payload.length), true)
    const end = eocd({ count: 1, cdSize: cd.length, cdOffset: local.length })
    const bytes = new Uint8Array([...local, ...cd, ...end])
    await bothReject(bytes, /Truncated ZIP64 extra field for entry: a\.txt/)
  })
})

describe('RandomAccessZip on a runtime without DecompressionStream("deflate-raw")', () => {
  it("stops reading the source once the entry stream is cancelled", async () => {
    // Four bits of noise per byte: DEFLATE halves it, so the entry is
    // compressed (not stored) and still spans several windows.
    const z = new ZipWriter()
    z.add(
      "big.bin",
      noise(8 * RANDOM_ACCESS_WINDOW_BYTES).map((b) => b & 0x0f),
    )
    const bytes = await z.build()
    const view = new DataView(bytes.buffer)
    expect(view.getUint16(8, true)).toBe(8)
    expect(view.getUint32(18, true)).toBeGreaterThan(3 * RANDOM_ACCESS_WINDOW_BYTES)
    class NoRaw {
      constructor(format: string) {
        throw new TypeError(`unsupported format ${format}`)
      }
    }
    vi.stubGlobal("DecompressionStream", NoRaw)
    try {
      // The capability is memoized per module, so probe in a fresh registry.
      vi.resetModules()
      const fresh = await import("../src/zip/random-access")
      const src = counting(bytes)
      const zip = await fresh.RandomAccessZip.open(src)
      const before = src.reads.length
      // Nothing fetched before the first consumer pull, even after a turn.
      const idle = zip.extractStream("big.bin")
      await new Promise((resolve) => setTimeout(resolve, 20))
      expect(src.reads.length).toBe(before)
      await idle.cancel()
      expect(src.reads.length).toBe(before)

      // Hold the local-header read open while cancelling; no body read may follow.
      let releaseHeader!: () => void
      const headerPending = new Promise<void>((r) => {
        releaseHeader = r
      })
      let headerStarted!: () => void
      const sawHeader = new Promise<void>((r) => {
        headerStarted = r
      })
      const readsAfterOpen: Array<[number, number]> = []
      const gated: RandomAccessInput = {
        size: bytes.length,
        async read(offset, length) {
          readsAfterOpen.push([offset, length])
          if (offset === 0 && length === 30) {
            headerStarted()
            await headerPending
          }
          return bytes.slice(offset, offset + length)
        },
      }
      const gatedZip = await fresh.RandomAccessZip.open(gated)
      readsAfterOpen.length = 0
      const reader = gatedZip.extractStream("big.bin").getReader()
      const firstRead = reader.read()
      await sawHeader
      const cancelDone = reader.cancel()
      releaseHeader()
      await Promise.allSettled([firstRead, cancelDone])
      await new Promise((resolve) => setTimeout(resolve, 20))
      expect(readsAfterOpen).toEqual([[0, 30]])
    } finally {
      vi.unstubAllGlobals()
      vi.resetModules()
    }
  })
})

describe("RandomAccessZip — stream demand, cancellation, and error propagation", () => {
  it("does not read from the source before the first consumer pull (DEFLATE and STORE)", async () => {
    const z = new ZipWriter()
    z.add("deflate.txt", enc.encode("hello ".repeat(500)))
    z.add("store.txt", enc.encode("stored ".repeat(500)), { compress: false })
    const bytes = await z.build()
    const src = counting(bytes)
    const zip = await RandomAccessZip.open(src)
    for (const name of ["deflate.txt", "store.txt"]) {
      const before = src.reads.length
      const stream = zip.extractStream(name)
      await new Promise((resolve) => setTimeout(resolve, 20))
      expect(src.reads.length).toBe(before)
      const reader = stream.getReader()
      const first = await reader.read()
      expect(first.done).toBe(false)
      expect(src.reads.length).toBeGreaterThan(before)
      await reader.cancel()
    }
  })

  it("cancelling during the local-header read prevents any body read on the native path", async () => {
    const z = new ZipWriter()
    z.add("big.bin", enc.encode("alpha beta ".repeat(5000)))
    const bytes = await z.build()
    let releaseHeader!: () => void
    const headerPending = new Promise<void>((r) => {
      releaseHeader = r
    })
    let headerStarted!: () => void
    const sawHeader = new Promise<void>((r) => {
      headerStarted = r
    })
    const readsAfterOpen: Array<[number, number]> = []
    const gated: RandomAccessInput = {
      size: bytes.length,
      async read(offset, length) {
        readsAfterOpen.push([offset, length])
        if (offset === 0 && length === 30) {
          headerStarted()
          await headerPending
        }
        return bytes.slice(offset, offset + length)
      },
    }
    const zip = await RandomAccessZip.open(gated)
    readsAfterOpen.length = 0
    const reader = zip.extractStream("big.bin").getReader()
    const firstRead = reader.read()
    await sawHeader
    const cancelDone = reader.cancel()
    releaseHeader()
    await Promise.allSettled([firstRead, cancelDone])
    await new Promise((resolve) => setTimeout(resolve, 20))
    expect(readsAfterOpen).toEqual([[0, 30]])
  })

  it("propagates source I/O errors unchanged instead of wrapping them as invalid DEFLATE", async () => {
    const z = new ZipWriter()
    z.add("a.txt", enc.encode("hello ".repeat(500)))
    const bytes = await z.build()
    let opened = false
    const ioErr = new Error("EIO: simulated disk read failure")
    const flaky: RandomAccessInput = {
      size: bytes.length,
      async read(offset, length) {
        if (opened && offset > 0) throw ioErr
        return bytes.slice(offset, offset + length)
      },
    }
    const zip = await RandomAccessZip.open(flaky)
    opened = true
    await expect(drain(zip.extractStream("a.txt"))).rejects.toBe(ioErr)
  })
})

describe("RandomAccessZip — the read contract", () => {
  it("rejects a read that returns more than asked for", async () => {
    // What an HTTP server that ignores Range sends: the whole file.
    const bytes = await viaStreamWriter(sampleParts())
    const src: RandomAccessInput = { size: bytes.length, read: async () => bytes }
    await expect(RandomAccessZip.open(src)).rejects.toThrow(ParseError)
    await expect(RandomAccessZip.open(src)).rejects.toThrow(/exactly the bytes asked for/)
  })

  it("rejects a short read", async () => {
    const bytes = await viaStreamWriter(sampleParts())
    const src: RandomAccessInput = {
      size: bytes.length,
      read: async (o, n) => bytes.slice(o, o + n - 1),
    }
    await expect(RandomAccessZip.open(src)).rejects.toThrow(/returned \d+ bytes/)
  })

  it("keeps what it returns when the source reuses its read buffer", async () => {
    // Nothing in the contract forbids a source from handing back the same
    // buffer on every read, as a pooled file handle would.
    const z = new ZipWriter()
    for (const [p, d] of Object.entries(sampleParts())) z.add(p, d, { compress: false })
    const bytes = await z.build()
    const scratch = new Uint8Array(RANDOM_ACCESS_WINDOW_BYTES)
    const source: RandomAccessInput = {
      size: bytes.length,
      async read(offset, length) {
        scratch.set(bytes.subarray(offset, offset + length))
        return scratch.subarray(0, length)
      },
    }
    const zip = await RandomAccessZip.open(source)
    const a = await zip.extract("a.txt")
    await zip.extract("dir/b.xml")
    expect(dec.decode(a)).toBe("hello")
  })

  it("keeps what it returns when the reused buffer's slice is a view, as Node's Buffer's is", async () => {
    // `Buffer` is a `Uint8Array` whose `slice` returns a view, not a copy,
    // so copying with `.slice()` copied nothing. This file is held to Web
    // APIs (tsconfig "types": []), so the subclass stands in for Buffer.
    class ViewSlice extends Uint8Array {
      override slice(start?: number, end?: number): Uint8Array<ArrayBuffer> {
        return this.subarray(start, end)
      }
    }
    const z = new ZipWriter()
    for (const [p, d] of Object.entries(sampleParts())) z.add(p, d, { compress: false })
    const bytes = await z.build()
    const scratch = new ViewSlice(RANDOM_ACCESS_WINDOW_BYTES)
    const source: RandomAccessInput = {
      size: bytes.length,
      async read(offset, length) {
        scratch.set(bytes.subarray(offset, offset + length))
        return scratch.subarray(0, length)
      },
    }
    const zip = await RandomAccessZip.open(source)
    const a = await zip.extract("a.txt")
    await zip.extract("dir/b.xml")
    expect(dec.decode(a)).toBe("hello")
  })

  it("takes the ZIP64 end record from the tail it already read, when it is there", async () => {
    const bytes = await viaStreamWriter(sampleParts(), true)
    const source = counting(bytes)
    const zip = await RandomAccessZip.open(source)
    // The tail, then the directory: no separate read of the 56-byte record.
    expect(source.reads).toHaveLength(2)
    expect(source.reads.some(([, n]) => n === 56)).toBe(false)
    expect(zip.has("a.txt")).toBe(true)
  })

  it("charges a ZIP64 end record read outside the tail to maxBufferedBytes", async () => {
    // The record sits far before the tail; only the locator is near the end.
    const HUGE = 2 ** 40
    const tail = zip64Tail(HUGE, { count: 0, cdSize: 0, cdOffset: 0 })
    const record = tail.slice(0, 56)
    new DataView(tail.buffer).setBigUint64(56 + 8, 1000n, true)
    const tailRead = 65_557 + 20
    const planted: Array<[number, Uint8Array]> = [
      [1000, record],
      [HUGE - tail.length, tail],
    ]
    // With room for the record it opens, reading it separately...
    const roomy = sparse(HUGE, planted)
    await RandomAccessZip.open(roomy, { maxBufferedBytes: tailRead + 56 })
    expect(roomy.reads).toContainEqual([1000, 56])
    // ...and without it, it is refused before that read.
    const tight = sparse(HUGE, planted)
    await expect(RandomAccessZip.open(tight, { maxBufferedBytes: tailRead })).rejects.toThrow(
      /Raise `maxInputBytes`/,
    )
    expect(tight.reads).toHaveLength(1)
  })

  it("refuses a tail larger than maxBufferedBytes before reading it", async () => {
    const src = sparse(100_000, [])
    await expect(RandomAccessZip.open(src, { maxBufferedBytes: 1000 })).rejects.toThrow(
      /over the maximum of 1000/,
    )
    expect(src.reads).toEqual([])
  })

  it("rejects a size that is not a byte count", async () => {
    for (const size of [-1, 1.5, Number.NaN, Number.POSITIVE_INFINITY]) {
      const src: RandomAccessInput = { size, read: async () => new Uint8Array(0) }
      await expect(RandomAccessZip.open(src)).rejects.toThrow(/non-negative integer/)
    }
  })

  it("rejects a source too small to be a ZIP", async () => {
    await expect(RandomAccessZip.open(counting(new Uint8Array(10)))).rejects.toThrow(
      /too small to be a valid ZIP/,
    )
  })
})
