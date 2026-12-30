import { describe, expect, it } from "vitest"
import { ParseError } from "../src/errors"
import { readXls } from "../src/xls/reader"
import { streamXlsRows } from "../src/xls/stream-reader"
import { readXlsb } from "../src/xlsx/xlsb/reader"
import * as b from "./_biff"

const sheet = (...records: Uint8Array[]) => b.concat([b.bof(), ...records, b.eof()])
const oneXls = (body: Uint8Array, globals: Uint8Array[] = []) =>
  b.xlsFile(b.xlsStream([{ name: "S", body }], { globals }))
const oneXlsb = (...records: Uint8Array[]) =>
  b.xlsbPackage([{ name: "S", part: b.concat([b.brt(0, [b.u32(0)]), ...records]) }])
const drain = async (file: Uint8Array) => {
  for await (const _ of streamXlsRows(file));
}
const formula = (result: number[]) => b.record(0x0006, [b.u16(0), b.u16(0), b.u16(0), result])

describe("hostile and truncated BIFF12", () => {
  it.each<[string, Uint8Array]>([
    ["a record longer than its part", new Uint8Array([5, 16, 0, 0])],
    ["a record size cut off", new Uint8Array([5, 0x80])],
    ["a boolean cell without its value", b.brt(4, [b.u32(0), b.u32(0)])],
    ["an error cell without its code", b.brt(3, [b.u32(0), b.u32(0)])],
    ["a string longer than its record", b.brt(6, [b.u32(0), b.u32(0), b.u32(0xffffffff)])],
    ["a merge outside the sheet", b.brt(176, [b.u32(0), b.u32(2 ** 31), b.u32(0), b.u32(1)])],
  ])("rejects %s", async (_, record) => {
    await expect(readXlsb(await oneXlsb(record))).rejects.toThrow(ParseError)
  })

  it("bounds the rectangle of two far corners", async () => {
    const file = await b.xlsb([
      {
        name: "S",
        cells: [
          { row: 0, col: 1999, value: 1 },
          { row: 29_999, col: 0, value: 2 },
        ],
      },
    ])

    await expect(readXlsb(file)).rejects.toThrow(/maxTotalCells/)
  })

  it("rejects two sheets that share one part", async () => {
    const part = b.xlsbSheet([{ row: 0, col: 0, value: 1 }])
    const file = await b.xlsbPackage([
      { name: "A", part },
      { name: "B", part, target: 0 },
    ])

    await expect(readXlsb(file)).rejects.toThrow(ParseError)
  })
})

describe("hostile and truncated BIFF8", () => {
  it.each<[string, Uint8Array]>([
    ["a sheet with no EOF", b.concat([b.bof(), b.xlsCell({ row: 0, col: 0, value: 1 })])],
    [
      "a record cut off by the end of the stream",
      b.concat([b.bof(), b.xlsCell({ row: 0, col: 0, value: "abcdef" }).subarray(0, 14)]),
    ],
    ["a boolean cell without its value", sheet(b.record(0x0205, [b.u16(0), b.u16(0), b.u16(0)]))],
    ["a formula without its result", sheet(formula([1, 2, 3]), b.record(0x0201, [b.f64(1)]))],
    [
      "a label claiming more characters than it holds",
      sheet(b.record(0x0204, [b.u16(0), b.u16(0), b.u16(0), b.u16(0xffff), [0, 65]])),
    ],
  ])("rejects %s, read whole or streamed", async (_, body) => {
    await expect(readXls(oneXls(body))).rejects.toThrow(ParseError)
    await expect(drain(oneXls(body))).rejects.toThrow(ParseError)
  })

  it("reads a formula string that continues into CONTINUE records", async () => {
    const text = "a".repeat(5000) + "ğ".repeat(3000)
    const units = (s: string) => [...s].flatMap((c) => b.u16(c.charCodeAt(0)))
    const file = oneXls(
      sheet(
        formula([0, 0, 0, 0, 0, 0, 0xff, 0xff]),
        b.record(0x0207, [b.u16(text.length), [0], new Uint8Array(5000).fill(97)]),
        b.record(0x003c, [[1], units("ğ".repeat(3000))]),
      ),
    )

    expect((await readXls(file)).sheets[0]!.rows).toEqual([[text]])
  })

  it("reads a BIFF5 formula string that continues, byte by byte", async () => {
    const bof5 = () => b.record(0x0809, [b.u16(0x0500), b.u16(0x10), b.u32(0)])
    const globals = (at: number) =>
      b.concat([bof5(), b.record(0x0085, [b.u32(at), [0, 0, 1, 83]]), b.eof()])
    const file = b.xlsFile(
      b.concat([
        globals(globals(0).length),
        bof5(),
        formula([0, 0, 0, 0, 0, 0, 0xff, 0xff]),
        b.record(0x0207, [b.u16(4), [97, 98]]),
        b.record(0x003c, [[99, 100]]),
        b.eof(),
      ]),
    )

    expect((await readXls(file)).sheets[0]!.rows).toEqual([["abcd"]])
  })

  it("rejects sheets that overlap, instead of reading one many times", async () => {
    const body = sheet(b.xlsCell({ row: 0, col: 0, value: 1 }))
    const file = b.xlsFile(
      b.xlsStream(
        Array.from({ length: 1000 }, (_, i) => ({
          name: `S${i}`,
          body: i ? new Uint8Array() : body,
        })),
        { at: (offsets) => offsets.map(() => offsets[0]!) },
      ),
    )

    await expect(readXls(file)).rejects.toThrow(ParseError)
  })

  it("does not spin on empty CONTINUE records inside a shared string", async () => {
    const sst = [
      b.record(0x00fc, [b.u32(1), b.u32(1), b.u16(0xffff), [0]]),
      b.record(0x003c),
      b.record(0x003c, [[0]]),
    ]

    await expect(readXls(oneXls(sheet(), sst))).rejects.toThrow(ParseError)
  })
})
