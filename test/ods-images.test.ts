import { describe, expect, it } from "vitest"
import { readOds } from "../src/ods/reader"
import { writeOds } from "../src/ods/writer"
import { ZipReader } from "../src/zip/reader"
import type { SheetImage, WriteSheet } from "../src/_types"

const png = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3])
const gif = new Uint8Array([71, 73, 70, 56, 57, 97])

const images: SheetImage[] = [
  {
    data: png,
    type: "png",
    anchor: { from: { row: 1, col: 1, colOff: 5, rowOff: 3 }, to: { row: 4, col: 3, colOff: 7 } },
    width: 200,
    height: 100,
    altText: "A <chart>",
    title: "One",
  },
  { data: png, type: "png", anchor: { from: { row: 1, col: 1 } }, width: 50, height: 40 },
  { data: gif, type: "gif", anchor: { from: { row: 9, col: 6 } }, width: 10, height: 10 },
]

const roundTrip = async (sheet: WriteSheet) => {
  const bytes = await writeOds({ sheets: [sheet] })
  return { zip: new ZipReader(bytes), sheet: (await readOds(bytes)).sheets[0]! }
}

describe("ODS images", () => {
  it("keeps pictures, their anchors and their texts", async () => {
    const { sheet } = await roundTrip({ name: "It's & S", rows: [["a"]], images })
    expect(sheet.images).toEqual(images)
    expect(sheet.rows).toEqual([["a"]])
  })

  it("stores one part for a picture used twice and lists it in the manifest", async () => {
    const { zip } = await roundTrip({ name: "S", rows: [], images })
    expect(zip.entries().filter((path) => path.startsWith("Pictures/"))).toEqual([
      "Pictures/image1.png",
      "Pictures/image2.gif",
    ])
    const manifest = new TextDecoder().decode(await zip.extract("META-INF/manifest.xml"))
    expect(manifest).toContain(
      'manifest:full-path="Pictures/image2.gif" manifest:media-type="image/gif"',
    )
  })

  it("anchors in covered cells, blank runs and validated cells", async () => {
    const at = (row: number, col: number): SheetImage => ({
      data: png,
      type: "png",
      anchor: { from: { row, col } },
      width: 1,
      height: 1,
    })
    const placed = [at(0, 1), at(0, 4), at(2, 2), at(5, 0)]
    const { sheet } = await roundTrip({
      name: "S",
      rows: [["m", null, null, null, null, null, "z"]],
      merges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 2 }],
      dataValidations: [{ type: "list", values: ["a"], range: "A3:F9" }],
      images: placed,
    })
    expect(sheet.images).toEqual(placed)
    expect(sheet.rows[0]![6]).toBe("z")
  })
})
