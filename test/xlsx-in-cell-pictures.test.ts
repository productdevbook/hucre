import { describe, expect, it } from "vitest"
import { readXlsx } from "../src/xlsx/reader"
import { ZipWriter } from "../src/zip/writer"

// ═══════════════════════════════════════════════════════════════════════
// #565 — a picture placed in a cell (Insert > Picture > Place in Cell) is
// a rich value, not a drawing. The cell carries `vm`, and the picture sits
// behind xl/metadata.xml → xl/richData/*. hucre read none of it: the cell
// came back as the `#VALUE!` error Excel caches in it, and the picture
// appeared nowhere in the workbook.
// ═══════════════════════════════════════════════════════════════════════

const enc = new TextEncoder()
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const JPEG = new Uint8Array([0xff, 0xd8, 0xff, 0xe0])

const NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const MS_REL = "http://schemas.microsoft.com/office/2017/06/relationships"
const MS_REL_2022 = "http://schemas.microsoft.com/office/2022/10/relationships"

const rels = (entries: Array<[id: string, type: string, target: string]>): string =>
  `<?xml version="1.0"?><Relationships xmlns="${NS_REL}">` +
  entries
    .map(([id, type, target]) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`)
    .join("") +
  "</Relationships>"

const METADATA =
  `<?xml version="1.0"?><metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
  `xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">` +
  `<metadataTypes count="2">` +
  `<metadataType name="XLDAPR" minSupportedVersion="120000" cellMeta="1"/>` +
  `<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" ` +
  `pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" ` +
  `assign="1" coerce="1"/></metadataTypes>` +
  `<futureMetadata name="XLRICHVALUE" count="2">` +
  `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="0"/></ext></extLst></bk>` +
  `<bk><extLst><ext uri="{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"><xlrd:rvb i="1"/></ext></extLst></bk>` +
  `</futureMetadata>` +
  `<valueMetadata count="2"><bk><rc t="2" v="0"/></bk><bk><rc t="2" v="1"/></bk></valueMetadata>` +
  `</metadata>`

const structures = (type: string): string =>
  `<?xml version="1.0"?><rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1">` +
  `<s t="${type}"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s></rvStructures>`

const rvData = (rels: number[]): string =>
  `<?xml version="1.0"?><rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="${rels.length}">` +
  rels.map((r) => `<rv s="0"><v>${r}</v><v>5</v></rv>`).join("") +
  "</rvData>"

const RV_REL =
  `<?xml version="1.0"?><richValueRels xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel" ` +
  `xmlns:r="${REL}"><rel r:id="rId1"/><rel r:id="rId2"/></richValueRels>`

const RV_REL_RENAMED_PREFIX = RV_REL.replace("xmlns:r=", "xmlns:p=").replaceAll("r:id", "p:id")

async function build(
  sheetData: string,
  rvRels: number[],
  structureType = "_localImage",
  richValueRel = RV_REL,
): Promise<Uint8Array> {
  const parts: Record<string, string | Uint8Array> = {
    "[Content_Types].xml":
      `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/></Types>`,
    "_rels/.rels": rels([["rId1", `${REL}/officeDocument`, "xl/workbook.xml"]]),
    "xl/workbook.xml":
      `<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
      `xmlns:r="${REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": rels([
      ["rId1", `${REL}/worksheet`, "worksheets/sheet1.xml"],
      ["rId2", `${REL}/sheetMetadata`, "metadata.xml"],
      ["rId3", `${MS_REL}/rdRichValue`, "richData/rdrichvalue.xml"],
      ["rId4", `${MS_REL}/rdRichValueStructure`, "richData/rdrichvaluestructure.xml"],
      ["rId5", `${MS_REL_2022}/richValueRel`, "richData/richValueRel.xml"],
    ]),
    "xl/worksheets/sheet1.xml":
      `<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
      `<sheetData>${sheetData}</sheetData></worksheet>`,
    "xl/metadata.xml": METADATA,
    "xl/richData/rdrichvalue.xml": rvData(rvRels),
    "xl/richData/rdrichvaluestructure.xml": structures(structureType),
    "xl/richData/richValueRel.xml": richValueRel,
    "xl/richData/_rels/richValueRel.xml.rels": rels([
      ["rId1", `${REL}/image`, "../media/image1.png"],
      ["rId2", `${REL}/image`, "../media/image2.jpeg"],
    ]),
    "xl/media/image1.png": PNG,
    "xl/media/image2.jpeg": JPEG,
  }
  const zip = new ZipWriter()
  for (const [path, content] of Object.entries(parts)) {
    zip.add(path, typeof content === "string" ? enc.encode(content) : content)
  }
  return zip.build()
}

const PICTURE_CELLS =
  `<row r="1"><c r="A1" t="e" vm="1"><v>#VALUE!</v></c><c r="B1" t="e" vm="2"><v>#VALUE!</v></c></row>` +
  `<row r="2"><c r="A2" t="e"><v>#VALUE!</v></c></row>`

describe("pictures placed in a cell", () => {
  it("points each picture cell at its image instead of reading #VALUE!", async () => {
    const wb = await readXlsx(await build(PICTURE_CELLS, [0, 0]))
    const sheet = wb.sheets[0]!

    expect(sheet.cells!.get("0,0")).toEqual({
      value: null,
      type: "empty",
      cellImage: "xl/media/image1.png",
    })
    expect(sheet.rows[0]).toEqual([null, null])
  })

  it("reads a relationship id whose prefix is not r", async () => {
    const wb = await readXlsx(
      await build(PICTURE_CELLS, [0, 1], "_localImage", RV_REL_RENAMED_PREFIX),
    )

    expect(wb.sheets[0]!.cells!.get("0,1")!.cellImage).toBe("xl/media/image2.jpeg")
  })

  it("lists a picture two cells share once", async () => {
    const wb = await readXlsx(await build(PICTURE_CELLS, [0, 0]))

    expect(wb.sheets[0]!.cells!.get("0,1")!.cellImage).toBe("xl/media/image1.png")
    expect(wb.cellImages).toEqual([{ id: "xl/media/image1.png", data: PNG, type: "png" }])
  })

  it("resolves different pictures to different images", async () => {
    const wb = await readXlsx(await build(PICTURE_CELLS, [0, 1]))

    expect(wb.sheets[0]!.cells!.get("0,1")!.cellImage).toBe("xl/media/image2.jpeg")
    expect(wb.cellImages).toEqual([
      { id: "xl/media/image1.png", data: PNG, type: "png" },
      { id: "xl/media/image2.jpeg", data: JPEG, type: "jpeg" },
    ])
  })

  it("leaves a real #VALUE! error cell alone", async () => {
    const wb = await readXlsx(await build(PICTURE_CELLS, [0, 0]))

    expect(wb.sheets[0]!.cells!.get("1,0")).toEqual({ value: "#VALUE!", type: "error" })
  })

  it("keeps a picture cell that holds no value at all", async () => {
    const wb = await readXlsx(await build('<row r="1"><c r="A1" vm="1"/></row>', [0, 0]))

    expect(wb.sheets[0]!.cells!.get("0,0")!.cellImage).toBe("xl/media/image1.png")
  })

  it("leaves a cell as stored when its picture's relationship does not resolve", async () => {
    const wb = await readXlsx(await build(PICTURE_CELLS, [5, 5]))

    expect(wb.cellImages).toBeUndefined()
    expect(wb.sheets[0]!.cells!.get("0,0")).toEqual({ value: "#VALUE!", type: "error" })
  })

  it("leaves a cell as stored when its rich value is not a picture", async () => {
    const wb = await readXlsx(await build(PICTURE_CELLS, [0, 0], "_stock"))

    expect(wb.cellImages).toBeUndefined()
    expect(wb.sheets[0]!.cells!.get("0,0")).toEqual({ value: "#VALUE!", type: "error" })
  })
})
