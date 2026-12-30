import { expect, it } from "vitest"
import { openXlsx, saveXlsx, writeXlsx } from "../src/index"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import { validatePackage } from "./_xlsx-package"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const rel = (type: string, target: string) =>
  `<Relationship Id="${type}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`

async function workbookWith(
  parts: Record<string, string>,
  links: Record<string, string>,
  declarations: string,
) {
  const source = new ZipReader(await writeXlsx({ sheets: [{ name: "One", rows: [[1]] }] }))
  const zip = new ZipWriter()
  for (const path of source.entries()) {
    let xml = decoder.decode(await source.extract(path))
    if (path === "[Content_Types].xml") xml = xml.replace("</Types>", declarations + "</Types>")
    if (links[path]) xml = xml.replace("</Relationships>", links[path] + "</Relationships>")
    zip.add(path, encoder.encode(xml))
  }
  for (const path of Object.keys(links))
    if (!source.has(path)) parts[path] = `<Relationships>${links[path]}</Relationships>`
  for (const [path, data] of Object.entries(parts)) zip.add(path, encoder.encode(data))
  return zip.build()
}

it("keeps unmodeled workbook and package parts linked and typed", async () => {
  const data = await workbookWith(
    {
      "customXml/item1.xml": "<root/>",
      "customXml/itemProps1.xml": "<props/>",
      "xl/connections.xml": "<connections/>",
      "docProps/thumbnail.jpeg": "jpeg",
    },
    {
      "_rels/.rels": rel("thumbnail", "docProps/thumbnail.jpeg"),
      "xl/_rels/workbook.xml.rels":
        rel("customXml", "../customXml/item1.xml") + rel("connections", "connections.xml"),
      "customXml/_rels/item1.xml.rels": rel("customXmlProps", "itemProps1.xml"),
    },
    '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
      '<Override PartName="/xl/connections.xml" ContentType="application/x-connections+xml"/>',
  )
  const zip = await validatePackage(await saveXlsx(await openXlsx(data)))
  for (const path of ["customXml/item1.xml", "xl/connections.xml", "docProps/thumbnail.jpeg"])
    expect(zip.has(path), path).toBe(true)
  expect(decoder.decode(await zip.extract("[Content_Types].xml"))).toContain(
    "application/x-connections+xml",
  )
  await validatePackage(await saveXlsx(await openXlsx(await saveXlsx(await openXlsx(data)))))
})

it("declares every copied sheet part and drops header image links with the drawing", async () => {
  const data = await workbookWith(
    {
      "xl/embeddings/oleObject1.bin": "ole",
      "xl/drawings/vmlDrawing7.vml": "<xml/>",
      "xl/media/image9.png": "png",
    },
    {
      "xl/worksheets/_rels/sheet1.xml.rels":
        rel("oleObject", "../embeddings/oleObject1.bin") +
        rel("vmlDrawing", "../drawings/vmlDrawing7.vml"),
      "xl/drawings/_rels/vmlDrawing7.vml.rels": rel("image", "../media/image9.png"),
    },
    '<Default Extension="bin" ContentType="application/x-ole"/>' +
      '<Default Extension="vml" ContentType="application/x-vml"/>' +
      '<Default Extension="png" ContentType="image/png"/>',
  )
  const error = await validatePackage(await saveXlsx(await openXlsx(data))).catch(
    (e: Error) => e.message,
  )
  expect(error).toBe("unreachable xl/embeddings/oleObject1.bin")
})
