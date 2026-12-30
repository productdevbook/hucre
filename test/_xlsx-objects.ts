import { writeXlsx, type SheetChart } from "../src/index"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

const decoder = new TextDecoder()
const encoder = new TextEncoder()
const rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
const relationship = (id: string, type: string, target: string) =>
  `<Relationship Id="${id}" Type="${type.includes(":") ? type : rels + "/" + type}" Target="${target}"/>`
const relationshipsXml = (body: string) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`

export const chart: SheetChart = {
  type: "line",
  anchor: { from: { row: 4, col: 0 }, to: { row: 12, col: 6 } },
  series: [{ values: "B2:B3" }],
}

const vmlShape = (id: number, kind: string, row: number) =>
  `<v:shape id="_x0000_s${id}" type="#_x0000_t201" style="position:absolute"><v:imagedata o:relid="rId1" o:title=""/><x:ClientData ObjectType="${kind}"><x:Anchor>1,0,${row},0,3,0,${row + 2},0</x:Anchor><x:Row>${row}</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>`
const vml = (block: number, shapes: string) =>
  `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>${shapes}</xml>`

const anchor =
  "<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"

export const controlsSheet: string = [
  '<customProperties><customPr name="Tag" r:id="rIdProp"/></customProperties>',
  '<legacyDrawing r:id="rIdVml"/>',
  '<legacyDrawingHF r:id="rIdHf"/>',
  '<oleObjects><mc:AlternateContent><mc:Choice Requires="x14"><oleObject progId="Package" shapeId="1025" r:id="rIdOle"><objectPr defaultSize="0" r:id="rIdPreview"><anchor moveWithCells="1">',
  anchor,
  '</anchor></objectPr></oleObject></mc:Choice><mc:Fallback><oleObject progId="Package" shapeId="1025" r:id="rIdOle"/></mc:Fallback></mc:AlternateContent></oleObjects>',
  '<mc:AlternateContent><mc:Choice Requires="x14"><controls><control shapeId="1026" r:id="rIdControl" name="Button 1"><controlPr defaultSize="0"><anchor>',
  anchor,
  "</anchor></controlPr></control></controls></mc:Choice></mc:AlternateContent>",
  '<webPublishItems count="1"><webPublishItem id="1" divId="d1" sourceType="sheet" destinationFile="page.htm"/></webPublishItems>',
].join("")

const extensions =
  '<extLst><ext uri="{01252117-D84E-4E92-8308-4BE1C098FCBB}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:ignoredErrors><x14:ignoredError numberStoredAsText="1"><xm:sqref>A1</xm:sqref></x14:ignoredError></x14:ignoredErrors></ext></extLst>'

export const binaries: string[] = [
  "xl/embeddings/oleObject1.bin",
  "xl/activeX/activeX1.bin",
  "xl/media/image7.png",
  "xl/media/image8.png",
  "xl/customProperty1.bin",
]

/** Two sheets; the first links to everything saveXlsx has to carry without modeling it. */
export async function objectsWorkbook(comment = true): Promise<Uint8Array> {
  const source = new ZipReader(
    await writeXlsx({
      sheets: [
        {
          name: "Form",
          rows: [
            ["Item", "Qty"],
            ["A", 2],
          ],
          cells: comment
            ? new Map([["0,0", { value: "Item", comment: { text: "note" } }]])
            : undefined,
          tables: [{ name: "Query", range: "A1:B2", columns: [{ name: "Item" }, { name: "Qty" }] }],
          sparklines: [{ location: "C2", dataRange: "Form!A2:B2" }],
        },
        {
          name: "Other",
          rows: [["x"], [1]],
          cells: new Map([["0,0", { value: "x", comment: { text: "other" } }]]),
        },
      ],
    }),
  )
  const parts = new Map<string, string>()
  for (const path of source.entries()) parts.set(path, decoder.decode(await source.extract(path)))

  const sheet = "xl/worksheets/sheet1.xml"
  let xml = parts.get(sheet)!
  xml = xml
    .replace(/<legacyDrawing [^>]*\/>/, "")
    .replace(
      "<worksheet ",
      '<worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ',
    )
    .replace("<tableParts", controlsSheet + "<tableParts")
    .replace("<extLst>", extensions.slice(0, -"</extLst>".length))
  parts.set(sheet, xml)

  const ownRels = "xl/worksheets/_rels/sheet1.xml.rels"
  parts.set(
    ownRels,
    relationshipsXml(
      parts
        .get(ownRels)!
        .match(/<Relationship [^>]*\/>/g)!
        .filter((link) => !link.includes("vmlDrawing"))
        .join("") +
        relationship("rIdProp", "customProperty", "../customProperty1.bin") +
        relationship("rIdVml", "vmlDrawing", "../drawings/vmlDrawing9.vml") +
        relationship("rIdHf", "vmlDrawing", "../drawings/vmlDrawing8.vml") +
        relationship("rIdOle", "oleObject", "../embeddings/oleObject1.bin") +
        relationship("rIdPreview", "image", "../media/image7.png") +
        relationship("rIdControl", "control", "../activeX/activeX1.xml"),
    ),
  )
  parts.set(
    "xl/drawings/vmlDrawing9.vml",
    vml(
      1,
      vmlShape(1025, "Pict", 1) +
        vmlShape(1026, "Button", 4) +
        (comment ? vmlShape(1027, "Note", 0) : ""),
    ),
  )
  parts.set(
    "xl/drawings/_rels/vmlDrawing9.vml.rels",
    relationshipsXml(relationship("rId1", "image", "../media/image7.png")),
  )
  parts.set("xl/drawings/vmlDrawing8.vml", vml(3, vmlShape(3073, "Pict", 0)))
  parts.set(
    "xl/drawings/_rels/vmlDrawing8.vml.rels",
    relationshipsXml(relationship("rId1", "image", "../media/image8.png")),
  )
  parts.set("xl/activeX/activeX1.xml", "<ocx/>")
  parts.set(
    "xl/activeX/_rels/activeX1.xml.rels",
    relationshipsXml(
      relationship(
        "rId1",
        "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary",
        "activeX1.bin",
      ),
    ),
  )
  for (const path of binaries) parts.set(path, path)

  parts.set(
    "xl/tables/_rels/table1.xml.rels",
    relationshipsXml(relationship("rId1", "queryTable", "../queryTables/queryTable1.xml")),
  )
  parts.set(
    "xl/tables/table1.xml",
    parts
      .get("xl/tables/table1.xml")!
      .replace("<table ", '<table tableType="queryTable" ')
      .replace(
        /<tableColumn id="(\d)"/g,
        '<tableColumn uniqueName="$1" queryTableFieldId="$1" id="$1"',
      ),
  )
  parts.set(
    "xl/queryTables/queryTable1.xml",
    '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Query" connectionId="1"/>',
  )
  parts.set(
    "xl/connections.xml",
    '<connections xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><connection id="1" name="c" type="1" refreshedVersion="3"><dbPr connection="x" command="y"/></connection></connections>',
  )
  const workbookRels = "xl/_rels/workbook.xml.rels"
  parts.set(
    workbookRels,
    parts
      .get(workbookRels)!
      .replace(
        "</Relationships>",
        relationship("rIdCon", "connections", "connections.xml") + "</Relationships>",
      ),
  )
  const types = "[Content_Types].xml"
  parts.set(
    types,
    parts
      .get(types)!
      .replace(
        "</Types>",
        '<Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/>' +
          (parts.get(types)!.includes('Extension="vml"')
            ? ""
            : '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>') +
          '<Default Extension="png" ContentType="image/png"/></Types>',
      ),
  )

  const zip = new ZipWriter()
  for (const [path, data] of parts) zip.add(path, encoder.encode(data))
  return zip.build()
}
