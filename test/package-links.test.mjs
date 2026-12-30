import { expect, it } from "vitest"
import { ZipReader, ZipWriter } from "../src/zip"
import { writeXlsx } from "../src/xlsx/writer"
import { checkLinks } from "../scripts/check-package-links.mjs"

async function sample(replace) {
  const cells = new Map([
    ["1,1", { value: "note", comment: { text: "Hello", author: "Editor" } }],
    ["0,0", { value: "link", hyperlink: { target: "https://example.test/" } }],
  ])
  const bytes = await writeXlsx({
    sheets: [{ name: "Notes", rows: [["link"], [null, "note"]], cells }],
  })
  if (!replace) return bytes
  const zip = new ZipWriter()
  for (const [part, content] of await new ZipReader(bytes).extractAll()) {
    zip.add(part, new TextEncoder().encode(replace(part, new TextDecoder().decode(content))))
  }
  return zip.build()
}

it("matches VML notes to their comments and resolves internal targets without opening external links", async () => {
  expect(await checkLinks(await sample())).toMatchObject({ notes: 1, external: 1 })
})
it.each([
  [
    "missing target",
    "xl/_rels/workbook.xml.rels",
    "worksheets/sheet1.xml",
    "worksheets/missing.xml",
  ],
  ["duplicate ID", "xl/_rels/workbook.xml.rels", 'Id="rId2"', 'Id="rId1"'],
  ["note targets", "xl/drawings/vmlDrawing1.vml", "<x:Row>1", "<x:Row>3"],
  ["invalid anchor", "xl/drawings/vmlDrawing1.vml", "<x:Anchor>2,", "<x:Anchor>16384,"],
])("rejects a package with %s", async (message, path, from, to) => {
  const bytes = await sample((part, xml) => (part === path ? xml.replace(from, to) : xml))
  await expect(checkLinks(bytes)).rejects.toThrow(message)
})
