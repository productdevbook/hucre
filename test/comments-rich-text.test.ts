import { describe, expect, it } from "vitest"
import type { Cell, CellComment } from "../src/_types"
import { parseComments } from "../src/xlsx/comments-reader"
import { writeComments } from "../src/xlsx/comments-writer"
import { readXlsx } from "../src/xlsx/reader"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

const commentsPath = "xl/comments1.xml"
const decoder = new TextDecoder()

function commentsXml(body: string, author = "Alice"): string {
  return `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <authors><author>${author}</author></authors>
    <commentList>${body}</commentList>
  </comments>`
}

function commentXml(text: string, ref = "A1"): string {
  return `<comment ref="${ref}" authorId="0"><text>${text}</text></comment>`
}

function parseComment(text: string): CellComment | undefined {
  return parseComments(commentsXml(commentXml(text))).get("A1")
}

function workbookWithComments(...comments: CellComment[]): Promise<Uint8Array> {
  const cells = new Map<string, Partial<Cell>>()
  for (const [row, comment] of comments.entries()) {
    cells.set(`${row},0`, { comment })
  }
  return writeXlsx({
    sheets: [{ name: "Sheet1", rows: comments.map(() => ["Value"]), cells }],
  })
}

async function extractComments(workbook: Uint8Array): Promise<string> {
  return decoder.decode(await new ZipReader(workbook).extract(commentsPath))
}

const styledRunXml =
  '<r><rPr><sz val="12"/><color indexed="8"/><rFont val="Arial"/><family val="2"/><charset val="1"/></rPr><t>Styled note</t></r>'
const styledComment: CellComment = {
  author: "Alice",
  text: "Styled note",
  richText: [
    {
      text: "Styled note",
      font: { size: 12, color: { indexed: 8 }, name: "Arial", family: 2, charset: 1 },
    },
  ],
}

const alertComment: CellComment = {
  author: "Alice",
  text: "Alert: check",
  richText: [
    { text: "Alert: ", font: { bold: true, color: { rgb: "FF0000" }, size: 12, name: "Arial" } },
    { text: "check" },
  ],
}

describe("parseComments rich text", () => {
  it("preserves a single styled run", () => {
    expect(parseComment(styledRunXml)).toStrictEqual(styledComment)
  })

  it("preserves mixed runs and their font properties in order", () => {
    const text = `
      <r><rPr><b/><i/><u val="double"/><strike/><vertAlign val="superscript"/><sz val="11.5"/><rFont val="Arial"/><color rgb="80FF0000"/><family val="2"/><charset val="1"/><scheme val="major"/></rPr><t>A</t></r>
      <r><t>B</t></r>
      <r><rPr><u val="singleAccounting"/><color theme="0" tint="-0.25"/><scheme val="minor"/></rPr><t>C</t></r>
      <r><rPr><u val="doubleAccounting"/><color indexed="0"/><vertAlign val="subscript"/></rPr><t>D</t></r>
      <r><rPr><b val="0"/><i val="false"/><u/><strike val="0"/></rPr><t>E</t></r>`

    expect(parseComment(text)).toStrictEqual({
      author: "Alice",
      text: "ABCDE",
      richText: [
        {
          text: "A",
          font: {
            bold: true,
            italic: true,
            underline: "double",
            strikethrough: true,
            vertAlign: "superscript",
            size: 11.5,
            name: "Arial",
            color: { rgb: "FF0000" },
            family: 2,
            charset: 1,
            scheme: "major",
          },
        },
        { text: "B" },
        {
          text: "C",
          font: {
            underline: "singleAccounting",
            color: { theme: 0, tint: -0.25 },
            scheme: "minor",
          },
        },
        {
          text: "D",
          font: { underline: "doubleAccounting", color: { indexed: 0 }, vertAlign: "subscript" },
        },
        { text: "E", font: { bold: false, italic: false, underline: true, strikethrough: false } },
      ],
    })
  })

  it('reads u val="none" as no underline and other underline values as underlined', () => {
    const underline = (u: string) =>
      parseComment(`<r><rPr>${u}</rPr><t>plain</t></r>`)?.richText?.[0].font?.underline
    expect(underline('<u val="none"/>')).toBe(false)
    expect(underline("<u/>")).toBe(true)
    expect(underline('<u val="single"/>')).toBe(true)
    expect(underline('<u val="double"/>')).toBe("double")
    expect(underline('<u val="singleAccounting"/>')).toBe("singleAccounting")
    expect(underline('<u val="doubleAccounting"/>')).toBe("doubleAccounting")
  })

  it("keeps plain text and a single unformatted run plain", () => {
    const plain = { author: "Alice", text: "Plain" }
    expect(parseComment("<t>Plain</t>")).toStrictEqual(plain)
    expect(parseComment("<r><t>Plain</t></r>")).toStrictEqual(plain)
  })

  it("omits a font when run properties are empty or unrecognized", () => {
    const plain = { author: "Alice", text: "Plain" }
    expect(parseComment("<r><rPr/><t>Plain</t></r>")).toStrictEqual(plain)
    expect(parseComment("<r><rPr><outline/></rPr><t>Plain</t></r>")).toStrictEqual(plain)
  })

  it("preserves boundaries between unformatted runs", () => {
    expect(parseComment("<r><t>A</t></r><r><rPr/><t>B</t></r>")).toStrictEqual({
      author: "Alice",
      text: "AB",
      richText: [{ text: "A" }, { text: "B" }],
    })
  })

  it("ignores phonetic text between visible runs", () => {
    const text = '<r><t>A</t></r><rPh sb="0" eb="1"><t>reading</t></rPh><r><t>B</t></r>'
    expect(parseComment(text)).toStrictEqual({
      author: "Alice",
      text: "AB",
      richText: [{ text: "A" }, { text: "B" }],
    })
  })

  it("decodes OOXML escapes and preserves significant spaces", () => {
    const plain = '<t xml:space="preserve"> A_x000A_B_x005F_x000A_ </t>'
    expect(parseComment(plain)?.text).toBe(" A\nB_x000A_ ")
    const rich = `<r><rPr><b/></rPr>${plain}</r><r><t>C</t></r>`
    expect(parseComment(rich)).toStrictEqual({
      author: "Alice",
      text: " A\nB_x000A_ C",
      richText: [{ text: " A\nB_x000A_ ", font: { bold: true } }, { text: "C" }],
    })
    const xml = commentsXml(commentXml("<t>Plain</t>"), "Alice_x005F_x000A_")
    expect(parseComments(xml).get("A1")?.author).toBe("Alice_x000A_")
  })

  it("retains stray direct text in document order", () => {
    const text = "<t>A</t><r><t>B</t></r><t>C</t><r><rPr><b/></rPr><t>D</t></r><t>E</t>"
    expect(parseComment(text)?.text).toBe("ABCDE")
  })

  it("isolates run and font state across comments", () => {
    const xml = commentsXml(commentXml(styledRunXml) + commentXml("<r><t>Plain</t></r>", "B2"))
    const comments = parseComments(xml)
    expect(comments.get("A1")).toStrictEqual(styledComment)
    expect(comments.get("B2")).toStrictEqual({ author: "Alice", text: "Plain" })
  })

  it("recovers the next comment after an unclosed phonetic run", () => {
    const xml = commentsXml(
      commentXml("<t>Visible</t><rPh><t>reading</t>") + commentXml("<t>Next</t>", "B2"),
    )
    const comments = parseComments(xml)
    expect(comments.get("A1")?.text).toBe("Visible")
    expect(comments.get("B2")?.text).toBe("Next")
  })
})

describe("writeXlsx comment rich text", () => {
  it("writes styled and unstyled runs and reads them back", async () => {
    const data = await workbookWithComments(alertComment)
    const xml = await extractComments(data)
    expect(xml).toMatch(
      /<r><rPr>.*<b\/>.*<\/rPr><t xml:space="preserve">Alert: <\/t><\/r><r><t>check<\/t><\/r>/,
    )
    const workbook = await readXlsx(data)
    expect(workbook.sheets[0].cells?.get("0,0")?.comment).toStrictEqual(alertComment)
  })

  it("clears a comment when text is set to empty instead of keeping stale runs", async () => {
    const cleared = { ...alertComment, text: "" }
    const cells = new Map<string, Partial<Cell>>([["0,0", { comment: cleared }]])
    const result = writeComments(cells, 0)
    expect(result?.comments[0].text).toBe("")
    expect(result?.comments[0].richText).toBeUndefined()
    expect(result?.commentsXml).not.toContain("<rPr>")

    const opened = await openXlsx(await workbookWithComments(alertComment))
    opened.sheets[0].cells!.get("0,0")!.comment!.text = ""
    const workbook = await readXlsx(await saveXlsx(opened))
    expect(workbook.sheets[0].cells?.get("0,0")?.comment).toStrictEqual({
      author: "Alice",
      text: "",
    })
  })

  it("writes edited plain text instead of runs that no longer spell it", async () => {
    const edited = { ...alertComment, text: "Updated note" }
    const cells = new Map<string, Partial<Cell>>([["0,0", { comment: edited }]])
    const result = writeComments(cells, 0)
    expect(result?.comments[0].text).toBe("Updated note")
    expect(result?.comments[0].richText).toBeUndefined()
    expect(result?.commentsXml).not.toContain("<rPr>")

    const workbook = await readXlsx(await workbookWithComments(edited))
    expect(workbook.sheets[0].cells?.get("0,0")?.comment).toStrictEqual({
      author: "Alice",
      text: "Updated note",
    })
  })

  it("writes whitespace-preserving plain text without adding rich text", async () => {
    const comment = { text: " First\nsecond ", author: "Alice" }
    const data = await workbookWithComments(comment)
    expect(await extractComments(data)).toContain('<t xml:space="preserve"> First\nsecond </t>')
    const workbook = await readXlsx(data)
    expect(workbook.sheets[0].cells?.get("0,0")?.comment).toStrictEqual(comment)
  })

  it("round-trips literal OOXML escape sequences in text and authors", async () => {
    const comment = { text: "_x000A_", author: "Alice_x000A_" }
    const data = await workbookWithComments(comment)
    expect(await extractComments(data)).toContain("<t>_x005F_x000A_</t>")
    const workbook = await readXlsx(data)
    expect(workbook.sheets[0].cells?.get("0,0")?.comment).toStrictEqual(comment)
  })
})

describe("openXlsx and saveXlsx comment rich text", () => {
  it("preserves single styled and mixed runs from an existing workbook", async () => {
    // Supply the comment XML independently of the writer so this exercises the reader.
    const original = new ZipReader(await workbookWithComments(styledComment, alertComment))
    const input = new ZipWriter()
    for (const path of original.entries()) {
      if (path !== commentsPath) input.add(path, await original.extract(path))
    }
    const mixedRuns =
      '<r><rPr><b/><color rgb="FFFF0000"/><sz val="12"/><rFont val="Arial"/></rPr><t xml:space="preserve">Alert: </t></r><r><t>check</t></r>'
    const xml = commentsXml(commentXml(styledRunXml) + commentXml(mixedRuns, "A2"))
    input.add(commentsPath, new TextEncoder().encode(xml))

    const saved = await saveXlsx(await openXlsx(await input.build()))
    expect((await extractComments(saved)).match(/<rPr>/g)).toHaveLength(2)
    const workbook = await readXlsx(saved)
    expect(workbook.sheets[0].cells?.get("0,0")?.comment).toStrictEqual(styledComment)
    expect(workbook.sheets[0].cells?.get("1,0")?.comment).toStrictEqual(alertComment)
  })

  it('does not turn u val="none" into an underline on save', async () => {
    const original = new ZipReader(await workbookWithComments(alertComment))
    const input = new ZipWriter()
    for (const path of original.entries()) {
      if (path !== commentsPath) input.add(path, await original.extract(path))
    }
    const runs = '<r><rPr><b/><u val="none"/></rPr><t>bold only</t></r><r><t> rest</t></r>'
    input.add(commentsPath, new TextEncoder().encode(commentsXml(commentXml(runs))))

    const saved = await saveXlsx(await openXlsx(await input.build()))
    expect(await extractComments(saved)).not.toContain("<u")
    const workbook = await readXlsx(saved)
    const font = workbook.sheets[0].cells?.get("0,0")?.comment?.richText?.[0].font
    expect(font?.bold).toBe(true)
    expect(font?.underline).toBeFalsy()
  })

  it("keeps an edit to comment.text when the opened comment had runs", async () => {
    const opened = await openXlsx(await workbookWithComments(alertComment))
    const comment = opened.sheets[0].cells?.get("0,0")?.comment
    expect(comment?.richText).toStrictEqual(alertComment.richText)
    comment!.text = "Updated note"

    const workbook = await readXlsx(await saveXlsx(opened))
    expect(workbook.sheets[0].cells?.get("0,0")?.comment).toStrictEqual({
      author: "Alice",
      text: "Updated note",
    })
  })
})
