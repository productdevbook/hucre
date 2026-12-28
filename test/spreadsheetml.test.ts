import { describe, expect, it } from "vitest"
import { read } from "../src/defter"
import { detectTextFormat } from "../src/_sniff"
import { ParseError } from "../src/errors"
import { readSpreadsheetMl } from "../src/spreadsheetml/reader"

// ═══════════════════════════════════════════════════════════════════════
// Excel's "XML Spreadsheet 2003" is what a lot of software still exports
// when it wants Excel to open a file without writing a ZIP, and it is
// usually saved with an .xls name. `read()` sniffed it as tabular XML and
// returned the root's attribute names as the first row:
//
//   [["@xmlns", "@xmlns:o", "@xmlns:x", …], ["urn:schemas-…", …]]
//
// with no error, so nothing told the caller the rows were not the sheet.
//
// The fixture below follows what Excel 2003 writes: the mso-application
// processing instruction, `ss:`-prefixed attributes, `ss:Index` only after
// a gap, merges as MergeAcross/MergeDown, rich text as HTML inside
// <ss:Data>, and visibility in <x:WorksheetOptions>. It was written by hand
// from that structure, not saved by Excel.
// ═══════════════════════════════════════════════════════════════════════

const enc = (s: string): Uint8Array => new TextEncoder().encode(s)

const workbook = (sheets: string, extra = ""): string => `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:o="urn:schemas-microsoft-com:office:office"
 xmlns:x="urn:schemas-microsoft-com:office:excel"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:html="http://www.w3.org/TR/REC-html40">
 <DocumentProperties xmlns="urn:schemas-microsoft-com:office:office">
  <Author>Someone</Author>
 </DocumentProperties>
 <Styles>
  <Style ss:ID="Default" ss:Name="Normal"><Alignment ss:Vertical="Bottom"/></Style>
  <Style ss:ID="s21"><NumberFormat ss:Format="Short Date"/></Style>
 </Styles>${extra}
${sheets}
</Workbook>`

const CATEGORIES = workbook(` <Worksheet ss:Name="Categories">
  <Table ss:ExpandedColumnCount="3" ss:ExpandedRowCount="3" x:FullColumns="1" x:FullRows="1">
   <Row>
    <Cell><Data ss:Type="String">Name</Data></Cell>
    <Cell><Data ss:Type="String">GL Code</Data></Cell>
    <Cell><Data ss:Type="String">Date</Data></Cell>
   </Row>
   <Row>
    <Cell><Data ss:Type="String">Café</Data></Cell>
    <Cell><Data ss:Type="String">00123</Data></Cell>
    <Cell ss:StyleID="s21"><Data ss:Type="DateTime">2026-01-15T00:00:00.000</Data></Cell>
   </Row>
   <Row>
    <Cell><Data ss:Type="String">Meals</Data></Cell>
    <Cell><Data ss:Type="Number">502</Data></Cell>
    <Cell ss:StyleID="s21"><Data ss:Type="DateTime">1999-12-31T23:30:00.000</Data></Cell>
   </Row>
  </Table>
  <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel">
   <Selected/>
  </WorksheetOptions>
 </Worksheet>`)

describe("read() on an XML Spreadsheet 2003 workbook", () => {
  it("is detected as SpreadsheetML, not tabular XML", () => {
    expect(detectTextFormat(enc(CATEGORIES))).toBe("spreadsheetml")
  })

  it("returns the sheet's cells rather than the root's attributes", async () => {
    const wb = await read(enc(CATEGORIES))

    expect(wb.sheets).toHaveLength(1)
    expect(wb.sheets[0]!.name).toBe("Categories")
    expect(wb.sheets[0]!.rows).toEqual([
      ["Name", "GL Code", "Date"],
      ["Café", "00123", new Date(Date.UTC(2026, 0, 15))],
      ["Meals", 502, new Date(Date.UTC(1999, 11, 31, 23, 30))],
    ])
  })

  it("is detected by its namespace when the processing instruction is missing", () => {
    const bare = CATEGORIES.replace('<?mso-application progid="Excel.Sheet"?>\n', "")
    expect(detectTextFormat(enc(bare))).toBe("spreadsheetml")
  })

  it("leaves ordinary XML to the tabular reader", () => {
    expect(detectTextFormat(enc('<?xml version="1.0"?><rows><row><a>1</a></row></rows>'))).toBe(
      "xml",
    )
  })

  it("leaves HTML that declares the spreadsheet namespace to the HTML reader", async () => {
    // Excel's "Save as Web Page" output declares Office namespaces on <html>.
    const html = `<html xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
<body><table><tr><td>7</td></tr></table></body>
</html>`

    expect(detectTextFormat(enc(html))).toBe("html")
    expect((await read(enc(html))).sheets[0]!.rows).toEqual([[7]])
  })

  it("leaves XML whose root is not a Workbook to the tabular reader", () => {
    const xml = `<?xml version="1.0"?>
<rows xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><row><a>1</a></row></rows>`
    expect(detectTextFormat(enc(xml))).toBe("xml")
  })
})

describe("readSpreadsheetMl", () => {
  it("places cells and rows after an ss:Index gap", async () => {
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="Gaps"><Table>
   <Row><Cell><Data ss:Type="String">A1</Data></Cell><Cell ss:Index="3"><Data ss:Type="String">C1</Data></Cell></Row>
   <Row ss:Index="3"><Cell ss:Index="2"><Data ss:Type="Number">5</Data></Cell></Row>
   <Row><Cell><Data ss:Type="String">A4</Data></Cell></Row>
  </Table></Worksheet>`),
    )

    expect(wb.sheets[0]!.rows).toEqual([
      ["A1", null, "C1"],
      [null, null, null],
      [null, 5, null],
      ["A4", null, null],
    ])
  })

  it("reads merges, and a merged cell owns the columns it spans", async () => {
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="Merged"><Table>
   <Row><Cell ss:MergeAcross="1" ss:MergeDown="1"><Data ss:Type="String">Header</Data></Cell><Cell><Data ss:Type="String">Other</Data></Cell></Row>
   <Row><Cell ss:Index="3"><Data ss:Type="String">x</Data></Cell></Row>
  </Table></Worksheet>`),
    )
    const sheet = wb.sheets[0]!

    expect(sheet.rows).toEqual([
      ["Header", null, "Other"],
      [null, null, "x"],
    ])
    expect(sheet.merges).toEqual([{ startRow: 0, endRow: 1, startCol: 0, endCol: 1 }])
  })

  it("skips the rows an ss:Span repeats", async () => {
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="Span"><Table>
   <Row ss:Span="1"/>
   <Row><Cell><Data ss:Type="String">third</Data></Cell></Row>
  </Table></Worksheet>`),
    )

    expect(wb.sheets[0]!.rows).toEqual([[null], [null], ["third"]])
  })

  it("reads booleans, errors, formula results and rich text", async () => {
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="Types"><Table>
   <Row>
    <Cell><Data ss:Type="Boolean">1</Data></Cell>
    <Cell><Data ss:Type="Boolean">0</Data></Cell>
    <Cell ss:Formula="=1/0"><Data ss:Type="Error">#DIV/0!</Data></Cell>
    <Cell ss:Formula="=RC[-5]*2"><Data ss:Type="Number">42</Data></Cell>
    <Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>Bold</B> and <Font html:Color="#FF0000">red</Font></ss:Data></Cell>
    <Cell><Data ss:Type="String">Line&#10;break</Data></Cell>
    <Cell ss:Formula="=A1"/>
    <Cell><Data ss:Type="String">after a formula with no cached value</Data></Cell>
   </Row>
  </Table></Worksheet>`),
    )

    expect(wb.sheets[0]!.rows).toEqual([
      [
        true,
        false,
        "#DIV/0!",
        42,
        "Bold and red",
        "Line\nbreak",
        null,
        "after a formula with no cached value",
      ],
    ])
  })

  it("reads a DateTime as the same UTC instant in every time zone", async () => {
    // The text has no zone designator; reading it as local time would move
    // the calendar day for a reader west of UTC.
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="Dates"><Table>
   <Row><Cell><Data ss:Type="DateTime">2024-02-29T00:00:00.000</Data></Cell></Row>
  </Table></Worksheet>`),
    )

    expect((wb.sheets[0]!.rows[0]![0] as Date).toISOString()).toBe("2024-02-29T00:00:00.000Z")
  })

  it("reads a Number under a date format as a date", async () => {
    // Excel writes dates as DateTime; SheetJS and other producers write the
    // serial as a Number with a date NumberFormat, which is just as valid.
    const xml = workbook(
      ` <Worksheet ss:Name="Serials"><Table>
   <Row><Cell ss:StyleID="iso"><Data ss:Type="Number">46037</Data></Cell><Cell ss:StyleID="s21"><Data ss:Type="Number">36525</Data></Cell><Cell ss:StyleID="child"><Data ss:Type="Number">45351.5</Data></Cell><Cell ss:StyleID="money"><Data ss:Type="Number">46037</Data></Cell></Row>
   <Row ss:StyleID="iso"><Cell><Data ss:Type="Number">46037</Data></Cell></Row>
  </Table></Worksheet>`,
    ).replace(
      "</Styles>",
      () => `<Style ss:ID="iso"><NumberFormat ss:Format="yyyy-mm-dd"/></Style>
  <Style ss:ID="child" ss:Parent="iso"><Font ss:Bold="1"/></Style>
  <Style ss:ID="money"><NumberFormat ss:Format="&quot;$&quot;#,##0.00"/></Style>
 </Styles>`,
    )

    const rows = (await readSpreadsheetMl(xml)).sheets[0]!.rows

    expect(rows[0]).toEqual([
      new Date(Date.UTC(2026, 0, 15)),
      new Date(Date.UTC(1999, 11, 31)),
      new Date(Date.UTC(2024, 1, 29, 12)),
      46037,
    ])
    // A cell with no style of its own takes its row's.
    expect(rows[1]![0]).toEqual(new Date(Date.UTC(2026, 0, 15)))

    // `dates: "serial"` keeps the number, and turns a DateTime into one.
    const serial = (await readSpreadsheetMl(xml, { dates: "serial" })).sheets[0]!.rows
    expect(serial[0]![0]).toBe(46037)
    const fromDateTime = (await readSpreadsheetMl(CATEGORIES, { dates: "serial" })).sheets[0]!.rows
    expect(fromDateTime[1]![2]).toBe(46037)
  })

  it("keeps a number under a named non-date format", async () => {
    // isDateFormat reads the y in "Currency" or the d in "Fixed" as date
    // tokens, so the named formats are classified before it is asked.
    const named = [
      "Currency",
      "Euro Currency",
      "Fixed",
      "Standard",
      "Percent",
      "Scientific",
      "Yes/No",
      "True/False",
      "On/Off",
      "General Number",
    ]
    const styles = named
      .map((name, i) => `<Style ss:ID="n${i}"><NumberFormat ss:Format="${name}"/></Style>`)
      .join("\n  ")
    const cells = named
      .map((_, i) => `<Cell ss:StyleID="n${i}"><Data ss:Type="Number">42</Data></Cell>`)
      .join("")
    const xml = workbook(
      ` <Worksheet ss:Name="Named"><Table><Row>${cells}</Row></Table></Worksheet>`,
    ).replace("</Styles>", () => `${styles}\n </Styles>`)

    expect((await readSpreadsheetMl(xml)).sheets[0]!.rows[0]).toEqual(named.map(() => 42))
  })

  it("reads a NumberFormat without ss:Format as General, not as its parent's format", async () => {
    const xml = workbook(` <Worksheet ss:Name="Default"><Table>
   <Row><Cell ss:StyleID="general"><Data ss:Type="Number">42</Data></Cell></Row>
  </Table></Worksheet>`).replace(
      "</Styles>",
      () => `<Style ss:ID="general" ss:Parent="s21"><NumberFormat/></Style>
 </Styles>`,
    )

    expect((await readSpreadsheetMl(xml)).sheets[0]!.rows).toEqual([[42]])
  })

  it("honours the 1904 date system for a date stored as a number", async () => {
    const xml = workbook(
      ` <Worksheet ss:Name="Mac"><Table>
   <Row><Cell ss:StyleID="s21"><Data ss:Type="Number">1</Data></Cell></Row>
  </Table></Worksheet>`,
      `
 <ExcelWorkbook xmlns="urn:schemas-microsoft-com:office:excel"><Date1904/></ExcelWorkbook>`,
    )

    const wb = await readSpreadsheetMl(xml)
    expect(wb.dateSystem).toBe("1904")
    expect(wb.sheets[0]!.rows[0]![0]).toEqual(new Date(Date.UTC(1904, 0, 2)))

    const overridden = await readSpreadsheetMl(xml, { dateSystem: "1900" })
    expect(overridden.dateSystem).toBe("1900")
    expect(overridden.sheets[0]!.rows[0]![0]).toEqual(new Date(Date.UTC(1900, 0, 1)))
  })

  it("does not read a comment's text as the cell's value", async () => {
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="Comments"><Table>
   <Row><Cell><Comment ss:Author="A"><ss:Data xmlns="http://www.w3.org/TR/REC-html40">note</ss:Data></Comment></Cell>
   <Cell><Data ss:Type="String">value</Data><Comment><ss:Data>note</ss:Data></Comment></Cell></Row>
  </Table></Worksheet>`),
    )

    expect(wb.sheets[0]!.rows).toEqual([[null, "value"]])
  })

  it("reports hidden and very hidden sheets, and passes visibility to a sheets predicate", async () => {
    const xml =
      workbook(` <Worksheet ss:Name="Visible"><Table><Row><Cell><Data ss:Type="String">v</Data></Cell></Row></Table></Worksheet>
 <Worksheet ss:Name="Hidden"><Table><Row><Cell><Data ss:Type="String">h</Data></Cell></Row></Table>
  <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><Visible>SheetHidden</Visible></WorksheetOptions></Worksheet>
 <Worksheet ss:Name="VeryHidden"><Table/>
  <WorksheetOptions xmlns="urn:schemas-microsoft-com:office:excel"><Visible>SheetVeryHidden</Visible></WorksheetOptions></Worksheet>`)

    const all = await readSpreadsheetMl(xml)
    expect(all.sheets.map((s) => [s.name, s.hidden ?? false, s.veryHidden ?? false])).toEqual([
      ["Visible", false, false],
      ["Hidden", true, false],
      ["VeryHidden", false, true],
    ])

    const visible = await readSpreadsheetMl(xml, {
      sheets: (info) => !info.hidden && !info.veryHidden,
    })
    expect(visible.sheets.map((s) => s.name)).toEqual(["Visible"])

    const byIndexAndName = await readSpreadsheetMl(xml, { sheets: [1, "VeryHidden"] })
    expect(byIndexAndName.sheets.map((s) => s.name)).toEqual(["Hidden", "VeryHidden"])
  })

  it("stops at maxRows", async () => {
    const wb = await readSpreadsheetMl(CATEGORIES, { maxRows: 2 })
    expect(wb.sheets[0]!.rows).toHaveLength(2)
  })

  it("reads UTF-16 with a byte-order mark", async () => {
    const utf16 = new Uint8Array(2 + CATEGORIES.length * 2)
    utf16.set([0xff, 0xfe])
    for (let i = 0; i < CATEGORIES.length; i++) {
      const code = CATEGORIES.charCodeAt(i)
      utf16[2 + i * 2] = code & 0xff
      utf16[3 + i * 2] = code >> 8
    }

    const wb = await read(utf16)
    expect(wb.sheets[0]!.rows[1]![0]).toBe("Café")
  })

  it("decodes the encoding the XML declaration names", async () => {
    // LibreOffice's tdf#158483 fixture declares iso-8859-1 and has no BOM.
    // Read as UTF-8, "Código" came back as "C\uFFFDdigo".
    const xml = `<?xml version="1.0" encoding="iso-8859-1"?>
<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <ss:Worksheet ss:Name="Id"><ss:Table>
  <ss:Row><ss:Cell><ss:Data ss:Type="String">Código</ss:Data></ss:Cell><ss:Cell><ss:Data ss:Type="String">Preço</ss:Data></ss:Cell></ss:Row>
 </ss:Table></ss:Worksheet>
</ss:Workbook>`
    const latin1 = Uint8Array.from(xml, (ch) => ch.charCodeAt(0))

    const wb = await read(latin1)
    expect(wb.sheets[0]!.rows).toEqual([["Código", "Preço"]])
  })

  it("does not bring a pretty-printed rich text's indentation into the cell", async () => {
    // The shape of LibreOffice's tdf#158483 fixture: an indented <ss:Data>
    // whose text is wrapped in several formatting tags.
    const wb = await readSpreadsheetMl(`<?xml version="1.0"?>
<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <ss:Worksheet ss:Name="Id"><ss:Table>
  <ss:Row>
   <ss:Cell>
    <ss:Data xmlns:html="http://www.w3.org/TR/REC-html40" ss:Type="String">
     <html:B>
      <html:U>
       <html:Font html:Size="15">Id</html:Font>
      </html:U>
     </html:B>
    </ss:Data>
   </ss:Cell>
   <ss:Cell><ss:Data ss:Type="String">  kept as written  </ss:Data></ss:Cell>
  </ss:Row>
 </ss:Table></ss:Worksheet>
</ss:Workbook>`)

    expect(wb.sheets[0]!.rows).toEqual([["Id", "  kept as written  "]])
  })

  it("matches attributes by local name, whatever the prefix", async () => {
    const wb = await readSpreadsheetMl(`<?xml version="1.0"?>
<s:Workbook xmlns:s="urn:schemas-microsoft-com:office:spreadsheet">
 <s:Worksheet s:Name="Prefixed"><s:Table>
  <s:Row><s:Cell s:Index="2"><s:Data s:Type="Number">7</s:Data></s:Cell></s:Row>
 </s:Table></s:Worksheet>
</s:Workbook>`)

    expect(wb.sheets[0]!.name).toBe("Prefixed")
    expect(wb.sheets[0]!.rows).toEqual([[null, 7]])
  })

  it("refuses a far-away ss:Index instead of allocating its bounding box", async () => {
    const xml = workbook(` <Worksheet ss:Name="Bomb"><Table>
   <Row><Cell><Data ss:Type="String">A1</Data></Cell></Row>
   <Row ss:Index="1000000"><Cell ss:Index="16000"><Data ss:Type="String">far</Data></Cell></Row>
  </Table></Worksheet>`)

    await expect(readSpreadsheetMl(xml)).rejects.toThrow(ParseError)
    await expect(readSpreadsheetMl(xml)).rejects.toThrow(/maxTotalCells/)
  })

  it("refuses an index outside the sheet", async () => {
    const xml = workbook(` <Worksheet ss:Name="Out"><Table>
   <Row><Cell ss:Index="16385"><Data ss:Type="String">x</Data></Cell></Row>
  </Table></Worksheet>`)

    await expect(readSpreadsheetMl(xml)).rejects.toThrow(ParseError)
  })

  it("refuses a merge that reaches outside the sheet", async () => {
    const xml = workbook(` <Worksheet ss:Name="Wide"><Table>
   <Row><Cell ss:MergeAcross="1000000000"><Data ss:Type="String">x</Data></Cell></Row>
  </Table></Worksheet>`)

    await expect(readSpreadsheetMl(xml)).rejects.toThrow(ParseError)
    await expect(readSpreadsheetMl(xml)).rejects.toThrow(/outside the supported sheet bounds/)
  })

  it("refuses an ss:Index that is not a positive integer", async () => {
    const xml = workbook(` <Worksheet ss:Name="Bad"><Table>
   <Row ss:Index="0"><Cell><Data ss:Type="String">x</Data></Cell></Row>
  </Table></Worksheet>`)

    await expect(readSpreadsheetMl(xml)).rejects.toThrow(/ss:Index="0"/)
  })

  it("rejects XML with no Workbook", async () => {
    await expect(readSpreadsheetMl('<?xml version="1.0"?><rows/>')).rejects.toThrow(ParseError)
  })
})

describe("readSpreadsheetMl, from review", () => {
  it("is detected when a long comment pushes the root past the first 4 KB", async () => {
    const xml = `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<!-- ${"generated ".repeat(600)} -->
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <Worksheet ss:Name="Late"><Table><Row><Cell><Data ss:Type="String">found</Data></Cell></Row></Table></Worksheet>
</Workbook>`
    expect(xml.indexOf("<Workbook")).toBeGreaterThan(4096)

    expect(detectTextFormat(enc(xml))).toBe("spreadsheetml")
    expect((await read(enc(xml))).sheets[0]!.rows).toEqual([["found"]])
  })

  it("resolves a style with no ss:Parent through Default", async () => {
    // Every style inherits from Default: one that only sets a font shows a
    // number in Default's date format.
    const xml = workbook(` <Worksheet ss:Name="S"><Table>
   <Row><Cell ss:StyleID="bold"><Data ss:Type="Number">46037</Data></Cell><Cell ss:StyleID="general"><Data ss:Type="Number">46037</Data></Cell></Row>
  </Table></Worksheet>`).replace(
      /<Style ss:ID="Default"[\s\S]*?<\/Style>/,
      () => `<Style ss:ID="Default" ss:Name="Normal"><NumberFormat ss:Format="Short Date"/></Style>
  <Style ss:ID="bold"><Font ss:Bold="1"/></Style>
  <Style ss:ID="general"><NumberFormat/></Style>`,
    )

    expect((await readSpreadsheetMl(xml)).sheets[0]!.rows).toEqual([
      [new Date(Date.UTC(2026, 0, 15)), 46037],
    ])
  })

  it("resolves long and cyclic ss:Parent chains once per style", async () => {
    // Walking each chain from the top was quadratic in the style count.
    const count = 10_000
    const chained = Array.from(
      { length: count },
      (_, i) =>
        `<Style ss:ID="c${i}"${i + 1 < count ? ` ss:Parent="c${i + 1}"` : ""}>${i + 1 < count ? "" : '<NumberFormat ss:Format="yyyy-mm-dd"/>'}</Style>`,
    ).join("")
    const cyclic = Array.from(
      { length: count },
      (_, i) => `<Style ss:ID="y${i}" ss:Parent="y${(i + 1) % count}"/>`,
    ).join("")
    const xml = workbook(` <Worksheet ss:Name="S"><Table>
   <Row><Cell ss:StyleID="c0"><Data ss:Type="Number">46037</Data></Cell><Cell ss:StyleID="y0"><Data ss:Type="Number">7</Data></Cell></Row>
  </Table></Worksheet>`).replace("</Styles>", () => `${chained}${cyclic}</Styles>`)

    const started = performance.now()
    const rows = (await readSpreadsheetMl(xml)).sheets[0]!.rows
    expect(performance.now() - started).toBeLessThan(1000)

    expect(rows).toEqual([[new Date(Date.UTC(2026, 0, 15)), 7]])
  })

  it("places cells relative to the table's ss:TopCell and ss:LeftCell", async () => {
    // A range saved as XML carries its position there, and the rows' and
    // cells' ss:Index count from it.
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="Range"><Table ss:TopCell="3" ss:LeftCell="2">
   <Row><Cell><Data ss:Type="String">B3</Data></Cell><Cell ss:Index="3" ss:MergeAcross="1"><Data ss:Type="String">D3</Data></Cell></Row>
   <Row ss:Index="3"><Cell><Data ss:Type="String">B5</Data></Cell></Row>
  </Table></Worksheet>`),
    )
    const sheet = wb.sheets[0]!

    expect(sheet.rows[2]).toEqual([null, "B3", null, "D3"])
    expect(sheet.rows[4]).toEqual([null, "B5", null, null])
    expect(sheet.merges).toEqual([{ startRow: 2, endRow: 2, startCol: 3, endCol: 4 }])
  })

  it("refuses a merge whose area is over maxTotalCells, even with no data in it", async () => {
    const xml = workbook(` <Worksheet ss:Name="Huge"><Table>
   <Row><Cell ss:MergeAcross="16383" ss:MergeDown="1048575"/></Row>
  </Table></Worksheet>`)

    await expect(readSpreadsheetMl(xml)).rejects.toThrow(/merge covers/)
    await expect(readSpreadsheetMl(xml, { maxTotalCells: 100 })).rejects.toThrow(ParseError)
  })

  it("reads an encoding declared past the first 200 bytes", async () => {
    const xml = `<?xml version="1.0"${" ".repeat(300)}encoding="iso-8859-1"?>
<ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
 <ss:Worksheet ss:Name="S"><ss:Table><ss:Row><ss:Cell><ss:Data ss:Type="String">Código</ss:Data></ss:Cell></ss:Row></ss:Table></ss:Worksheet>
</ss:Workbook>`
    const latin1 = Uint8Array.from(xml, (ch) => ch.charCodeAt(0))

    expect((await readSpreadsheetMl(latin1)).sheets[0]!.rows).toEqual([["Código"]])
  })

  it("refuses an XML declaration that does not end, rather than guess its encoding", async () => {
    const xml = `<?xml version="1.0"${" ".repeat(5000)}encoding="iso-8859-1"?><ss:Workbook xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"/>`

    await expect(readSpreadsheetMl(enc(xml))).rejects.toThrow(/XML declaration/)
  })

  it("keeps a line break written between two rich-text runs", async () => {
    // Excel writes it as &#10;, which the parser decodes to "\n" before the
    // indentation filter sees it.
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="S"><Table>
   <Row><Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>A</B>&#10;<B>B</B></ss:Data></Cell></Row>
  </Table></Worksheet>`),
    )

    expect(wb.sheets[0]!.rows).toEqual([["A\nB"]])
  })
})

describe("readSpreadsheetMl, second review", () => {
  const root = '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">'
  const body =
    '<Worksheet><Table><Row><Cell><Data ss:Type="String" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">found</Data></Cell></Row></Table></Worksheet></Workbook>'

  it.each([
    ["inside the namespace", 30],
    ["inside the root's name", 4],
  ])("is detected when the first 4 KB end %s", async (_, into) => {
    // No processing instruction, so only the root's namespace says what it
    // is, and the first window ends before that is complete.
    const comment = `<!--${"x".repeat(4096 - into - "<!---->".length)}-->`
    const xml = `${comment}${root}${body}`
    expect(xml.slice(0, 4096).endsWith(root.slice(0, into))).toBe(true)

    expect(detectTextFormat(enc(xml))).toBe("spreadsheetml")
    expect((await read(enc(xml))).sheets[0]!.rows).toEqual([["found"]])
  })

  it("is not taken for a workbook when the namespace is only an attribute's value", async () => {
    // An ordinary XML record named Workbook keeps its tabular reading.
    const xml = `<?xml version="1.0"?>
<Workbook source="urn:schemas-microsoft-com:office:spreadsheet">
  <Row><Name>Travel</Name><Code>6001</Code></Row>
  <Row><Name>Meals</Name><Code>6002</Code></Row>
</Workbook>`

    expect(detectTextFormat(enc(xml))).toBe("xml")
    expect((await read(enc(xml))).sheets[0]!.rows.length).toBeGreaterThan(1)
  })

  it("is not taken for a workbook when the namespace is bound to another prefix", () => {
    const xml = `<Workbook xmlns:o="urn:schemas-microsoft-com:office:spreadsheet"><Row><A>1</A></Row></Workbook>`

    expect(detectTextFormat(enc(xml))).toBe("xml")
  })

  it("keeps a line break and the spaces beside it between two rich-text runs", async () => {
    // Written as &#10; it is content, spaces and all; written as a line
    // break in the source it is the file's layout.
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="S"><Table>
   <Row><Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>a</B>&#10;  <B>b</B></ss:Data></Cell></Row>
   <Row><Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>c</B>
<B>d</B></ss:Data></Cell></Row>
  </Table></Worksheet>`),
    )

    expect(wb.sheets[0]!.rows).toEqual([["a\n  b"], ["cd"]])
  })
})

describe("readSpreadsheetMl, third review", () => {
  const NS = "urn:schemas-microsoft-com:office:spreadsheet"
  const body = `<ss:Worksheet ss:Name="S"><ss:Table><ss:Row><ss:Cell><ss:Data ss:Type="String">found</ss:Data></ss:Cell></ss:Row></ss:Table></ss:Worksheet></ss:Workbook>`

  it.each([
    ["right after a comment", `<!--${"x".repeat(4096 - "<!---->".length)}-->`],
    ["in the whitespace after the declaration", `<?xml version="1.0"?>${"\n".repeat(5000)}`],
  ])("is detected when the first 4 KB end %s", async (_, prolog) => {
    const xml = `${prolog}<ss:Workbook xmlns:ss="${NS}">${body}`

    expect(detectTextFormat(enc(xml))).toBe("spreadsheetml")
    expect((await read(enc(xml))).sheets[0]!.rows).toEqual([["found"]])
  })

  it.each([
    ["after an attribute with a line break", `note='a\n b=" x' xmlns:ss="${NS}"`],
    ["written with a character reference", `xmlns:ss="${NS.replace(":", "&#58;")}"`],
  ])("is detected by a namespace %s", async (_, attrs) => {
    const xml = `<ss:Workbook ${attrs}>${body}`

    expect(detectTextFormat(enc(xml))).toBe("spreadsheetml")
    expect((await read(enc(xml))).sheets[0]!.rows).toEqual([["found"]])
  })

  it("is not taken for a workbook when a declaration is text inside a multiline attribute", () => {
    const xml = `<Workbook note='a\n xmlns="${NS}"'><Row><A>1</A></Row></Workbook>`

    expect(detectTextFormat(enc(xml))).toBe("xml")
  })

  it("keeps a nonbreaking space beside a line break between two rich-text runs", async () => {
    const wb = await readSpreadsheetMl(
      workbook(` <Worksheet ss:Name="S"><Table>
   <Row><Cell><ss:Data ss:Type="String" xmlns="http://www.w3.org/TR/REC-html40"><B>a</B>\u00a0
<B>b</B></ss:Data></Cell></Row>
  </Table></Worksheet>`),
    )

    expect(wb.sheets[0]!.rows).toEqual([["a\u00a0\nb"]])
  })
})
