import { describe, expect, it } from "vitest"
import { readXlsx } from "../src/xlsx/reader"
import { streamXlsxRows } from "../src/xlsx/stream-reader"
import { XlsxStreamWriter } from "../src/xlsx/stream-writer"
import { writeXlsx } from "../src/xlsx/writer"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"
import type { WriteSheet } from "../src/_types"

// #702 — Excel uses the `_xHHHH_` escape in sheet names, defined names and
// formulas as well as in cell text. A name and the references to it have to
// be escaped together, or the reference points at a sheet that is not there.

const NAME = "t_x0041_"

async function part(bytes: Uint8Array, path: string): Promise<string> {
  return new TextDecoder().decode(await new ZipReader(bytes).extract(path))
}

/** Rewrite parts of a package, to stand in for what Excel saved */
async function patch(
  bytes: Uint8Array,
  edits: Record<string, (xml: string) => string>,
): Promise<Uint8Array> {
  const zip = new ZipReader(bytes)
  const out = new ZipWriter()
  for (const path of zip.entries()) {
    const edit = edits[path]
    const data = await zip.extract(path)
    out.add(path, edit ? new TextEncoder().encode(edit(new TextDecoder().decode(data))) : data)
  }
  return out.build()
}

function formulaSheet(...formulas: string[]): WriteSheet {
  return {
    name: "Two",
    cells: new Map(formulas.map((formula, row) => [`${row},0`, { value: null, formula }])),
  }
}

describe("a literal _xHHHH_ in names and formulas", () => {
  it("reads the sheet name, defined name and formulas Excel saved", async () => {
    // The markup is what Excel for Mac 16.115.3 wrote, quoted in #702.
    const bytes = await patch(
      await writeXlsx({
        sheets: [{ name: "First", rows: [[42]] }, formulaSheet("A1", "A2")],
        namedRanges: [{ name: "nm", range: "First!$A$1" }],
      }),
      {
        "xl/workbook.xml": (xml) =>
          xml
            .replace('name="First"', 'name="t_x005f_x0041_"')
            .replace(
              '<definedName name="nm">First!$A$1<',
              '<definedName name="nm_x005f_x0041_">t_x005F_x0041_!$A$1<',
            ),
        "xl/worksheets/sheet2.xml": (xml) =>
          xml
            .replace("<f>A1</f>", "<f>t_x005F_x0041_!A1</f>")
            .replace("<f>A2</f>", '<f>"lit_x005F_x0041_"&amp;t_x005F_x0041_!A1</f>'),
      },
    )

    const workbook = await readXlsx(bytes, { readStyles: true })

    expect(workbook.sheets[0]!.name).toBe(NAME)
    expect(workbook.namedRanges).toEqual([{ name: "nm_x0041_", range: "t_x0041_!$A$1" }])
    const cells = workbook.sheets[1]!.cells!
    expect(cells.get("0,0")!.formula).toBe("t_x0041_!A1")
    expect(cells.get("1,0")!.formula).toBe('"lit_x0041_"&t_x0041_!A1')

    const rows: unknown[] = []
    for await (const row of streamXlsxRows(bytes, { sheet: NAME })) rows.push(row.values)
    expect(rows).toEqual([[42]])
  })

  it("writes them escaped, as Excel does", async () => {
    const bytes = await writeXlsx({
      sheets: [{ name: NAME, rows: [[42]] }, formulaSheet("t_x0041_!A1", '"lit_x0041_"')],
      namedRanges: [{ name: "nm_x0041_", range: "t_x0041_!$A$1" }],
    })

    const workbook = await part(bytes, "xl/workbook.xml")
    expect(workbook).toContain('<sheet name="t_x005F_x0041_"')
    expect(workbook).toContain(
      '<definedName name="nm_x005F_x0041_">t_x005F_x0041_!$A$1</definedName>',
    )
    const sheet = await part(bytes, "xl/worksheets/sheet2.xml")
    expect(sheet).toContain("<f>t_x005F_x0041_!A1</f>")
    expect(sheet).toContain('<f>"lit_x005F_x0041_"</f>')
  })

  it("escapes the sheet name in the stream writer", async () => {
    const writer = new XlsxStreamWriter({ name: NAME })
    writer.addRow([1])
    const bytes = await writer.finish()

    expect(await part(bytes, "xl/workbook.xml")).toContain('<sheet name="t_x005F_x0041_"')
    expect((await readXlsx(bytes)).sheets[0]!.name).toBe(NAME)
  })

  it("keeps everything else that refers to the sheet in step", async () => {
    const source: WriteSheet = {
      name: NAME,
      rows: [
        ["Region", "Sales"],
        ["EU", 10],
        ["US", 20],
      ],
    }
    const refs: WriteSheet = {
      name: "Refs",
      rows: [["c_x0041_"], [1], [null]],
      dataValidations: [
        { type: "list", range: "C1", formula1: "t_x0041_!$A$2:$A$3" },
        { type: "list", range: "C2", values: ["v_x0041_", "b"] },
        {
          type: "whole",
          operator: "between",
          range: "C3",
          formula1: "t_x0041_!$B$2",
          formula2: "t_x0041_!$B$3",
        },
      ],
      conditionalRules: [
        { type: "expression", priority: 1, range: "A1:A3", formula: "t_x0041_!$B$2>1" },
        {
          type: "colorScale",
          priority: 2,
          range: "A1:A3",
          colorScale: {
            cfvo: [
              { type: "min" },
              { type: "formula" as unknown as "num", value: "t_x0041_!$B$3" },
            ],
            colors: ["FFFF0000", "FF00FF00"],
          },
        },
      ],
      tables: [
        {
          name: "N_x0041_",
          displayName: "Tbl_x0041_",
          range: "A1:A3",
          showTotalRow: true,
          columns: [
            {
              name: "c_x0041_",
              totalFunction: "custom",
              totalFormula: "SUM(Tbl_x0041_[c_x0041_])",
            },
          ],
        },
      ],
      cells: new Map([
        ["0,4", { value: "go", hyperlink: { target: "", location: "t_x0041_!A1" } }],
      ]),
    }
    const pivot: WriteSheet = {
      name: "Pivot",
      pivotTables: [
        {
          name: "P",
          sourceSheet: NAME,
          rows: ["Region"],
          values: [{ field: "Sales", function: "sum" }],
        },
      ],
    }
    const bytes = await writeXlsx({ sheets: [source, refs, pivot] })

    // Nothing that names the sheet, the table or its column is left bare.
    for (const path of new ZipReader(bytes).entries()) {
      expect(await part(bytes, path), path).not.toMatch(/(?<!_x005F)_x0041_/)
    }

    const workbook = await readXlsx(bytes, { readStyles: true })
    const sheet = workbook.sheets[1]!
    expect(sheet.dataValidations).toMatchObject([
      { formula1: "t_x0041_!$A$2:$A$3" },
      { values: ["v_x0041_", "b"] },
      { formula1: "t_x0041_!$B$2", formula2: "t_x0041_!$B$3" },
    ])
    expect(sheet.conditionalRules).toMatchObject([
      { formula: "t_x0041_!$B$2>1" },
      { colorScale: { cfvo: [{ type: "min" }, { type: "formula", value: "t_x0041_!$B$3" }] } },
    ])
    expect(sheet.tables![0]).toMatchObject({
      name: "N_x0041_",
      displayName: "Tbl_x0041_",
      columns: [{ name: "c_x0041_", totalFormula: "SUM(Tbl_x0041_[c_x0041_])" }],
    })
    expect(sheet.cells!.get("0,4")!.hyperlink!.location).toBe("t_x0041_!A1")
    expect(workbook.pivotCaches![0]!.sourceSheet).toBe(NAME)
  })

  it("reads print settings when the quoted sheet name holds a comma", async () => {
    const pageSetup = {
      printArea: "$A$1:$B$2,$D$1:$E$2",
      printTitlesRow: "$1:$1",
      printTitlesColumn: "$A:$A",
    }
    const names = ["A,B", "It's, 1"]
    const plain = await writeXlsx({
      sheets: names.map((name) => ({ name, rows: [[1]], pageSetup })),
    })
    // The same comma spelled as an escape, which only decoding turns back.
    const escaped = await patch(plain, {
      "xl/workbook.xml": (xml) => xml.replaceAll("A,B", "A_x002C_B"),
    })

    for (const bytes of [plain, escaped]) {
      const { sheets } = await readXlsx(bytes)
      expect(sheets.map((s) => s.name)).toEqual(names)
      for (const sheet of sheets) expect(sheet.pageSetup).toMatchObject(pageSetup)
    }
  })

  it("escapes a cached string formula result", async () => {
    const bytes = await writeXlsx({
      sheets: [
        {
          name: "S",
          cells: new Map([
            ["0,0", { value: null, formula: 'T("x")', formulaResult: "lit_x0041_" }],
            [
              "1,0",
              { value: null, formula: "NA()", formulaResult: "#N/A", formulaResultType: "error" },
            ],
          ]),
        },
      ],
    })

    const xml = await part(bytes, "xl/worksheets/sheet1.xml")
    expect(xml).toContain("<v>lit_x005F_x0041_</v>")
    expect(xml).toContain("<v>#N/A</v>")
    const cells = (await readXlsx(bytes, { readStyles: true })).sheets[0]!.cells!
    expect(cells.get("0,0")!.formulaResult).toBe("lit_x0041_")
  })
})
