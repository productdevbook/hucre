import { describe, expect, it } from "vitest"
import { writeXlsx } from "../src/xlsx/writer"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { ZipReader } from "../src/zip/reader"
import { ZipWriter } from "../src/zip/writer"

// Built-in id 14 is Excel's locale short date. The reader resolves it to
// "m/d/yyyy", and saveXlsx used to register that code as custom format
// 164, so every date in a round-tripped workbook turned into a literal
// month-first date (3/15/2026 instead of 15.03.2026 in a Polish Excel).

async function part(bytes: Uint8Array, path: string): Promise<string> {
  return new TextDecoder().decode(await new ZipReader(bytes).extract(path))
}

async function rewrite(
  bytes: Uint8Array,
  path: string,
  edit: (xml: string) => string,
): Promise<Uint8Array> {
  const all = await new ZipReader(bytes).extractAll()
  const zw = new ZipWriter()
  for (const [name, data] of all) {
    zw.add(
      name,
      name === path ? new TextEncoder().encode(edit(new TextDecoder().decode(data))) : data,
    )
  }
  return zw.build()
}

const cellXfs = (styles: string) => styles.match(/<cellXfs[^>]*>[\s\S]*<\/cellXfs>/)![0]

/** A cell styled with a built-in id and no <numFmt> entry, as Excel writes it. */
async function excelCell(numFmt: string, builtinId: number): Promise<Uint8Array> {
  const base = await writeXlsx({
    sheets: [
      {
        name: "S",
        rows: [[46096]],
        cells: new Map([["0,0", { value: 46096, style: { numFmt } }]]),
      },
    ],
  })
  return rewrite(base, "xl/styles.xml", (x) =>
    x
      .replace(/<numFmts[^>]*>[\s\S]*?<\/numFmts>/, "")
      .replace(/numFmtId="164"/g, `numFmtId="${builtinId}"`),
  )
}

async function roundTrip(bytes: Uint8Array): Promise<string> {
  const out = await saveXlsx(await openXlsx(bytes, { readStyles: true }))
  return part(out, "xl/styles.xml")
}

describe("built-in number format ids", () => {
  it("keeps id 14 through openXlsx -> saveXlsx", async () => {
    const styles = await roundTrip(await excelCell("yyyy-mm-dd", 14))
    expect(cellXfs(styles)).toContain('numFmtId="14"')
    expect(styles).not.toContain('formatCode="m/d/yyyy"')
  })

  it("keeps a built-in percent id through openXlsx -> saveXlsx, with no <numFmt> entry", async () => {
    const styles = await roundTrip(await excelCell("0.00%", 10))
    expect(cellXfs(styles)).toContain('numFmtId="10"')
    expect(styles).not.toContain("<numFmts")
  })

  it("writeXlsx keeps the literal m/d/yyyy as a custom format", async () => {
    const styles = await part(
      await writeXlsx({
        sheets: [
          {
            name: "S",
            rows: [[46096]],
            cells: new Map([["0,0", { value: 46096, style: { numFmt: "m/d/yyyy" } }]]),
          },
        ],
      }),
      "xl/styles.xml",
    )
    expect(cellXfs(styles)).toContain('numFmtId="164"')
    expect(styles).toContain('formatCode="m/d/yyyy"')
  })

  it("saveXlsx leaves a code the file never used by id custom", async () => {
    const opened = await openXlsx(await excelCell("yyyy-mm-dd", 14), { readStyles: true })
    opened.sheets[0].cells!.set("1,0", { value: 1, type: "number", style: { numFmt: "0.00%" } })
    const styles = await part(await saveXlsx(opened), "xl/styles.xml")
    expect(styles).toContain('formatCode="0.00%"')
  })

  it("keeps ids 5-8 custom through saveXlsx: they mean the locale's currency", async () => {
    const styles = await roundTrip(await excelCell("$#,##0_);\\($#,##0\\)", 5))
    expect(cellXfs(styles)).toContain('numFmtId="164"')
  })

  it("keeps ids 37-40 custom through saveXlsx: Excel defines them with _);", async () => {
    const styles = await roundTrip(await excelCell("#,##0 ;(#,##0)", 37))
    expect(cellXfs(styles)).toContain('numFmtId="164"')
    expect(styles).toContain('formatCode="#,##0 ;(#,##0)"')
  })

  it("keeps id 47 custom through saveXlsx: Excel defines it with a colon", async () => {
    const styles = await roundTrip(await excelCell("mmss.0", 47))
    expect(cellXfs(styles)).toContain('numFmtId="164"')
    expect(styles).toContain('formatCode="mmss.0"')
  })
})
