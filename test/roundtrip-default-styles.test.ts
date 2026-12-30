import { describe, expect, it, vi } from "vitest"
import { openedValues } from "../src/_opened-values"
import { readXlsx } from "../src/xlsx/reader"
import * as worksheetWriter from "../src/xlsx/worksheet-writer"
import { writeXlsx } from "../src/xlsx/writer"
import { openXlsx, saveXlsx } from "../src/xlsx/roundtrip"
import { cloneSheet, copyRange, replaceCells } from "../src/sheet-ops"

// The README round trip passes no options. saveXlsx rebuilds styles.xml
// from the cells, so openXlsx has to read styles by default or every
// format in the file is dropped on save.

async function styledInput(): Promise<Uint8Array> {
  return writeXlsx({
    sheets: [
      {
        name: "S",
        rows: [["Title", 1234.5]],
        cells: new Map([
          ["0,0", { value: "Title", style: { font: { bold: true } } }],
          ["0,1", { value: 1234.5, style: { numFmt: '#,##0.00 "EUR"' } }],
        ]),
      },
    ],
  })
}

describe("openXlsx -> saveXlsx with no options", () => {
  it("keeps cell styles", async () => {
    const out = await saveXlsx(await openXlsx(await styledInput()))
    const cells = (await readXlsx(out, { readStyles: true })).sheets[0].cells!

    expect(cells.get("0,0")?.style?.font?.bold).toBe(true)
    expect(cells.get("0,1")?.style?.numFmt).toBe('#,##0.00 "EUR"')
  })

  it("keeps them when readStyles is passed as undefined", async () => {
    // An options object forwarded from a caller often has the key with no value.
    const out = await saveXlsx(await openXlsx(await styledInput(), { readStyles: undefined }))
    const cells = (await readXlsx(out, { readStyles: true })).sheets[0].cells!

    expect(cells.get("0,0")?.style?.font?.bold).toBe(true)
  })

  it("drops them with readStyles: false", async () => {
    const out = await saveXlsx(await openXlsx(await styledInput(), { readStyles: false }))
    const cells = (await readXlsx(out, { readStyles: true })).sheets[0].cells

    expect(cells?.get("0,0")?.style?.font?.bold).toBeUndefined()
  })
})

describe("openXlsx -> edit -> saveXlsx on styled cells", () => {
  it("writes an edit made through rows, and keeps the cell's style", async () => {
    const wb = await openXlsx(await styledInput())
    wb.sheets[0].rows[0][0] = "Updated!"
    wb.sheets[0].rows[0][1] = 7
    const back = await readXlsx(await saveXlsx(wb), { readStyles: true })

    expect(back.sheets[0].rows[0]).toEqual(["Updated!", 7])
    expect(back.sheets[0].cells!.get("0,0")?.style?.font?.bold).toBe(true)
    expect(back.sheets[0].cells!.get("0,1")?.style?.numFmt).toBe('#,##0.00 "EUR"')
  })

  it("writes an edit made through cells", async () => {
    const wb = await openXlsx(await styledInput())
    wb.sheets[0].cells!.get("0,0")!.value = "From cells"
    const back = await readXlsx(await saveXlsx(wb))

    expect(back.sheets[0].rows[0][0]).toBe("From cells")
  })

  it("lets the cells entry win when both were edited", async () => {
    const wb = await openXlsx(await styledInput())
    wb.sheets[0].rows[0][0] = "From rows"
    wb.sheets[0].cells!.get("0,0")!.value = "From cells"
    const back = await readXlsx(await saveXlsx(wb))

    expect(back.sheets[0].rows[0][0]).toBe("From cells")
  })

  it("leaves a formula cell's formula in place", async () => {
    const input = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [[1, 2, null]],
          cells: new Map([
            ["0,2", { value: 3, formula: "A1+B1", style: { font: { bold: true } } }],
          ]),
        },
      ],
    })
    const wb = await openXlsx(input)
    wb.sheets[0].rows[0][2] = 99
    const back = await readXlsx(await saveXlsx(wb))

    expect(back.sheets[0].cells!.get("0,2")?.formula).toBe("A1+B1")
  })

  it("writes a row edit to a cell copied with copyRange after opening", async () => {
    const wb = await openXlsx(await styledInput())
    copyRange(wb.sheets[0], "A1", "C1")
    wb.sheets[0].rows[0][2] = "Edited copy"
    const back = await readXlsx(await saveXlsx(wb), { readStyles: true })

    expect(back.sheets[0].rows[0][2]).toBe("Edited copy")
    expect(back.sheets[0].cells!.get("0,2")?.style?.font?.bold).toBe(true)
  })

  it("keeps an entry the caller builds, over the row's value", async () => {
    const wb = await openXlsx(await styledInput())
    wb.sheets[0].cells!.set("0,0", { value: "New", type: "string" })
    wb.sheets[0].cells!.set("1,0", { value: "Total", type: "string" })
    const back = await readXlsx(await saveXlsx(wb))

    expect(back.sheets[0].rows[0][0]).toBe("New")
    expect(back.sheets[0].rows[1]?.[0]).toBe("Total")
  })

  it("writes a row edit to a styled cell of a cloned sheet", async () => {
    const wb = await openXlsx(await styledInput())
    const copy = cloneSheet(wb.sheets[0], "Copy")
    wb.sheets.push(copy)
    copy.rows[0][0] = "Edited clone"
    const back = await readXlsx(await saveXlsx(wb))

    expect(back.sheets[1].rows[0][0]).toBe("Edited clone")
  })

  it("shares the detached snapshot of repeated dates while keeping edits independent", async () => {
    const day = new Date(Date.UTC(2025, 0, 1))
    const input = await writeXlsx({ sheets: [{ name: "S", rows: [[day, day, day]] }] })
    const wb = await openXlsx(input)
    const sheet = wb.sheets[0]
    const first = sheet.cells!.get("0,0")!
    const second = sheet.cells!.get("0,1")!
    const snapshot = openedValues(first)![1]
    expect(openedValues(second)![1]).toBe(snapshot)
    ;(first.value as Date).setUTCFullYear(2026)
    sheet.rows[0][1] = new Date(Date.UTC(2030, 0, 1))
    expect(snapshot).toEqual(day)
    const back = await readXlsx(await saveXlsx(wb))
    expect(back.sheets[0].rows[0]).toEqual([
      new Date(Date.UTC(2026, 0, 1)),
      new Date(Date.UTC(2030, 0, 1)),
      day,
    ])
  })

  it("compares a date by its time, so an entry's date changed in place still wins", async () => {
    const day = new Date(Date.UTC(2025, 0, 1))
    const input = await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [[day]],
          cells: new Map([["0,0", { value: day, style: { numFmt: "yyyy-mm-dd" } }]]),
        },
      ],
    })
    const wb = await openXlsx(input)
    const cell = wb.sheets[0].cells!.get("0,0")!
    wb.sheets[0].rows[0][0] = new Date(Date.UTC(2030, 0, 1))
    ;(cell.value as Date).setUTCFullYear(2026)
    const back = await readXlsx(await saveXlsx(wb))

    expect((back.sheets[0].rows[0][0] as Date).getUTCFullYear()).toBe(2026)
  })

  it("writes a row edit to a copy of a cell that replaceCells changed first", async () => {
    const wb = await openXlsx(await styledInput())
    replaceCells(wb.sheets[0], "Title", "Before copy")
    copyRange(wb.sheets[0], "A1", "C1")
    wb.sheets[0].rows[0][2] = "After copy"
    const back = await readXlsx(await saveXlsx(wb))

    expect(back.sheets[0].rows[0][2]).toBe("After copy")
  })

  it("lets a copied entry that was edited alone win, as its source does", async () => {
    const wb = await openXlsx(await styledInput())
    wb.sheets[0].cells!.get("0,0")!.value = "From cells"
    copyRange(wb.sheets[0], "A1", "C1")
    const back = await readXlsx(await saveXlsx(wb))

    expect(back.sheets[0].rows[0][0]).toBe("From cells")
    expect(back.sheets[0].rows[0][2]).toBe("From cells")
  })
})

async function richInput() {
  const value = "Hello world"
  const richText = [{ text: "Hello", font: { bold: true } }, { text: " world" }]
  return openXlsx(
    await writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [[value]],
          cells: new Map([["0,0", { value, richText, style: { font: { italic: true } } }]]),
        },
      ],
    }),
  )
}

describe("saveXlsx reconciles rich text and explicit clears", () => {
  it("writes a cell value edit instead of its original runs without mutating the workbook", async () => {
    const wb = await richInput()
    const cell = wb.sheets[0].cells!.get("0,0")!
    cell.value = "From cell"
    const back = (await readXlsx(await saveXlsx(wb), { readStyles: true })).sheets[0]
    expect(back.rows[0][0]).toBe("From cell")
    expect(back.cells!.get("0,0")?.richText).toBeUndefined()
    expect(back.cells!.get("0,0")?.style?.font?.italic).toBe(true)
    expect(cell.richText?.[0].text).toBe("Hello")
    expect(wb.sheets[0].rows[0][0]).toBe("Hello world")
  })

  it("retains updated runs when the caller edits the runs too", async () => {
    const wb = await richInput()
    const cell = wb.sheets[0].cells!.get("0,0")!
    cell.value = "Hi world"
    cell.richText![0].text = "Hi"
    const back = (await readXlsx(await saveXlsx(wb))).sheets[0]
    expect(back.rows[0][0]).toBe("Hi world")
    expect(back.cells!.get("0,0")?.richText?.[0]).toMatchObject({
      text: "Hi",
      font: { bold: true },
    })
  })

  it("saves replaceCells and direct edits to copied rich text independently", async () => {
    const wb = await richInput()
    const sheet = wb.sheets[0]
    copyRange(sheet, "A1", "B1")
    replaceCells(sheet, "Hello world", "Updated")
    sheet.cells!.get("0,1")!.value = 7
    expect((await readXlsx(await saveXlsx(wb))).sheets[0].rows[0]).toEqual(["Updated", 7])
  })

  it("lets a new formula replace the old rich text", async () => {
    const wb = await richInput()
    const cell = wb.sheets[0].cells!.get("0,0")!
    cell.formula = "1+2"
    cell.formulaResult = 3
    const back = (await readXlsx(await saveXlsx(wb))).sheets[0]
    expect(back.cells!.get("0,0")).toMatchObject({ formula: "1+2", formulaResult: 3 })
  })

  it("clears multiple values from cells without falling back to stale rows", async () => {
    const wb = await openXlsx(await styledInput())
    const sheet = wb.sheets[0]
    sheet.rows[0][0] = "Also edited"
    sheet.rows[0].push("keep")
    sheet.cells!.get("0,0")!.value = null
    sheet.cells!.get("0,1")!.value = null
    const back = (await readXlsx(await saveXlsx(wb), { readStyles: true })).sheets[0]
    expect(back.rows[0]).toEqual([null, null, "keep"])
    expect(back.cells!.get("0,0")?.style?.font?.bold).toBe(true)
    expect(sheet.rows[0]).toEqual(["Also edited", 1234.5, "keep"])
  })
})

it("copies a rich cell after a value edit without reviving the original runs", async () => {
  const wb = await richInput()
  const sheet = wb.sheets[0]
  sheet.cells!.get("0,0")!.value = "Changed"
  copyRange(sheet, "A1", "B1")
  expect((await readXlsx(await saveXlsx(wb))).sheets[0].rows[0]).toEqual(["Changed", "Changed"])
})

it("copies a replacement as the new baseline for a later row edit", async () => {
  const wb = await richInput()
  const sheet = wb.sheets[0]
  replaceCells(sheet, "Hello world", "Updated")
  copyRange(sheet, "A1", "B1")
  copyRange(sheet, "A1", "C1")
  sheet.rows[0][2] = "Later"
  expect((await readXlsx(await saveXlsx(wb))).sheets[0].rows[0]).toEqual([
    "Updated",
    "Updated",
    "Later",
  ])
})

it("reconciles edits in the current writer row without copying the input grid or cell map", async () => {
  const wb = await openXlsx(await styledInput())
  const { rows, cells } = wb.sheets[0]
  rows[0][0] = "New title"
  cells!.get("0,1")!.value = null
  rows[0].push("keep")
  const write = vi.spyOn(worksheetWriter, "writeWorksheetXml")
  try {
    const saved = await saveXlsx(wb)
    const sheet = write.mock.calls[0][0]
    expect(sheet.rows === rows).toBe(true)
    expect(sheet.cells === cells).toBe(true)
    expect((await readXlsx(saved)).sheets[0].rows[0]).toEqual(["New title", null, "keep"])
    expect(cells!.get("0,0")!.value).toBe("Title")
    expect(rows[0][1]).toBe(1234.5)
    rows[0][0] = "Another save"
    expect((await readXlsx(await saveXlsx(wb))).sheets[0].rows[0]).toEqual([
      "Another save",
      null,
      "keep",
    ])
  } finally {
    write.mockRestore()
  }
})
