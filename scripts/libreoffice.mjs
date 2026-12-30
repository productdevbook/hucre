// ── Does LibreOffice open what hucre writes? ─────────────────────────
//
// Every write test in this repository reads the file back with hucre, so
// it answers "does hucre agree with itself". #687 is what that misses:
// `writeOdsStream` packages passed `unzip -t`, 7z, Python's zipfile and
// hucre's own reader, and LibreOffice refused every one of them, because
// it walks local headers and the stored `mimetype` entry had its sizes in
// a trailing data descriptor.
//
// So: write the same rows through every writer, have LibreOffice convert
// each file to CSV, and compare the cells. It runs the built bundle, as
// smoke.mjs does, and needs `soffice` on PATH (or SOFFICE=/path/to/it).
//
//   bun run build && node scripts/libreoffice.mjs

import { deepStrictEqual } from "node:assert"
import { mkdtempSync, writeFileSync, readFileSync, existsSync, rmSync } from "node:fs"
import { spawnSync } from "node:child_process"
import { tmpdir } from "node:os"
import { join } from "node:path"
import { pathToFileURL } from "node:url"
import { crc32, deflateSync } from "node:zlib"
import {
  readOds,
  streamOdsRows,
  readXlsx,
  streamXlsxRows,
  writeOds,
  writeOdsStream,
  OdsStreamWriter,
  writeXlsx,
  writeXlsxStream,
  XlsxStreamWriter,
} from "../dist/index.mjs"

const soffice = process.env.SOFFICE ?? "soffice"

const SMALL = [
  ["Name", "Amount", "Count"],
  ["Ada", 1234.5, 1],
  ["Grace", -0.25, 2],
]
// Enough rows that the streaming writers emit more than one chunk per part.
const BIG = [["Name", "Amount", "Count"]]
for (let i = 0; i < 2000; i++) BIG.push([`r${i}`, i * 1.5, i])

async function drain(stream) {
  return new Uint8Array(await new Response(stream).arrayBuffer())
}

function incremental(Writer, rows) {
  const writer = new Writer({ name: "S" })
  for (const row of rows) writer.addRow(row)
  return writer.finish()
}

const cases = []
for (const [label, rows] of [
  ["small", SMALL],
  ["big", BIG],
]) {
  const sheets = [{ name: "S", rows }]
  cases.push(
    [`writeOds-${label}.ods`, rows, () => writeOds({ sheets })],
    [`writeOdsStream-${label}.ods`, rows, () => drain(writeOdsStream(rows, { name: "S" }))],
    [
      `writeOdsStream-zip64-${label}.ods`,
      rows,
      () => drain(writeOdsStream(rows, { name: "S", zip64: true })),
    ],
    [`OdsStreamWriter-${label}.ods`, rows, () => incremental(OdsStreamWriter, rows)],
    [`writeXlsx-${label}.xlsx`, rows, () => writeXlsx({ sheets })],
    [`writeXlsxStream-${label}.xlsx`, rows, () => drain(writeXlsxStream(rows, { name: "S" }))],
    [
      `writeXlsxStream-zip64-${label}.xlsx`,
      rows,
      () => drain(writeXlsxStream(rows, { name: "S", zip64: true })),
    ],
    [`XlsxStreamWriter-${label}.xlsx`, rows, () => incremental(XlsxStreamWriter, rows)],
  )
}

const work = mkdtempSync(join(tmpdir(), "hucre-libreoffice-"))
let failures = 0

function resaveOds(name, bytes) {
  const input = join(work, name)
  const output = join(work, "resaved")
  writeFileSync(input, bytes)
  const result = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--convert-to",
      "ods",
      "--outdir",
      output,
      input,
    ],
    { stdio: "inherit" },
  )
  if (result.error) throw result.error
  if (result.status !== 0) throw new Error(`Calc could not resave ${name}`)
  return readFileSync(join(output, name))
}

async function checkOdsFormulaEdit() {
  const formula = "'Unit Cost'!$A$1*'O''Brien Sales'!A1+Fee"
  // The same spelling must resolve to a different cell in each formula.
  const namedRanges = [
    { name: "BasePrice", range: "'Unit Cost'!$A$1" },
    { name: "Fee", range: "'Unit Cost'!$B$1", scope: "Summary" },
    { name: "Fee", range: "'O''Brien Sales'!$A$1", scope: "O'Brien Sales" },
  ]
  const original = await writeOds({
    sheets: [
      { name: "Summary", rows: [[null]], cells: new Map([["0,0", { formula, value: null }]]) },
      { name: "Unit Cost", rows: [[6, 3]] },
      {
        name: "O'Brien Sales",
        rows: [[4, null]],
        cells: new Map([["0,1", { formula: "Fee+BasePrice", value: null }]]),
      },
    ],
    namedRanges,
  })

  async function verify(bytes, quantity, total, subtotal) {
    const book = await readOds(bytes)
    const result = book.sheets[0].cells.get("0,0")
    deepStrictEqual(result.formula, formula)
    deepStrictEqual(result.value, total)
    deepStrictEqual(book.sheets[2].cells.get("0,1").formula, "Fee+BasePrice")
    deepStrictEqual(book.namedRanges, namedRanges)
    deepStrictEqual(
      book.sheets.map((sheet) => sheet.rows),
      [[[total]], [[6, 3]], [[quantity, subtotal]]],
    )
    if (total !== null) {
      deepStrictEqual(
        await Array.fromAsync(streamOdsRows(bytes, { sheets: ["Summary"] }), (row) => row.values),
        [[total]],
      )
    }
    return book
  }

  await verify(original, 4, null, null)
  const book = await verify(resaveOds("formula.ods", original), 4, 27, 10)
  book.sheets[2].rows[0][0] = 7
  // Clear both cached results so only Calc can supply the new totals.
  for (const [sheet, col] of [
    [book.sheets[0], 0],
    [book.sheets[2], 1],
  ]) {
    sheet.rows[0][col] = null
    sheet.cells.get(`0,${col}`).value = null
  }
  const edited = await writeOds(book)
  await verify(edited, 7, null, null)
  await verify(resaveOds("formula-edited.ods", edited), 7, 45, 13)
  console.log("  ok   Calc ODS quoted sheets and scoped names after edit (27 → 45, 10 → 13)")
}

async function checkRelativeOdsNames() {
  // At A1, C2 and B3 relative to B2 resolve to B1 and A2. A reader
  // resetting either base to A1 would use the decoys 100 and 200.
  const formula = "NextValue+Below"
  const baseCell = "Data!$B$2"
  const namedRanges = [
    { name: "NextValue", range: "Data!C2", baseCell },
    { name: "Below", range: "Data!B3", baseCell, scope: "Data" },
  ]
  const original = await writeOds({
    sheets: [
      {
        name: "Data",
        rows: [
          [null, 7],
          [10, 0, 100],
          [0, 200],
        ],
        cells: new Map([["0,0", { formula, value: null }]]),
      },
    ],
    namedRanges,
  })

  async function check(bytes, expected) {
    const book = await readOds(bytes)
    const sheet = book.sheets[0]
    deepStrictEqual(book.namedRanges, namedRanges)
    deepStrictEqual(sheet.cells.get("0,0").formula, formula)
    deepStrictEqual(sheet.rows[0][0], expected)
    return book
  }

  const book = await check(resaveOds("relative.ods", original), 17)
  const sheet = book.sheets[0]
  sheet.rows[0][1] = 9
  sheet.rows[1][0] = 12
  sheet.rows[0][0] = null
  sheet.cells.get("0,0").value = null
  const edited = await writeOds(book)
  await check(edited, null)
  await check(resaveOds("relative-edited.ods", edited), 21)
  console.log("  ok   Calc ODS workbook and local names relative to B2 after edit (17 → 21)")
}

// What a CSV cannot show: sizes, hidden flags and cell formats, as Calc
// keeps them in ODS and as it converts them to XLSX.
async function checkOdsLayoutAndStyles() {
  const color = { rgb: "000000" }
  const red = { rgb: "FF0000" }
  const styles = [
    { font: { name: "Courier New", underline: true, strikethrough: true } },
    { font: { name: "Arial", underline: "double" } },
    ...[
      "hair",
      "thin",
      "medium",
      "thick",
      "double",
      "dotted",
      "dashed",
      "mediumDashed",
      "dashDot",
      "mediumDashDot",
      "dashDotDot",
      "mediumDashDotDot",
    ].map((style) => ({ border: { top: { style, color: red }, left: { style, color } } })),
    { border: { diagonal: { style: "thin", color }, diagonalUp: true, diagonalDown: true } },
    ...["left", "center", "right", "justify", "fill"].map((horizontal) => ({
      alignment: { horizontal },
    })),
    ...["top", "center", "bottom"].map((vertical) => ({ alignment: { vertical } })),
    { alignment: { wrapText: true } },
    { alignment: { horizontal: "left", indent: 2 } },
    { alignment: { horizontal: "right", indent: 1 } },
    { alignment: { textRotation: 45 } },
    { alignment: { textRotation: 135 } },
    { alignment: { textRotation: 255 } },
    { alignment: { shrinkToFit: true } },
    { alignment: { readingOrder: "rtl" } },
    { alignment: { readingOrder: "ltr" } },
    { protection: { locked: false } },
    { protection: { hidden: true } },
    { protection: { locked: false, hidden: true } },
  ]
  const original = await writeOds({
    sheets: [
      {
        name: "Layout",
        rows: [styles.map((_, i) => i), [1], [2], [3]],
        cells: new Map(styles.map((style, i) => [`0,${i}`, { style }])),
        columns: [{ width: 30 }, { width: 5 }, { hidden: true }, { width: 12, hidden: true }],
        rowDefs: new Map([
          [1, { height: 40 }],
          [2, { hidden: true }],
        ]),
      },
      { name: "Hidden", rows: [[1]], hidden: true },
    ],
  })

  const sheets = (await readOds(resaveOds("layout.ods", original), { readStyles: true })).sheets
  const [layout] = sheets
  deepStrictEqual(
    styles.map((_, i) => layout.cells.get(`0,${i}`).style),
    styles,
  )
  // Calc states a width on every column, so only the set ones are compared.
  deepStrictEqual(
    [0, 1, 3].map((i) => layout.columns[i].width),
    [30, 5, 12],
  )
  deepStrictEqual(
    layout.columns.slice(0, 4).map((column) => column.hidden),
    [undefined, undefined, true, true],
  )
  deepStrictEqual(
    [...layout.rowDefs],
    [
      [1, { height: 40 }],
      [2, { hidden: true }],
    ],
  )
  deepStrictEqual(
    sheets.map((sheet) => sheet.hidden),
    [undefined, true],
  )

  const input = join(work, "layout.ods")
  const output = join(work, "layout")
  const converted = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--convert-to",
      "xlsx",
      "--outdir",
      output,
      input,
    ],
    { stdio: "inherit" },
  )
  if (converted.error) throw converted.error
  const xlsx = await readXlsx(readFileSync(join(output, "layout.xlsx")), { readStyles: true })
  const [sheet, hidden] = xlsx.sheets
  styles.forEach((want, i) => {
    const got = sheet.cells.get(`0,${i}`).style
    for (const key of ["name", "underline", "strikethrough"]) {
      if (want.font) deepStrictEqual(got.font[key], want.font[key])
    }
    for (const side of ["top", "left", "diagonal"]) {
      deepStrictEqual(got.border?.[side]?.style, want.border?.[side]?.style)
    }
    for (const key of ["indent", "textRotation", "shrinkToFit", "readingOrder"]) {
      if (want.alignment?.[key] !== undefined) {
        deepStrictEqual(got.alignment?.[key], want.alignment[key], key)
      }
    }
    if (want.protection) {
      deepStrictEqual(got.protection?.locked ?? true, want.protection.locked ?? true)
      deepStrictEqual(got.protection?.hidden ?? false, want.protection.hidden ?? false)
    }
    for (const [key, value] of Object.entries(want.alignment ?? {})) {
      deepStrictEqual(got.alignment[key], value)
    }
  })
  deepStrictEqual(
    [sheet.columns[2].hidden, sheet.columns[3].hidden, hidden.hidden],
    [true, true, true],
  )
  deepStrictEqual([sheet.rowDefs.get(1).height, sheet.rowDefs.get(2).hidden], [40, true])
  console.log("  ok   Calc ODS sizes, hidden flags and cell formats, resaved and as XLSX")
}

function convert(name, bytes, to) {
  const input = join(work, name)
  const output = join(work, `as-${to}`)
  writeFileSync(input, bytes)
  const result = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--convert-to",
      to,
      "--outdir",
      output,
      input,
    ],
    { stdio: "inherit" },
  )
  if (result.error) throw result.error
  if (result.status !== 0) throw new Error(`Calc could not convert ${name}`)
  return readFileSync(join(output, name.replace(/\.[^.]+$/, `.${to}`)))
}

// Times, rich text, tab colour and data validation, in both directions: what
// hucre writes as Calc keeps it, and what Calc writes. Panes are view state,
// which a headless conversion does not carry, so they are not checked here.
// Each expected value is worked out by hand from the two rows of numbers
// and the other sheets. No formula carries a cached value, so Calc computes it.
const FORMULAS = [
  ["SUM(A1,B1)", "5"],
  ["SUM(A1:B2)", "17"],
  ["SUM(A:A)", "7"],
  ["SUM(2:2)", "23"],
  ["SUM(Data!A1:B1)", "300"],
  ["'My Sheet'!A1", "13"],
  ["'O''Brien'!$A$1", "17"],
  ["SUM('Data:My Sheet'!A1)", "113"],
  ["SUM((A1,B1))", "5"],
  ["SUM(A1:B2 B1:C3)", "10"],
  ["INDEX({1,2;3,4},2,1)", "3"],
  ["-A1^2", "4"],
  ['"a,b;c"&"q""x"', 'a,b;cq"x'],
  ["ISNA(#N/A)", "TRUE"],
  ["SUM(total,2)", "102"],
  ["IF(A1>=1,TRUE,FALSE)", "TRUE"],
  ["IF(A1,,2)", "0"],
  ["SUM(A1:INDEX(B:B,2))", "17"],
  ["CEILING(-2.5,-2)", "-4"],
  ["FLOOR(-2.5,-2)", "-2"],
  ["CONCAT(A1,B1)", "23"],
  ["IFS(A1>5,1,TRUE,2)", "2"],
  ["TDIST(1,1,1)", "0.25"],
  ["_xlfn.F.DIST(1,2,2,TRUE)", "0.5"],
  ["_xlfn.LET(_xlpm.x,2,_xlpm.x*3)", "6"],
  ["_xlfn.XLOOKUP(2,A1:C1,A2:C2)", "5"],
  ['_xlfn.TEXTJOIN(",",TRUE,A1:C1)', "2,3,4"],
  ['ENCODEURL("a b")', "a%20b"],
]

async function checkOdsOutlineAndBreaks() {
  const rowDefs = new Map([
    [1, { outlineLevel: 1 }],
    [2, { outlineLevel: 2, hidden: true }],
    [3, { outlineLevel: 1, collapsed: true }],
  ])
  const columns = [{}, { outlineLevel: 1, hidden: true }, { collapsed: true }]
  const ods = await writeOds({
    sheets: [
      {
        name: "S",
        rows: [[0], [1], [2], [3], [4]],
        rowDefs,
        columns,
        rowBreaks: [0],
        colBreaks: [1],
      },
    ],
  })
  const [sheet] = (await readOds(resaveOds("outline.ods", ods))).sheets
  deepStrictEqual([...sheet.rowDefs], [...rowDefs])
  deepStrictEqual(
    sheet.columns.slice(0, 3).map((c) => [c.outlineLevel, c.collapsed, c.hidden]),
    columns.map((c) => [c.outlineLevel, c.collapsed, c.hidden]),
  )
  deepStrictEqual([sheet.rowBreaks, sheet.colBreaks], [[0], [1]])
  console.log("  ok   Calc ODS outline groups and page breaks")
}

async function checkOdsSheetFormats() {
  const bold = { font: { bold: true } }
  const italic = { font: { italic: true } }
  const ods = await writeOds({
    sheets: [
      {
        name: "S",
        rows: [
          ["a", "b"],
          ["c", "d"],
        ],
        columns: [{}, { style: bold }],
        rowDefs: new Map([[1, { style: italic }]]),
        defaultRowHeight: 30,
        defaultColWidth: 20,
      },
    ],
  })
  const [sheet] = (await readOds(resaveOds("formats.ods", ods), { readStyles: true })).sheets
  deepStrictEqual([...sheet.rowDefs], [[1, { style: italic }]])
  deepStrictEqual(
    ["0,0", "0,1", "1,0", "1,1"].map((at) => sheet.cells.get(at)?.style?.font),
    [undefined, bold.font, italic.font, italic.font],
  )
  deepStrictEqual([sheet.defaultColWidth, Math.round(sheet.defaultRowHeight)], [20, 30])
  console.log("  ok   Calc ODS row and column formats and default sizes")
}

async function checkOdsTables() {
  const columns = [{ name: "Item" }, { name: "Qty" }]
  const tables = [{ name: "Sales", range: "A1:B3", columns, showAutoFilter: true }]
  const ods = await writeOds({
    sheets: [
      {
        name: "S",
        rows: [
          ["Item", "Qty"],
          ["a", 1],
          ["b", 2],
        ],
        tables,
      },
    ],
  })
  const [sheet] = (await readOds(resaveOds("tables.ods", ods))).sheets
  deepStrictEqual(sheet.tables, tables)
  deepStrictEqual(sheet.autoFilter, undefined)
  console.log("  ok   Calc ODS tables as database ranges")
}

async function checkOdsFormulas() {
  const cells = new Map()
  const rows = [
    [2, 3, 4],
    [5, 7, 11],
  ]
  for (const [i, [formula]] of FORMULAS.entries()) {
    rows.push([])
    cells.set(`${i + 2},4`, { formula })
  }
  const sheets = [
    { name: "S", rows, cells },
    { name: "Data", rows: [[100, 200]] },
    { name: "My Sheet", rows: [[13]] },
    { name: "O'Brien", rows: [[17]] },
  ]
  const namedRanges = [{ name: "total", range: "Data!$A$1" }]
  const ods = await writeOds({ sheets, namedRanges })

  const csv = convert("formulas.ods", ods, "csv").toString("utf8").split("\n")
  for (const [i, [formula, expected]] of FORMULAS.entries()) {
    const got = csv[i + 2].split(",").slice(4).join(",").replace(/^"|"$/g, "").replaceAll('""', '"')
    deepStrictEqual(got, expected, `Calc computes ${formula}`)
  }

  const formulasOf = async (bytes) => {
    const [sheet] = (await readOds(bytes)).sheets
    return FORMULAS.map((_, i) => sheet.cells?.get(`${i + 2},4`)?.formula)
  }
  const written = FORMULAS.map(([formula]) => formula.replace(/_xlfn\.|_xlpm\./g, ""))
  deepStrictEqual(await formulasOf(convert("formulas.ods", ods, "ods")), written)
}

async function checkOdsFilterAndPrint() {
  const expected = {
    autoFilter: {
      range: "A1:B4",
      columns: [
        { colIndex: 0, filters: ["a", "b"] },
        {
          colIndex: 1,
          custom: {
            and: true,
            conditions: [
              { operator: "greaterThan", value: "0" },
              { operator: "lessThan", value: "3" },
            ],
          },
        },
      ],
    },
    pageSetup: {
      paperSize: "a4",
      orientation: "landscape",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      margins: { top: 1, bottom: 1, left: 0.5, right: 0.5, header: 0.3, footer: 0.3 },
      printArea: "$A$1:$B$4",
      printTitlesRow: "$1:$1",
      printTitlesColumn: "$A:$A",
      horizontalCentered: true,
      showGridLines: true,
      showRowColHeaders: true,
      firstPageNumber: 3,
      pageOrder: "overThenDown",
    },
    headerFooter: {
      oddHeader: "&LLeft &A&CPage &P of &N&R&D &T",
      oddFooter: "&C&F && x",
      evenHeader: "&Ceven",
      firstHeader: "&Cfirst",
      differentOddEven: true,
      differentFirst: true,
    },
  }
  const blank = { range: "A1:A3", columns: [{ colIndex: 0, filters: ["a"], blank: true }] }
  const sheets = [
    {
      name: "My S",
      rows: [
        ["n", "v"],
        ["a", 1],
        ["b", 2],
        [null, 3],
      ],
      ...expected,
    },
    // Calc 25.8 drops a column of values and blanks when another column filters too.
    { name: "Blank", rows: [["n"], ["a"]], autoFilter: blank },
  ]
  const check = (label, bytes) => {
    return readOds(bytes).then(({ sheets: [sheet, other] }) => {
      deepStrictEqual(other.autoFilter, blank, label)
      deepStrictEqual(sheet.autoFilter, expected.autoFilter, label)
      deepStrictEqual(sheet.headerFooter, expected.headerFooter, label)
      const { margins, ...setup } = sheet.pageSetup
      const { margins: want, ...wantSetup } = expected.pageSetup
      deepStrictEqual(setup, wantSetup, label)
      for (const [side, value] of Object.entries(want)) {
        deepStrictEqual(
          Math.abs(margins[side] - value) < 0.002,
          true,
          `${label} ${side} ${margins[side]}`,
        )
      }
    })
  }
  await check("resaved", convert("print.ods", await writeOds({ sheets }), "ods"))
  await check("from XLSX", convert("print-x.xlsx", await writeXlsx({ sheets }), "ods"))
  const back = await readXlsx(convert("print-t.ods", await writeOds({ sheets }), "xlsx"))
  const [sheet] = back.sheets
  deepStrictEqual(sheet.autoFilter.range, "A1:B4")
  deepStrictEqual(sheet.pageSetup.printTitlesRow, "$1:$1")
  deepStrictEqual(sheet.pageSetup.paperSize, "a4")
  console.log("  ok   Calc ODS auto filter and page setup")
}

async function checkOdsImages() {
  const chunk = (type, data) => {
    const out = Buffer.alloc(12 + data.length)
    out.writeUInt32BE(data.length)
    out.write(type, 4)
    data.copy(out, 8)
    out.writeUInt32BE(crc32(out.subarray(4, 8 + data.length)), 8 + data.length)
    return out
  }
  // A 2x2 red RGB picture.
  const header = Buffer.from([0, 0, 0, 2, 0, 0, 0, 2, 8, 2, 0, 0, 0])
  const png = new Uint8Array(
    Buffer.concat([
      Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
      chunk("IHDR", header),
      chunk("IDAT", deflateSync(Buffer.from([0, 255, 0, 0, 255, 0, 0, 0, 255, 0, 0, 255, 0, 0]))),
      chunk("IEND", Buffer.alloc(0)),
    ]),
  )
  const images = [
    {
      data: png,
      type: "png",
      // Calc states a zero end offset as the far edge of the cell before.
      anchor: {
        from: { row: 1, col: 1, colOff: 5, rowOff: 3 },
        to: { row: 4, col: 3, colOff: 7, rowOff: 2 },
      },
      altText: "alt",
      title: "ti",
    },
    {
      data: png,
      type: "png",
      anchor: { from: { row: 6, col: 2, colOff: 5 } },
      width: 50,
      height: 40,
    },
  ]
  const sheets = [{ name: "My S", rows: [["a"], ["b"]], images }]
  // Calc stores lengths in hundredths of a millimetre.
  const near = (got, want, label) => {
    deepStrictEqual(Math.abs((got ?? 0) - (want ?? 0)) <= 1, true, `${label}: ${got} for ${want}`)
  }
  const check = (label, [sheet]) => {
    deepStrictEqual(sheet.images.length, 2, label)
    for (const [i, image] of sheet.images.entries()) {
      const want = images[i]
      deepStrictEqual(new Uint8Array(image.data), png, label)
      // Calc's XLSX export anchors every picture to two cells.
      for (const end of want.anchor.to || label !== "to XLSX" ? ["from", "to"] : ["from"]) {
        deepStrictEqual(Boolean(image.anchor[end]), Boolean(want.anchor[end]), `${label} ${end}`)
        for (const key of ["row", "col", "colOff", "rowOff"]) {
          near(image.anchor[end]?.[key], want.anchor[end]?.[key], `${label} ${i} ${end}.${key}`)
        }
      }
      deepStrictEqual(image.altText, want.altText, label)
      // Calc's XLSX export drops the title.
      if (label !== "to XLSX") deepStrictEqual(image.title, want.title, label)
    }
    near(sheet.images[1].width, 50, label)
    near(sheet.images[1].height, 40, label)
  }
  const written = await writeOds({ sheets })
  check("resaved", (await readOds(convert("images.ods", written, "ods"))).sheets)
  check("to XLSX", (await readXlsx(convert("images-t.ods", written, "xlsx"))).sheets)
  const xlsx = await writeXlsx({ sheets })
  check("from XLSX", (await readOds(convert("images-x.xlsx", xlsx, "ods"))).sheets)
  console.log("  ok   Calc ODS pictures and their anchors")
}

async function checkOdsConditionalAndProtection() {
  const style = {
    font: { bold: true, color: { rgb: "9C0006" } },
    fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFC7CE" } },
  }
  const conditionalRules = [
    { type: "cellIs", operator: "greaterThan", formula: "5", style, range: "A1:A9" },
    { type: "cellIs", operator: "between", formula: ["1", "$B$1"], style, range: "A1:A9" },
    { type: "expression", formula: "ISODD(B2)", style, range: "B2:B9" },
    { type: "containsText", text: 'a"b', style, range: "D1:D5" },
    { type: "notContainsText", text: "q", style, range: "D1:D5" },
    { type: "beginsWith", text: "q", style, range: "D1:D5" },
    { type: "endsWith", text: "q", style, range: "D1:D5" },
    { type: "duplicateValues", style, range: "F1:F9" },
    { type: "uniqueValues", style, range: "F1:F9" },
    { type: "aboveAverage", style, range: "H1:H9" },
    { type: "containsBlanks", style, range: "I1:I9" },
    {
      type: "colorScale",
      colorScale: {
        cfvo: [{ type: "min" }, { type: "percentile", value: "50" }, { type: "max" }],
        colors: ["FFF8696B", "FFFFEB84", "FF63BE7B"],
      },
      range: "K1:K9",
    },
    {
      type: "dataBar",
      dataBar: { cfvo: [{ type: "min" }, { type: "num", value: "10" }], color: "FF638EC6" },
      range: "L1:L9",
    },
    {
      type: "iconSet",
      iconSet: {
        iconSet: "3Arrows",
        cfvo: ["0", "33", "67"].map((value) => ({ type: "percent", value })),
      },
      range: "M1:M9",
    },
  ].map((rule, i) => ({ ...rule, priority: i + 1 }))
  const protection = { sheet: true, password: "secret", insertRows: true }
  const sheets = [{ name: "My & S", rows: [[1, 2]], conditionalRules, protection }]
  const core = (rule) => [
    rule.type,
    rule.range,
    rule.operator,
    rule.type === "cellIs" || rule.type === "expression" ? rule.formula : undefined,
    rule.text,
    rule.colorScale?.colors,
    rule.dataBar?.color,
    rule.iconSet?.iconSet,
    rule.style?.fill?.fgColor?.rgb,
  ]
  const check = (label, [sheet]) => {
    deepStrictEqual(sheet.conditionalRules.map(core), conditionalRules.map(core), label)
    deepStrictEqual(sheet.protection.sheet, true, label)
    deepStrictEqual(sheet.protection.insertRows, true, label)
  }
  const read = (bytes) => readOds(bytes, { readStyles: true })
  const written = await writeOds({ sheets })
  const resaved = (await read(convert("cf.ods", written, "ods"))).sheets
  check("resaved", resaved)
  // Calc keeps its own SHA-1 of the legacy hash, which stays a key.
  deepStrictEqual(resaved[0].protection.digest.algorithmName, "SHA-1(legacy-hash-excel)")
  const again = await writeOds({ sheets: resaved })
  deepStrictEqual(
    (await read(convert("cf-again.ods", again, "ods"))).sheets[0].protection.digest,
    resaved[0].protection.digest,
  )
  const exported = await readXlsx(convert("cf-t.ods", written, "xlsx"), { readStyles: true })
  deepStrictEqual(exported.sheets[0].protection.digest.hash.toUpperCase(), "DAA7")
  deepStrictEqual(exported.sheets[0].conditionalRules.length, conditionalRules.length)
  console.log("  ok   Calc ODS conditional formats and sheet protection")
}

async function checkOdsViewsAndContent() {
  const validations = [
    { type: "list", values: ["a", "b"], allowBlank: true, range: "A3:A10" },
    { type: "list", formula1: "$A$1:$B$1", range: "B3" },
    { type: "list", values: ['say "hi"', "b"], range: "B4" },
    {
      type: "whole",
      operator: "between",
      formula1: "1",
      formula2: "10",
      range: "C3:D4",
      showInputMessage: true,
      inputTitle: "Count",
      inputMessage: "One to ten",
      showErrorMessage: true,
      errorTitle: "No",
      errorMessage: "Out of range",
      errorStyle: "warning",
    },
    { type: "decimal", operator: "greaterThanOrEqual", formula1: "1.5", range: "E3" },
    { type: "date", operator: "lessThan", formula1: "47484", range: "F3" },
    { type: "textLength", operator: "notBetween", formula1: "2", formula2: "4", range: "G3" },
    { type: "custom", formula1: "AND(ISNUMBER(H3),H3>0)", range: "H3:H1048576" },
  ]
  // Excel serials 0.5, 1.5 and -0.25.
  const times = ["1899-12-31T12:00Z", "1900-01-01T12:00Z", "1899-12-30T18:00Z"].map(
    (text) => new Date(text),
  )
  const formats = ["hh:mm:ss", "[hh]:mm:ss", "[hh]:mm:ss"]
  const richText = [{ text: "plain " }, { text: "slanted", font: { italic: true } }]
  const sheets = [
    {
      name: "Data",
      rows: [times],
      cells: new Map([
        ...formats.map((numFmt, i) => [`0,${i}`, { style: { numFmt } }]),
        ["1,0", { richText }],
      ]),
      dataValidations: validations,
      view: { tabColor: { rgb: "FF8800" } },
    },
  ]

  const check = (label, book) => {
    const [data] = book.sheets
    deepStrictEqual(data.rows[0], times, label)
    deepStrictEqual(data.rows[1][0], "plain slanted", label)
    const runs = data.cells.get("1,0").richText
    deepStrictEqual(
      runs.map((run) => [run.text, run.font?.italic ?? false]),
      [
        ["plain ", false],
        ["slanted", true],
      ],
      label,
    )
    deepStrictEqual(data.view?.tabColor, { rgb: "FF8800" }, label)
    // Calc states the defaults that the model leaves out.
    const plain = (dv) => ({
      type: dv.type,
      operator: dv.operator,
      formula1: dv.formula1,
      formula2: dv.formula2,
      values: dv.values,
      range: dv.range,
      inputMessage: dv.inputMessage,
      errorMessage: dv.errorMessage,
      errorStyle: dv.errorStyle,
    })
    deepStrictEqual(data.dataValidations.map(plain), validations.map(plain), label)
  }

  const written = await writeOds({ sheets })
  check("resaved", await readOds(convert("views.ods", written, "ods"), { readStyles: true }))
  const xlsx = await writeXlsx({ sheets })
  check("from XLSX", await readOds(convert("views-x.xlsx", xlsx, "ods"), { readStyles: true }))

  const serials = await readXlsx(convert("views-t.ods", written, "xlsx"), {
    dates: "serial",
    readStyles: true,
  })
  deepStrictEqual(serials.sheets[0].rows[0], [0.5, 1.5, -0.25])
  console.log("  ok   Calc ODS times, rich text, tab colour and data validation")
}

try {
  const paths = []
  for (const [name, , write] of cases) {
    const path = join(work, name)
    writeFileSync(path, await write())
    paths.push(path)
  }

  // One process for every file: LibreOffice's start-up is most of the cost.
  // It exits non-zero when any file fails without saying which, so the
  // CSVs are the verdict; only a failure to start at all stops here.
  // A throwaway profile, so a desktop LibreOffice the developer has open
  // neither blocks the conversion nor gets its settings written over.
  const lo = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--convert-to",
      "csv",
      "--outdir",
      join(work, "csv"),
      ...paths,
    ],
    // LibreOffice writes numbers with the locale's decimal separator,
    // whatever the CSV filter options say: 1234.5 is "1234,5" under de_DE.
    { stdio: "inherit", env: { ...process.env, LANG: "en_US.UTF-8", LC_ALL: "en_US.UTF-8" } },
  )
  if (lo.error) throw lo.error

  for (const [name, rows] of cases) {
    const csv = join(work, "csv", name.replace(/\.\w+$/, ".csv"))
    if (!existsSync(csv)) {
      console.log(`  FAIL ${name}: LibreOffice could not load it`)
      failures++
      continue
    }
    const got = readFileSync(csv, "utf8").trimEnd().split(/\r?\n/)
    const want = rows.map((row) => row.map(String).join(","))
    const bad = want.findIndex((line, i) => got[i] !== line)
    if (bad !== -1 || got.length !== want.length) {
      const at = bad === -1 ? want.length : bad
      console.log(
        `  FAIL ${name}: row ${at + 1} is ${JSON.stringify(got[at])}, expected ${JSON.stringify(want[at])}`,
      )
      failures++
    } else {
      console.log(`  ok   ${name}`)
    }
  }

  // CSV formatting hides fractional seconds. Check the stored dates after
  // Calc has parsed and re-encoded them, including a zero-padded year.
  const dates = [[new Date("2026-01-03T11:22:33.123Z"), new Date("0099-02-14T01:02:03.456Z")]]
  const saved = resaveOds("dates.ods", await writeOds({ sheets: [{ name: "Dates", rows: dates }] }))
  deepStrictEqual((await readOds(saved)).sheets[0].rows, dates)
  deepStrictEqual(await Array.fromAsync(streamOdsRows(saved), (row) => row.values), dates)
  console.log("  ok   Calc ODS dates via readOds and streamOdsRows")

  await checkOdsLayoutAndStyles()
  await checkOdsViewsAndContent()
  await checkOdsFilterAndPrint()
  await checkOdsImages()
  await checkOdsConditionalAndProtection()
  await checkOdsOutlineAndBreaks()
  await checkOdsSheetFormats()
  await checkOdsTables()
  await checkOdsFormulas()
  await checkOdsFormulaEdit()
  await checkRelativeOdsNames()

  // Check the opposite direction with a producer independent of our writer.
  // Repeated text exercises shared string indices and escaped XML content.
  const expected = [
    ["Name", "Value"],
    ["İzmir & <A>", 12],
    ["İzmir & <A>", 13],
    ["東京", 14],
  ]
  const input = join(work, "calc.csv")
  writeFileSync(input, expected.map((row) => row.join(",")).join("\n"))
  const conversion = spawnSync(
    soffice,
    [
      `-env:UserInstallation=${pathToFileURL(join(work, "profile")).href}`,
      "--headless",
      "--norestore",
      "--infilter=Text - txt - csv (StarCalc):44,34,76,1",
      "--convert-to",
      "xlsx",
      "--outdir",
      work,
      input,
    ],
    { stdio: "inherit" },
  )
  if (conversion.error) throw conversion.error
  if (conversion.status !== 0) throw new Error("Calc could not create the XLSX fixture")
  const data = readFileSync(join(work, "calc.xlsx"))
  deepStrictEqual((await readXlsx(data)).sheets[0].rows, expected)
  deepStrictEqual(await Array.fromAsync(streamXlsxRows(data), (row) => row.values), expected)
  console.log("  ok   Calc XLSX via readXlsx and streamXlsxRows")
} finally {
  rmSync(work, { recursive: true, force: true })
}

if (failures > 0) {
  console.log(`\n${failures} file(s) failed`)
  throw new Error(`LibreOffice check failed: ${failures} file(s)`)
}
console.log("\nLibreOffice opened every file")
