#!/usr/bin/env node
// ── Does hucre write valid SpreadsheetML? ────────────────────────────
//
// The XLSX counterpart of `validate-odf.mjs`, and for the same reason:
// every XLSX test in this repository reads the file back with hucre, so
// none of them can tell a valid workbook from one that merely round
// trips. That gap is not theoretical — the ODF half of this pair found
// three defects on its first run, one of them a day old.
//
// This one found none. All three writers — `writeXlsx`,
// `writeXlsxStream`, `XlsxStreamWriter` — produce parts that validate
// against the ECMA-376 Transitional schema, including with tables,
// sparklines, comments, data validations, conditional formatting,
// auto-filters, freeze panes, page setup and named ranges. So do the
// charts and their drawings, in all seven types the writer supports.
// Worth recording as a checked fact rather than an assumption, and worth
// having the tool for the next feature.
//
// A chart is DrawingML, not SpreadsheetML — `sml.xsd` has never heard of
// `c:chartSpace` — so each part is checked against the schema that
// describes it rather than all of them against one. The theme is
// DrawingML too, and `docProps/app.xml` has its own shared schema.
//
// Two things to know before reading its output.
//
// **Transitional, not Strict.** Excel writes the Transitional namespace
// (`…/spreadsheetml/2006/main`) and so does hucre; the Strict schemas
// shipped with ECMA-376 Part 1 declare a different one, so validating
// against those reports only that it cannot find `worksheet`. The
// Transitional set is in Part 4.
//
// **Excel's own files do not validate.** They carry MCE extension
// attributes — `x14ac:dyDescent` on every row — which a plain XSD cannot
// know about. Six errors on `excel-styled.xlsx`, all of them that. So
// this is a check on hucre's output, not a general conformance oracle.
//
// Neither the schemas nor a JDK are vendored:
//
//   curl -sSLO https://www.ecma-international.org/wp-content/uploads/ECMA-376-4_5th_edition_december_2016.zip
//   unzip -o ECMA-376-4_5th_edition_december_2016.zip OfficeOpenXML-XMLSchema-Transitional.zip
//   unzip -o OfficeOpenXML-XMLSchema-Transitional.zip -d xsd-t
//
//   node scripts/validate-ooxml.mjs --schema xsd-t/sml.xsd [--opc opc/]
//
// `--schema` must point at `sml.xsd` inside the extracted directory: it
// imports its siblings by relative path.
//
// `--opc` is optional and covers the package itself — `[Content_Types].xml`,
// every `.rels`, and `docProps/core.xml`. Those schemas are in Part 2:
//
//   curl -sSLO https://ecma-international.org/wp-content/uploads/ECMA-376-2_5th_edition_december_2021.zip
//   unzip -o ECMA-376-2_5th_edition_december_2021.zip OpenPackagingConventions-XMLSchema.zip
//   unzip -o OpenPackagingConventions-XMLSchema.zip -d opc
//
// `opc-coreProperties.xsd` then needs one edit before it will load at
// all: it imports the Dublin Core schemas over plain HTTP, and
// dublincore.org answers with a 302 that Java does not follow — the
// parser reads the string "302 Found" as schema content and gives up.
// Fetch them and make the imports relative:
//
//   cd opc
//   for f in dc dcterms dcmitype; do
//     curl -sSLO "http://dublincore.org/schemas/xmls/qdc/2003/04/02/$f.xsd"
//   done
//   sed -i 's|http://dublincore.org/schemas/xmls/qdc/2003/04/02/||g' \
//     opc-coreProperties.xsd dc.xsd dcterms.xsd

import { execFileSync } from "node:child_process"
import { readFileSync, rmSync, mkdtempSync, mkdirSync, writeFileSync } from "node:fs"
import { tmpdir } from "node:os"
import { dirname, join } from "node:path"
import { fileURLToPath } from "node:url"

const args = new Map()
for (let i = 2; i < process.argv.length; i += 2) {
  args.set(process.argv[i].replace(/^--/, ""), process.argv[i + 1])
}
const schema = args.get("schema")
const opc = args.get("opc")
const dist = args.get("dist") ?? new URL("../dist/index.mjs", import.meta.url).href

if (!schema) {
  console.error("usage: node scripts/validate-ooxml.mjs --schema <xsd-t/sml.xsd>")
  console.error("       (see the header of this file for where to get it)")
  process.exit(1)
}

const hucre = await import(dist)

// ── Compile the validator ────────────────────────────────────────────

const work = mkdtempSync(join(tmpdir(), "hucre-ooxml-"))
process.once("exit", () => rmSync(work, { recursive: true, force: true }))
const checksByPart = []
const packages = []

const javaSrc = fileURLToPath(new URL("./xsd/XsdValidate.java", import.meta.url))
try {
  execFileSync("javac", ["-d", work, javaSrc], { stdio: "pipe" })
} catch (error) {
  console.error("could not compile the validator — is a JDK installed?")
  console.error(String(error.stderr ?? error))
  process.exit(1)
}

// ── The documents to check ───────────────────────────────────────────

const STYLE = {
  font: { bold: true, italic: true, size: 14, color: { rgb: "FF0000" } },
  fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFF00" } },
  alignment: { horizontal: "center", wrapText: true },
  border: { top: { style: "thin" }, bottom: { style: "double" } },
}

async function drain(stream) {
  const chunks = []
  const reader = stream.getReader()
  for (;;) {
    const { done, value } = await reader.read()
    if (done) break
    chunks.push(value)
  }
  const out = new Uint8Array(chunks.reduce((n, c) => n + c.length, 0))
  let at = 0
  for (const c of chunks) {
    out.set(c, at)
    at += c.length
  }
  return out
}

async function documents() {
  const out = []

  // Exercise edit preservation on third-party files as well as clean exports.
  // Both fixtures have text at A1, with styles or frozen pane selections.
  for (const name of ["excel-layout", "openpyxl-styled"]) {
    const source = readFileSync(new URL("../test/fixtures/" + name + ".xlsx", import.meta.url))
    const book = await hucre.openXlsx(source)
    book.sheets[0].rows[0][0] = "Edited " + name
    const saved = await hucre.saveXlsx(book)
    const reopened = await hucre.readXlsx(saved)
    if (reopened.sheets[0].rows[0][0] !== "Edited " + name)
      throw new Error("Missing edit in " + name)
    out.push(["saveXlsx (" + name + ")", saved])
  }

  const cells = new Map([
    ["0,0", { value: "Name", style: STYLE }],
    ["1,1", { value: 42, style: { numFmt: "#,##0.00" } }],
    ["2,0", { value: new Date(Date.UTC(2024, 2, 17)), style: { numFmt: "yyyy-mm-dd" } }],
    ["3,0", { value: 1, formula: "B2+1", formulaResult: 43 }],
    ["4,0", { value: "link", hyperlink: { target: "https://example.test", tooltip: "t" } }],
  ])

  out.push([
    "writeXlsx (styles, formats, formula, hyperlink, validation, rules, page setup)",
    await hucre.writeXlsx({
      sheets: [
        {
          name: "Data",
          rows: [
            ["Name", "Qty"],
            ["Widget", 42],
            [new Date(Date.UTC(2024, 2, 17)), null],
            [1, null],
            ["link", null],
          ],
          cells,
          columns: [{ width: 20 }, { width: 10 }],
          merges: ["A1:B1"],
          freezePane: { rows: 1 },
          autoFilter: { range: "A1:B1" },
          dataValidations: [{ type: "list", range: "B2:B5", formula1: '"x,y"' }],
          conditionalRules: [
            { type: "cellIs", range: "B2:B5", operator: "greaterThan", formula: "1", priority: 1 },
          ],
          pageSetup: { orientation: "landscape", paperSize: "a4" },
          protection: { sheet: true },
        },
      ],
      properties: { title: "T", creator: "C" },
      namedRanges: [{ name: "R", range: "Data!$A$1:$B$2" }],
    }),
  ])

  out.push([
    "writeXlsxStream (inline strings)",
    await drain(
      hucre.writeXlsxStream(
        [
          ["a", "b"],
          [1, 2],
        ],
        { name: "S" },
      ),
    ),
  ])

  const incremental = new hucre.XlsxStreamWriter({
    name: "S",
    columns: [{ header: "A", width: 12 }, { header: "B" }],
  })
  incremental.addRow(["x", { value: 1, style: { font: { bold: true }, numFmt: "0.00" } }])
  incremental.addRow([2, 3])
  out.push(["XlsxStreamWriter (buffered, styled)", await incremental.finish()])

  out.push([
    "writeXlsx (table, sparkline, comment, header/footer, row heights)",
    await hucre.writeXlsx({
      sheets: [
        {
          name: "S",
          rows: [
            ["c", "d"],
            [1, 2],
          ],
          cells: new Map([["0,0", { value: "c", comment: { text: "note", author: "me" } }]]),
          tables: [
            {
              name: "T1",
              displayName: "T1",
              range: "A1:B2",
              columns: [{ name: "c" }, { name: "d" }],
            },
          ],
          sparklines: [{ type: "line", location: "C1", dataRange: "A2:B2" }],
          rowDefs: new Map([[0, { height: 22 }]]),
          headerFooter: { oddHeader: "&Ctitle" },
        },
      ],
    }),
  ])

  // Charts are DrawingML rather than SpreadsheetML and are the most
  // structured thing hucre writes, so each supported type gets a
  // document. `radar`, `bubble` and `stock` are refused by the writer
  // with a typed error, which is its own correct answer.
  for (const type of ["bar", "column", "line", "pie", "doughnut", "area", "scatter"]) {
    out.push([
      `writeXlsx (${type} chart, axes, legend, data labels)`,
      await hucre.writeXlsx({
        sheets: [
          {
            name: "Data",
            rows: [
              ["M", "S"],
              ["a", 1],
              ["b", 2],
              ["c", 3],
            ],
            charts: [
              {
                type,
                title: type,
                anchor: { type: "twoCell", from: { row: 0, col: 4 }, to: { row: 12, col: 10 } },
                series: [{ name: "S", categories: "Data!$A$2:$A$4", values: "Data!$B$2:$B$4" }],
                legend: { position: "right" },
                dataLabels: { showValue: true },
                axes: { x: { title: "X", gridlines: true }, y: { title: "Y", min: 0, max: 10 } },
              },
            ],
          },
        ],
      }),
    ])
  }

  return out
}

// ── Validation ───────────────────────────────────────────────────────

/**
 * Each part in the package, paired with the schema that describes it.
 *
 * A chart is not SpreadsheetML: `xl/charts/chart1.xml` is DrawingML and
 * `sml.xsd` has never heard of it. Validating everything against one
 * schema would report the most complex thing hucre writes as an unknown
 * element and call it a day.
 */
function partsToCheck(pkg, schemaDir, label) {
  const all = execFileSync("unzip", ["-Z1", pkg], { encoding: "utf8" })
    .split("\n")
    .map((s) => s.trim())
    .filter(Boolean)

  const out = []
  for (const part of all) {
    if (/^xl\/(workbook|styles|sharedStrings)\.xml$/.test(part)) out.push([part, schema])
    else if (/^xl\/(worksheets|tables)\/[^/]+\.xml$/.test(part)) out.push([part, schema])
    else if (/^xl\/comments\d+\.xml$/.test(part)) out.push([part, schema])
    else if (/^xl\/charts\/chart\d+\.xml$/.test(part)) {
      out.push([part, join(schemaDir, "dml-chart.xsd")])
    } else if (/^xl\/drawings\/drawing\d+\.xml$/.test(part)) {
      out.push([part, join(schemaDir, "dml-spreadsheetDrawing.xsd")])
    } else if (part === "xl/theme/theme1.xml") {
      // The theme is DrawingML, like the charts.
      out.push([part, join(schemaDir, "dml-main.xsd")])
    } else if (part === "docProps/app.xml") {
      out.push([part, join(schemaDir, "shared-documentPropertiesExtended.xsd")])
    }
    // The package itself, when the Part 2 schemas were given. A
    // malformed `.rels` breaks the whole workbook rather than one sheet,
    // so it is worth the extra download.
    else if (opc && part === "[Content_Types].xml") {
      out.push([part, join(opc, "opc-contentTypes.xsd")])
    } else if (opc && /(^|\/)_rels\/[^/]*\.rels$/.test(part)) {
      out.push([part, join(opc, "opc-relationships.xsd")])
    } else if (opc && part === "docProps/core.xml") {
      out.push([part, join(opc, "opc-coreProperties.xsd")])
    } else checksByPart.push({ label, part, status: "skipped" })
    // Not checked, and why:
    //
    //   xl/drawings/vmlDrawing*.vml   `vml-main.xsd` does not load in
    //     `javax.xml.validation` at all — it throws before reading any
    //     document. VML is a legacy format with a famously loose schema,
    //     and this is not the place to fight it.
  }
  return out
}

let failures = 0

for (const [label, bytes] of await documents()) {
  console.log(`\n${label}  (${bytes.length} bytes)`)

  const pkg = join(work, `pkg-${failures}-${label.length}.xlsx`)
  writeFileSync(pkg, bytes)
  if (process.env.INVENTORY_DIR) {
    // XSD validation is per part. Check the links between parts separately.
    const checker = fileURLToPath(new URL("./check-package-links.mjs", import.meta.url))
    const result = JSON.parse(execFileSync("bun", [checker, pkg], { encoding: "utf8" }))
    packages.push({ label, ...result })
  }
  const extracted = join(work, `x-${label.length}`)
  mkdirSync(extracted, { recursive: true })
  execFileSync("unzip", ["-o", "-q", pkg, "-d", extracted])

  for (const [part, partSchema] of partsToCheck(pkg, dirname(schema), label)) {
    const file = join(extracted, part)
    let output
    let valid = false
    try {
      output = execFileSync("java", ["-cp", work, "XsdValidate", partSchema, file], {
        encoding: "utf8",
        stdio: "pipe",
      })
      valid = output.trim() === "VALID"
    } catch (error) {
      output = `${error.stdout ?? ""}${error.stderr ?? ""}` || String(error)
    }

    checksByPart.push({ label, part, status: valid ? "valid" : "invalid" })
    if (valid) {
      console.log(`  ${part.padEnd(30)} valid`)
    } else {
      failures++
      console.log(`  ${part.padEnd(30)} INVALID`)
      for (const line of output.trim().split("\n").slice(0, 4)) console.log(`    ${line}`)
    }
  }
}

if (!checksByPart.length) throw new Error("No package parts checked")
if (process.env.INVENTORY_DIR) {
  writeFileSync(
    join(process.env.INVENTORY_DIR, "xlsx-links.json"),
    JSON.stringify(packages, null, 2) + "\n",
  )
  writeFileSync(
    join(process.env.INVENTORY_DIR, "xlsx-parts.json"),
    JSON.stringify(checksByPart, null, 2) + "\n",
  )
}
console.log(failures === 0 ? "\nAll checked parts valid." : `\n${failures} invalid part(s).`)
process.exit(failures === 0 ? 0 : 1)
