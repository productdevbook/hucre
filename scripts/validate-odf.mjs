#!/usr/bin/env node
// ── Does hucre write valid ODF? ──────────────────────────────────────
//
// Every ODS test in this repository reads the file back with hucre, so
// they answer "does hucre agree with itself". They cannot answer "is this
// a valid OpenDocument", and LibreOffice — lenient by design — cannot
// either: it opened both of the defects this script found on its first
// run.
//
//   * `<style:style style:family="table-cell">` has an *ordered* content
//     model. hucre wrote `style:text-properties` before
//     `style:table-cell-properties`, so every cell with both a font and a
//     fill produced a document the schema rejects.
//   * `<office:settings/>` was written empty. The element is optional and,
//     when present, requires one or more `config:config-item-set`.
//
// And one the schema caught the day after it was introduced:
// `number:min-decimal-places` is an ODF 1.3 attribute, and hucre declared
// `office:version="1.2"`.
//
// What this is: the published RELAX NG grammar, run over documents hucre
// wrote, by `jing` — the reference validator. Neither the schemas nor the
// validator are vendored; they are large and none of them is hucre's to
// redistribute.
//
//   curl -sSLO https://docs.oasis-open.org/office/OpenDocument/v1.3/os/schemas/OpenDocument-v1.3-schema.rng
//   curl -sSLO https://docs.oasis-open.org/office/OpenDocument/v1.3/os/schemas/OpenDocument-v1.3-manifest-schema.rng
//   curl -sSLO https://repo1.maven.org/maven2/org/relaxng/jing/20220510/jing-20220510.jar
//
//   node scripts/validate-odf.mjs \
//     --schema OpenDocument-v1.3-schema.rng \
//     --manifest-schema OpenDocument-v1.3-manifest-schema.rng \
//     --jing jing-20220510.jar
//
// `-i` is passed to jing throughout: the OASIS grammar does not compile
// under its ID/IDREF checking, which is a property of the schema rather
// than of any document.

import { rmSync, mkdtempSync, writeFileSync, mkdirSync } from "node:fs"
import { execFileSync } from "node:child_process"
import { tmpdir } from "node:os"
import { join, dirname, resolve } from "node:path"
import { pathToFileURL } from "node:url"

const args = new Map()
for (let i = 2; i < process.argv.length; i += 2) {
  args.set(process.argv[i].replace(/^--/, ""), process.argv[i + 1])
}
const schema = args.get("schema")
const manifestSchema = args.get("manifest-schema")
const jing = args.get("jing")
// A URL rather than the path as typed: `extract` resolves the ZIP reader
// relative to it, so `--dist` points at one bundle instead of the bundle
// for the library and whatever happens to sit in ../dist for the reader.
const distArg = args.get("dist")
const dist = distArg
  ? pathToFileURL(resolve(distArg)).href
  : new URL("../dist/index.mjs", import.meta.url).href

if (!schema || !jing) {
  console.error("usage: node scripts/validate-odf.mjs --schema <odf.rng> --jing <jing.jar>")
  console.error("       [--manifest-schema <manifest.rng>]  (see the header for where to get them)")
  process.exit(1)
}

const hucre = await import(dist)

// ── The documents to check ───────────────────────────────────────────
//
// Chosen to reach the parts of the writer that produce structure rather
// than values: a style with several facets at once (which is what found
// the child-order bug), every kind of number format, and each of the
// three writers, because they build the document differently.

const STYLE = {
  font: {
    name: "Courier New",
    bold: true,
    italic: true,
    size: 14,
    underline: "double",
    strikethrough: true,
    color: { rgb: "FF0000" },
  },
  fill: { type: "pattern", pattern: "solid", fgColor: { rgb: "FFFF00" } },
  border: {
    top: { style: "double" },
    right: { style: "dashDot" },
    diagonal: { style: "thin" },
    diagonalUp: true,
    diagonalDown: true,
  },
  alignment: { horizontal: "fill", vertical: "center", wrapText: true },
}

const NUMBER_FORMATS = [
  "0.00",
  "#.##",
  "#,##0.00",
  "0%",
  "0.0#%",
  '"$"#,##0.00',
  "yyyy-mm-dd",
  "hh:mm:ss",
  "0.00E+00",
  "##0.0E+0",
  "@",
]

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

  const cells = new Map([["0,0", { value: "Name", style: STYLE }]])
  NUMBER_FORMATS.forEach((numFmt, i) => {
    cells.set(`${i + 1},0`, { value: 1234.5, style: { numFmt } })
  })
  cells.set(`${NUMBER_FORMATS.length + 1},0`, { value: 1, formula: "A2+1" })
  const facets = [
    { alignment: { indent: 2, textRotation: 135, shrinkToFit: true, readingOrder: "rtl" } },
    { alignment: { textRotation: 255 }, font: { vertAlign: "superscript" } },
    { protection: { locked: false } },
    { protection: { locked: false, hidden: true } },
    { protection: { hidden: true } },
  ]
  facets.forEach((style, i) => cells.set(`${i},1`, { value: i, style }))
  cells.set(`${NUMBER_FORMATS.length + 2},0`, {
    value: "link",
    hyperlink: { target: "https://example.test", tooltip: "t" },
  })

  const rows = [
    ["Name", "Qty"],
    ...NUMBER_FORMATS.map(() => [1234.5, null]),
    [1, null],
    ["link", null],
  ]

  out.push([
    "writeOds (styles, formats, formula, hyperlink, merge)",
    await hucre.writeOds({
      sheets: [
        {
          name: "Data",
          rows,
          cells,
          columns: [
            { width: 20 },
            { width: 10, hidden: true, outlineLevel: 1 },
            { collapsed: true },
          ],
          freezePane: { rows: 1, columns: 1 },
          view: {
            tabColor: { rgb: "FF8800" },
            zoomScale: 120,
            showGridLines: false,
            rightToLeft: true,
          },
          protection: { sheet: true, password: "secret", insertRows: true },
          rowBreaks: [2],
          tables: [{ name: "T", range: "A1:B3", columns: [{ name: "Name" }, { name: "Qty" }] }],
          defaultRowHeight: 18,
          defaultColWidth: 12,
          colBreaks: [1],
          conditionalRules: [
            {
              type: "cellIs",
              operator: "greaterThan",
              formula: "1",
              style: STYLE,
              range: "A1:A3 C1:C3",
              priority: 1,
            },
            {
              type: "iconSet",
              iconSet: { iconSet: "3Arrows", cfvo: [{ type: "percent", value: "0" }] },
              range: "B1:B3",
              priority: 2,
            },
          ],
          images: [
            {
              data: new Uint8Array([137, 80, 78, 71]),
              type: "png",
              anchor: { from: { row: 1, col: 1, colOff: 3 }, to: { row: 4, col: 3 } },
              title: "t",
              altText: "d",
            },
            {
              data: new Uint8Array([137, 80, 78, 71]),
              type: "png",
              anchor: { from: { row: 0, col: 30 } },
            },
          ],
          autoFilter: {
            range: "A1:C3",
            columns: [
              { colIndex: 0, filters: ["a"], blank: true },
              {
                colIndex: 1,
                custom: { and: true, conditions: [{ operator: "greaterThan", value: "0" }] },
              },
              { colIndex: 2, top10: { val: 3 } },
            ],
          },
          pageSetup: {
            paperSize: "a4",
            orientation: "landscape",
            fitToWidth: 1,
            printArea: "A1:B2,D1:E2",
            printTitlesRow: "$1:$2",
            printTitlesColumn: "$A:$A",
            horizontalCentered: true,
            showGridLines: true,
            firstPageNumber: 2,
            pageOrder: "overThenDown",
          },
          headerFooter: {
            oddHeader: "&L&A  &F&C&P/&N&R&D &T",
            oddFooter: "&Ca\tb\nc &Z",
            evenFooter: "&Ceven",
            firstHeader: "&Cfirst",
            differentOddEven: true,
            differentFirst: true,
          },
          dataValidations: [
            {
              type: "list",
              values: ["a", "b"],
              range: "D1:D20",
              showInputMessage: true,
              inputTitle: "Pick",
              inputMessage: "one\ntwo",
              showErrorMessage: true,
              errorMessage: "no",
              errorStyle: "warning",
            },
            { type: "custom", formula1: "ISNUMBER(E1)", allowBlank: true, range: "E1:E1048576" },
            { type: "none", range: "XFD1048576" },
          ],
          rowDefs: new Map([
            [0, { height: 30 }],
            [1, { hidden: true, outlineLevel: 1 }],
            [2, { outlineLevel: 2, style: STYLE }],
            [3, { outlineLevel: 1, collapsed: true }],
            [100, { height: 30, hidden: true }],
          ]),
          merges: ["A1:B1"],
        },
        {
          name: "Second Sheet",
          splitPane: { xSplit: 1500 },
          dataValidations: [{ type: "whole", operator: "greaterThan", formula1: "1", range: "A1" }],
          hidden: true,
          rows: [
            [17, 7],
            [10, 0, 100],
            [0, 200],
          ],
          cells: new Map([["0,0", { formula: "NextValue+LocalValue", value: 17 }]]),
        },
      ],
      properties: { title: "T", creator: "C", description: "D" },
      // Exercise both the spreadsheet epilogue and each table's local
      // names, including a quoted address and a repeated local name.
      namedRanges: [
        { name: "Region", range: "Data!$A$1:$B$2" },
        { name: "Quoted", range: "'Second Sheet'!$A$1:$A$1" },
        { name: "LocalValue", range: "Data!$A$2", scope: "Data" },
        // From A1 these B2-relative names refer to B1 and A2.
        { name: "NextValue", range: "'Second Sheet'!C2", baseCell: "'Second Sheet'!$B$2" },
        { name: "LocalValue", range: "B3", baseCell: "'Second Sheet'!$B$2", scope: "Second Sheet" },
      ],
    }),
  ])

  out.push([
    "writeOdsStream (values only)",
    await drain(hucre.writeOdsStream(rows, { name: "Stream", columns: [{ width: 12 }] })),
  ])

  const incremental = new hucre.OdsStreamWriter({
    name: "Incremental",
    columns: [{ header: "A", width: 15 }, { header: "B" }],
  })
  incremental.addRow(["x", { value: 1, style: STYLE }])
  incremental.addRow([{ value: 2, style: { numFmt: "#,##0.00" } }, null])
  out.push(["OdsStreamWriter (buffered, styled)", await incremental.finish()])

  return out
}

// ── Validation ───────────────────────────────────────────────────────

const PARTS = ["content.xml", "styles.xml", "meta.xml", "settings.xml"]

/** Pull one entry out of an ODS with hucre's own ZIP reader. */
async function extract(bytes, path) {
  const { ZipReader } = await import(new URL("zip/reader.mjs", dist).href).catch(() => ({}))
  if (ZipReader) return new TextDecoder().decode(await new ZipReader(bytes).extract(path))
  // The bundle does not export it; read the workbook back through the
  // public API is not enough, so fall back to `unzip -p`.
  const file = join(work, "doc.ods")
  writeFileSync(file, bytes)
  return execFileSync("unzip", ["-p", file, path], {
    encoding: "utf8",
    maxBuffer: 64 * 1024 * 1024,
  })
}

// An extended conforming document may hold foreign elements and attributes,
// which the schema does not name (ODF 1.3 part 1, 2.2.2).
function withoutExtensions(xml) {
  return xml
    .replace(/<calcext:conditional-formats>[^]*?<\/calcext:conditional-formats>/g, "")
    .replace(/<loext:table-protection[^>]*\/>/g, "")
    .replace(/ loext:[a-z0-9-]+="[^"]*"/g, "")
}

function validate(file, rng) {
  try {
    execFileSync("java", ["-jar", jing, "-i", rng, file], { encoding: "utf8", stdio: "pipe" })
    return null
  } catch (error) {
    return `${error.stdout ?? ""}${error.stderr ?? ""}`.trim() || String(error)
  }
}

const work = mkdtempSync(join(tmpdir(), "hucre-odf-val-"))
process.once("exit", () => rmSync(work, { recursive: true, force: true }))
const checksByPart = []

let failures = 0
let skipped = 0

for (const [label, bytes] of await documents()) {
  console.log(`\n${label}  (${bytes.length} bytes)`)

  const checks = PARTS.map((p) => [p, schema])
  if (manifestSchema) {
    checks.push(["META-INF/manifest.xml", manifestSchema])
  } else {
    // A check that did not run is not a check that passed. Saying so is
    // the difference between "valid" and "nobody looked" (#566).
    checksByPart.push({ label, part: "META-INF/manifest.xml", status: "skipped" })
    skipped++
    console.log(`  ${"META-INF/manifest.xml".padEnd(24)} SKIPPED (no manifest schema supplied)`)
  }

  for (const [part, rng] of checks) {
    let xml
    try {
      xml = await extract(bytes, part)
    } catch {
      // Every part in PARTS is written by all three ODS writers, so one
      // that will not come out of the package is a defect rather than an
      // absence — and a package that cannot be opened at all lands every
      // part here. Counting these as checks that passed is what let the
      // script print "All parts valid." for a document it never read
      // (#566).
      checksByPart.push({ label, part, status: "unreadable" })
      failures++
      console.log(`  ${part.padEnd(24)} MISSING/UNREADABLE`)
      continue
    }

    const file = join(work, part.replace(/\//g, "_"))
    mkdirSync(dirname(file), { recursive: true })
    writeFileSync(file, withoutExtensions(xml))

    const errors = validate(file, rng)
    checksByPart.push({ label, part, status: errors ? "invalid" : "valid" })
    if (errors) {
      failures++
      console.log(`  ${part.padEnd(24)} INVALID`)
      for (const line of errors.split("\n").slice(0, 4)) console.log(`    ${line}`)
    } else {
      console.log(`  ${part.padEnd(24)} valid`)
    }
  }
}

if (!checksByPart.length) throw new Error("No package parts checked")
if (process.env.INVENTORY_DIR)
  writeFileSync(
    join(process.env.INVENTORY_DIR, "ods-parts.json"),
    JSON.stringify(checksByPart, null, 2) + "\n",
  )
console.log(
  failures > 0
    ? `\n${failures} invalid or unreadable part(s).`
    : skipped > 0
      ? `\nAll checked parts valid; ${skipped} manifest check(s) skipped (no manifest schema supplied).`
      : "\nAll parts valid.",
)
process.exit(failures === 0 ? 0 : 1)
