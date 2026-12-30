// Page setup, headers and footers: ODF keeps them on a master page and its
// page layout in styles.xml, and a table names the master page in its style.

import type { HeaderFooter, PageMargins, PageSetup, PaperSize, Sheet, WriteSheet } from "../_types"
import { colToLetter } from "../_cell-address"
import { MAX_COL_INDEX } from "../limits"
import { xmlElement, xmlSelfClose } from "../xml/writer"
import type { XmlElement } from "../xml/parser"
import { addressList, splitAddress } from "./address"
import { clampRepeat } from "./cell-decoder"
import { odsEscape } from "./style-writer"

/** Width and height in millimetres, portrait, and the OOXML code. */
const PAPERS: Record<string, [number, number, number]> = {
  letter: [215.9, 279.4, 1],
  tabloid: [279.4, 431.8, 3],
  legal: [215.9, 355.6, 5],
  statement: [139.7, 215.9, 6],
  executive: [184.15, 266.7, 7],
  a3: [297, 420, 8],
  a4: [210, 297, 9],
  a5: [148, 210, 11],
  b4: [250, 353, 12],
  b5: [176, 250, 13],
  folio: [215.9, 330.2, 14],
  quarto: [215, 275, 15],
  envelopeDL: [110, 220, 27],
  envelopeC5: [162, 229, 28],
  a6: [105, 148, 70],
}

const FIELDS: Record<string, string> = {
  "page-number": "P",
  "page-count": "N",
  date: "D",
  time: "T",
  "file-name": "F",
  "sheet-name": "A",
}

const SLOTS = [
  ["header", "oddHeader"],
  ["header-left", "evenHeader"],
  ["header-first", "firstHeader"],
  ["footer", "oddFooter"],
  ["footer-left", "evenFooter"],
  ["footer-first", "firstFooter"],
] as const

const REGIONS = [
  ["region-left", "L"],
  ["region-center", "C"],
  ["region-right", "R"],
] as const

// ── Excel → ODF ─────────────────────────────────────────────────────

export const hasPrintSettings = (sheet: WriteSheet): boolean =>
  Boolean(sheet.pageSetup || sheet.headerFooter)

export const masterPageName = (sheet: WriteSheet, index: number): string | undefined =>
  hasPrintSettings(sheet) ? `mp${index + 1}` : undefined

/** 0-based rows or columns of `$1:$3` or `$A:$B`. */
export function titleSpan(titles: string | undefined): [number, number] | undefined {
  const match = /^\$?(\d+|[A-Z]{1,3}):\$?(\d+|[A-Z]{1,3})$/.exec(titles?.trim() ?? "")
  if (!match) return undefined
  const [a, b] = match.slice(1).map((ref) => {
    if (ref < "A") return Number(ref) - 1
    let col = 0
    for (let i = 0; i < ref.length; i++) col = col * 26 + ref.charCodeAt(i) - 64
    return col - 1
  }) as [number, number]
  return a >= 0 && b >= a ? [a, b] : undefined
}

/** The page layouts and master pages of styles.xml. */
export function printStyles(sheets: WriteSheet[]): { layouts: string[]; masters: string[] } {
  const layouts: string[] = []
  const masters: string[] = []
  sheets.forEach((sheet, index) => {
    const name = masterPageName(sheet, index)
    if (!name) return
    const layout = `pm${index + 1}`
    layouts.push(pageLayout(layout, sheet))
    masters.push(masterPage(name, layout, sheet.headerFooter))
  })
  return { layouts, masters }
}

function displayed(hf: HeaderFooter | undefined, kind: "Header" | "Footer"): boolean {
  return Boolean(
    hf &&
    (hf[`odd${kind}`] ||
      (hf.differentOddEven && hf[`even${kind}`]) ||
      (hf.differentFirst && hf[`first${kind}`])),
  )
}

function pageLayout(name: string, sheet: WriteSheet): string {
  const setup: PageSetup = sheet.pageSetup ?? {}
  const landscape = setup.orientation === "landscape"
  const paper =
    typeof setup.paperSize === "number"
      ? Object.values(PAPERS).find(([, , code]) => code === setup.paperSize)
      : PAPERS[setup.paperSize ?? ""]
  let size: string[] | undefined
  if (setup.paperWidth && setup.paperHeight) {
    size = [setup.paperWidth, setup.paperHeight].map((v) => v.replace(/pi$/, "pc"))
  } else if (paper || (landscape && setup.paperSize === undefined)) {
    // Letter is the size OOXML assumes, and turning a page needs one.
    size = (paper ?? PAPERS["letter"]!).slice(0, 2).map((mm) => `${mm}mm`)
  }
  if (size && landscape) size.reverse()

  const margins: Required<PageMargins> = {
    top: 0.75,
    bottom: 0.75,
    left: 0.7,
    right: 0.7,
    header: 0.3,
    footer: 0.3,
    ...setup.margins,
  }
  const attrs: Record<string, string> = {
    "fo:margin-left": `${margins.left}in`,
    "fo:margin-right": `${margins.right}in`,
  }
  if (size) [attrs["fo:page-width"], attrs["fo:page-height"]] = size as [string, string]
  if (setup.orientation) attrs["style:print-orientation"] = setup.orientation

  // ODF measures the margin to the header and gives the header a height.
  const bands = (["Header", "Footer"] as const).map((kind) => {
    const side = kind === "Header" ? "top" : "bottom"
    const own = margins[kind === "Header" ? "header" : "footer"]
    const present = displayed(sheet.headerFooter, kind)
    attrs[`fo:margin-${side}`] = `${present ? own : margins[side]}in`
    return xmlElement(
      `style:${kind.toLowerCase()}-style`,
      undefined,
      present
        ? [
            xmlSelfClose("style:header-footer-properties", {
              "fo:min-height": `${Math.max(0, +(margins[side] - own).toFixed(4))}in`,
            }),
          ]
        : "",
    )
  })

  if (setup.fitToPage ?? (setup.fitToWidth !== undefined || setup.fitToHeight !== undefined)) {
    attrs["style:scale-to-X"] = String(setup.fitToWidth ?? 1)
    attrs["style:scale-to-Y"] = String(setup.fitToHeight ?? 1)
  } else if (setup.scale !== undefined) attrs["style:scale-to"] = `${setup.scale}%`
  if (setup.pageOrder) {
    attrs["style:print-page-order"] = setup.pageOrder === "overThenDown" ? "ltr" : "ttb"
  }
  if (setup.firstPageNumber !== undefined) {
    attrs["style:first-page-number"] = String(setup.firstPageNumber)
  }
  const centering = [
    setup.horizontalCentered && "horizontal",
    setup.verticalCentered && "vertical",
  ].filter(Boolean)
  if (centering.length) {
    attrs["style:table-centering"] = centering.length > 1 ? "both" : String(centering[0])
  }
  if (setup.showGridLines || setup.showRowColHeaders) {
    attrs["style:print"] = [
      "charts drawings objects zero-values",
      setup.showGridLines && "grid",
      setup.showRowColHeaders && "headers",
    ]
      .filter(Boolean)
      .join(" ")
  }

  return xmlElement("style:page-layout", { "style:name": name }, [
    xmlSelfClose("style:page-layout-properties", attrs),
    ...bands,
  ])
}

function masterPage(name: string, layout: string, hf: HeaderFooter = {}): string {
  const children = SLOTS.map(([tag, field]) => {
    const variant = tag.endsWith("-left")
      ? hf.differentOddEven
      : tag.endsWith("-first")
        ? hf.differentFirst
        : true
    const kind = tag.startsWith("header") ? "Header" : "Footer"
    // An absent element would let the application put its own text there.
    return variant && displayed(hf, kind)
      ? xmlElement(`style:${tag}`, undefined, regions(hf[field] ?? ""))
      : xmlSelfClose(`style:${tag}`, { "style:display": "false" })
  })
  return xmlElement(
    "style:master-page",
    { "style:name": name, "style:page-layout-name": layout },
    children,
  )
}

/** `&Lleft&CPage &P` as the three regions. Font and style codes are dropped. */
function regions(code: string): string | string[] {
  const parts = { L: "", C: "", R: "" }
  let side: keyof typeof parts = "C"
  let literal = ""
  const flush = () => {
    parts[side] += plainText(literal)
    literal = ""
  }
  const tokens = /&("[^"]*"|K.{6}|\d+|[\s\S])|[^&]+/g
  for (const [token, escape] of code.matchAll(tokens)) {
    if (escape === undefined) literal += token
    else if (escape === "&") literal += "&"
    else if (escape === "L" || escape === "C" || escape === "R") {
      flush()
      side = escape
    } else {
      const field = Object.keys(FIELDS).find((key) => FIELDS[key] === escape)
      if (field || escape === "Z") {
        flush()
        const attrs =
          escape === "F"
            ? { "text:display": "name-and-extension" }
            : escape === "Z"
              ? { "text:display": "path" }
              : undefined
        parts[side] += xmlSelfClose(`text:${field ?? "file-name"}`, attrs)
      }
    }
  }
  flush()
  return REGIONS.filter(([, key]) => parts[key]).map(([tag, key]) =>
    xmlElement(
      `style:${tag}`,
      undefined,
      xmlElement("text:p", undefined, parts[key].replaceAll("\n", "</text:p><text:p>")),
    ),
  )
}

/** Text as ODF keeps it, where a run of spaces would otherwise collapse. */
function plainText(text: string): string {
  return odsEscape(text)
    .replaceAll("\t", "<text:tab/>")
    .replace(/ {2,}|^ | $/g, (run) => `<text:s text:c="${run.length}"/>`)
}

// ── ODF → Excel ─────────────────────────────────────────────────────

const child = (el: XmlElement | undefined, local: string): XmlElement | undefined =>
  el?.children.find((c): c is XmlElement => typeof c !== "string" && c.local === local)

const elements = (el: XmlElement | undefined): XmlElement[] =>
  el ? el.children.filter((c): c is XmlElement => typeof c !== "string") : []

/** The master page each table style names. */
export function masterPagesOfTables(content: XmlElement): Map<string, string> {
  const out = new Map<string, string>()
  for (const style of elements(child(content, "automatic-styles"))) {
    const master = style.attrs["style:master-page-name"]
    if (master && style.attrs["style:family"] === "table") {
      out.set(style.attrs["style:name"]!, master)
    }
  }
  return out
}

/** Fill in `pageSetup` and `headerFooter` of the sheets read from `tables`. */
export function readPrintSettings(
  content: XmlElement,
  styles: XmlElement | undefined,
  sheets: Sheet[],
): void {
  const tables = new Map<string | undefined, XmlElement>()
  for (const table of elements(child(child(content, "body"), "spreadsheet"))) {
    if (table.local === "table") tables.set(table.attrs["table:name"], table)
  }
  const masterOf = masterPagesOfTables(content)
  const byName = (parent: string, local: string) => {
    const out = new Map<string | undefined, XmlElement>()
    for (const el of elements(child(styles, parent))) {
      if (el.local === local) out.set(el.attrs["style:name"], el)
    }
    return out
  }
  const masters = byName("master-styles", "master-page")
  const layouts = byName("automatic-styles", "page-layout")

  for (const sheet of sheets) {
    const table = tables.get(sheet.name)
    if (!table) continue
    const setup: PageSetup = { ...sheet.pageSetup }

    const areas = addressList(table.attrs["table:print-ranges"] ?? "").map((address) =>
      splitAddress(address)
        .cells.map((ref) => ref.replace(/^\$?([A-Z]+)\$?(\d+)$/, "$$$1$$$2"))
        .join(":"),
    )
    if (areas.length) setup.printArea = areas.join(",")
    const columns = headerColumns(table)
    if (columns) setup.printTitlesColumn = columns

    const master = masters.get(masterOf.get(table.attrs["table:style-name"]!))
    if (master) {
      const texts = readHeaderFooter(master)
      if (texts) sheet.headerFooter = texts
      const layout = layouts.get(master.attrs["style:page-layout-name"])
      if (layout) readPageLayout(layout, texts, setup)
    }
    if (Object.keys(setup).length) sheet.pageSetup = setup
  }
}

function headerColumns(table: XmlElement): string | undefined {
  let at = 0
  let first: number | undefined
  let last = 0
  // Outline groups nest as deeply as the file cares to, so no recursion.
  const stack: Array<[XmlElement, boolean]> = [[table, false]]
  while (stack.length) {
    const [el, header] = stack.pop()!
    if (el.local === "table-column") {
      const next = at + clampRepeat(el.attrs["table:number-columns-repeated"])
      if (header && at <= MAX_COL_INDEX) {
        first ??= at
        last = Math.min(next - 1, MAX_COL_INDEX)
      }
      at = next
    } else if (el === table || /^table-(header-)?column/.test(el.local)) {
      const inside = header || el.local === "table-header-columns"
      for (const c of elements(el).reverse()) stack.push([c, inside])
    }
  }
  return first === undefined ? undefined : `$${colToLetter(first)}:$${colToLetter(last)}`
}

function readHeaderFooter(master: XmlElement): HeaderFooter | undefined {
  const out: HeaderFooter = {}
  let found = false
  for (const [tag, field] of SLOTS) {
    const el = child(master, tag)
    if (!el || el.attrs["style:display"] === "false") continue
    if (tag.endsWith("-left")) out.differentOddEven = true
    if (tag.endsWith("-first")) out.differentFirst = true
    let code = ""
    for (const [region, key] of REGIONS) {
      const text = paragraphs(child(el, region))
      if (text) code += `&${key}${text}`
    }
    const direct = paragraphs(el)
    if (direct) code += `&C${direct}`
    if (code) {
      out[field] = code
      found = true
    }
  }
  return found ? out : undefined
}

function paragraphs(el: XmlElement | undefined): string {
  return elements(el)
    .filter((c) => c.local === "p")
    .map(headerCode)
    .join("\n")
}

function headerCode(paragraph: XmlElement): string {
  let out = ""
  const stack: Array<XmlElement | string> = [paragraph]
  while (stack.length) {
    const c = stack.pop()!
    if (typeof c === "string") out += c.replaceAll("&", "&&")
    else if (c === paragraph || c.local === "span" || c.local === "a") {
      for (let i = c.children.length - 1; i >= 0; i--) stack.push(c.children[i]!)
    } else if (c.local === "s") out += " ".repeat(clampRepeat(c.attrs["text:c"]))
    else if (c.local === "tab") out += "\t"
    else if (c.local === "file-name" && c.attrs["text:display"] === "path") out += "&Z"
    else if (Object.hasOwn(FIELDS, c.local)) out += `&${FIELDS[c.local]}`
  }
  return out
}

const UNITS: Record<string, number> = { in: 1, cm: 2.54, mm: 25.4, pt: 72, pc: 6 }

function inches(length: string | undefined): number | undefined {
  const value = parseFloat(length ?? "")
  const unit = UNITS[length?.slice(-2) ?? ""]
  return unit && value >= 0 ? value / unit : undefined
}

function paperName(width: number, height: number): PaperSize | undefined {
  const near = (inch: number, mm: number) => Math.abs(inch * 25.4 - mm) < 0.5
  const match = Object.entries(PAPERS).find(([, [w, h]]) => near(width, w) && near(height, h))
  return match?.[0] as PaperSize | undefined
}

function readPageLayout(
  layout: XmlElement,
  texts: HeaderFooter | undefined,
  setup: PageSetup,
): void {
  const attrs = child(layout, "page-layout-properties")?.attrs ?? {}
  const width = inches(attrs["fo:page-width"])
  const height = inches(attrs["fo:page-height"])
  const orientation = attrs["style:print-orientation"]
  if (orientation === "portrait" || orientation === "landscape") setup.orientation = orientation
  if (width && height) {
    const turned = setup.orientation === "landscape" && width > height
    const name = turned ? paperName(height, width) : paperName(width, height)
    if (name) setup.paperSize = name
    else {
      setup.paperWidth = attrs[turned ? "fo:page-height" : "fo:page-width"]
      setup.paperHeight = attrs[turned ? "fo:page-width" : "fo:page-height"]
    }
  }

  const margins: PageMargins = {}
  const round = (value: number) => Math.round(value * 1000) / 1000
  for (const side of ["left", "right", "top", "bottom"] as const) {
    const value = inches(attrs[`fo:margin-${side}`])
    if (value !== undefined) margins[side] = round(value)
  }
  for (const [side, band, kind] of [
    ["top", "header", "Header"],
    ["bottom", "footer", "Footer"],
  ] as const) {
    const own = margins[side]
    if (own === undefined || !displayed(texts, kind)) continue
    const box = child(child(layout, `${band}-style`), "header-footer-properties")?.attrs
    const size = inches(box?.["fo:min-height"] ?? box?.["svg:height"])
    if (size === undefined) continue
    margins[band] = own
    margins[side] = round(own + size)
  }
  if (Object.keys(margins).length) setup.margins = margins

  const percent = parseFloat(attrs["style:scale-to"] ?? "")
  if (percent > 0 && percent !== 100) setup.scale = percent
  const x = attrs["style:scale-to-X"]
  const y = attrs["style:scale-to-Y"]
  if (x !== undefined || y !== undefined) {
    setup.fitToPage = true
    setup.fitToWidth = Number(x ?? 0)
    setup.fitToHeight = Number(y ?? 0)
  }
  if (attrs["style:print-page-order"] === "ltr") setup.pageOrder = "overThenDown"
  const first = Number(attrs["style:first-page-number"])
  if (Number.isInteger(first)) setup.firstPageNumber = first
  const centering = attrs["style:table-centering"]
  if (centering === "horizontal" || centering === "both") setup.horizontalCentered = true
  if (centering === "vertical" || centering === "both") setup.verticalCentered = true
  const print = attrs["style:print"]?.split(" ")
  if (print?.includes("grid")) setup.showGridLines = true
  if (print?.includes("headers")) setup.showRowColHeaders = true
}
