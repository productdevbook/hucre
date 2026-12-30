import type { SheetChart, WriteSheet } from "../_types"
import type { ZipWriter } from "../zip/writer"
import type { XlsxPackage } from "./package-writer"
import type { WorksheetResult } from "./worksheet-writer"
import { assignBackgroundImagePaths } from "./background-image"
import { writeDrawing, type DrawingResult } from "./drawing-writer"
import { writeChart, type ChartWriteResult } from "./chart-writer"
import { writeComments, type CommentsResult } from "./comments-writer"
import { writeTable } from "./table-writer"
import { computeTableRange } from "./derived-ranges"
import { relsPathFor } from "./relationships"
import * as part from "./package-parts"
import { addXml, OFFICE_RELS, relationship, relationshipsXml } from "./package-parts"

const encoder = /* @__PURE__ */ new TextEncoder()

export interface SavedSheetLinks {
  slicers: string[]
  timelines: string[]
  pivots: string[]
  threaded?: string
  printer?: string
  hadDrawing?: boolean
  drawingTarget?: string
  preserveDrawing?: boolean
  planned?: boolean
  composed?: boolean
  tableXml?: string[]
  splice?: (tail: string, links: string[]) => { tail: string; declarations: string }
}

interface DrawingParts {
  path: string
  body: DrawingResult
  charts: ChartWriteResult[]
}

export interface SheetParts {
  sheet: WriteSheet
  number: number
  result: WorksheetResult
  saved?: SavedSheetLinks
  foreign?: boolean
  charts?: SheetChart[]
  drawingNumber?: number
  legacyNumber?: number
  drawing?: DrawingParts
  background?: string
  comments?: CommentsResult
}

export function prepareSheetParts({ sheets, types, options, saved }: XlsxPackage): void {
  const drawings: number[] = []
  const charts = types.chartIndices ?? []
  const originalCount = charts.length
  let nextChart = (charts.at(-1) ?? 0) + 1
  let nextImage = saved?.firstImage ?? 1
  const extensions = types.imageExtensions ?? new Set<string>()
  for (const entry of sheets) {
    const { sheet, result, number } = entry
    if (!result.drawingRId && !entry.charts?.length) continue
    const index = entry.drawingNumber ?? number
    drawings.push(index)
    const body = writeDrawing(
      sheet.images ?? [],
      nextImage,
      sheet.textBoxes,
      entry.charts,
      nextChart,
    )
    for (const image of body.images)
      extensions.add(image.path.slice(image.path.lastIndexOf(".") + 1))
    nextImage += body.images.length
    const files: ChartWriteResult[] = []
    for (const chart of entry.charts ?? []) {
      files.push(writeChart(chart, sheet.name))
      charts.push(nextChart++)
    }
    entry.drawing = { path: part.drawingPath(index), body, charts: files }
  }
  if (types.drawingIndices) {
    for (const n of types.drawingIndices) drawings.push(n)
    drawings.sort((a, b) => a - b)
  }
  types.drawingIndices = drawings
  types.chartIndices =
    originalCount && charts.length > originalCount ? [...new Set(charts)] : charts
  types.imageExtensions = extensions

  // Backgrounds follow all drawing images in the same media namespace.
  const { paths } = assignBackgroundImagePaths(options.sheets, nextImage, extensions)
  const comments: number[] = []
  const tables: number[] = []
  for (const entry of sheets) {
    const { sheet, number, result } = entry
    entry.background = paths[number - 1] ?? undefined
    if (result.hasComments && sheet.cells) {
      const index = entry.legacyNumber ?? number
      entry.comments = writeComments(sheet.cells, index - 1) ?? undefined
      if (entry.comments) comments.push(index)
    }
    for (const table of result.tables) tables.push(table.globalTableIndex)
  }
  types.commentIndices = comments
  types.tableIndices = tables
}

function sheetRelationships(entry: SheetParts): string[] {
  const { result, legacyNumber = entry.number, drawing, comments, background } = entry
  const links: string[] = []
  function add(id: string, kind: string, path: string) {
    links.push(relationship(id, OFFICE_RELS + "/" + kind, "../" + path.slice(3)))
  }
  for (const link of result.hyperlinkRelationships) {
    links.push(relationship(link.id, OFFICE_RELS + "/hyperlink", link.target, true))
  }
  if (drawing && result.drawingRId) add(result.drawingRId, "drawing", drawing.path)
  if (comments && result.legacyDrawingRId && result.commentsRId) {
    add(result.legacyDrawingRId, "vmlDrawing", part.vmlPath(legacyNumber))
    add(result.commentsRId, "comments", part.commentsPath(legacyNumber))
  }
  for (const table of result.tables) add(table.rId, "table", part.tablePath(table.globalTableIndex))
  if (background && result.pictureRId) add(result.pictureRId, "image", background)
  for (const pivot of result.pivotTables)
    add(pivot.rId, "pivotTable", part.pivotPath(pivot.globalPivotIndex))
  return links
}

function restoreSheetLinks(
  entry: SheetParts,
  saved: SavedSheetLinks,
  links: string[],
): Uint8Array[] {
  const { result, drawing } = entry
  let xmlParts = result.xmlParts
  let drawingId: string | undefined
  // Worksheet IDs are consecutive, even though picture and table links are emitted out of order.
  function add(type: string, target: string) {
    const id = `rId${links.length + 1}`
    links.push(relationship(id, type, target))
    return id
  }
  for (const target of saved.slicers)
    add("http://schemas.microsoft.com/office/2007/relationships/slicer", target)
  for (const target of saved.timelines)
    add("http://schemas.microsoft.com/office/2011/relationships/timeline", target)
  if (!result.drawingRId) {
    const target = drawing ? "../" + drawing.path.slice(3) : saved.drawingTarget
    if (target) drawingId = add(OFFICE_RELS + "/drawing", target)
  }
  if (saved.threaded)
    add("http://schemas.microsoft.com/office/2017/10/relationships/threadedComment", saved.threaded)
  // The writer ends a piece at the drawing slot, so what follows the rows is in
  // the last two, and the rows never become a string again.
  const decoder = new TextDecoder()
  let tail = decoder.decode(xmlParts.at(-2))
  if (saved.printer) {
    const id = add(OFFICE_RELS + "/printerSettings", saved.printer)
    tail = tail.replace("<pageSetup ", `<pageSetup r:id="${id}" `)
  }
  if (drawingId) tail += `<drawing r:id="${drawingId}"/>`
  tail += decoder.decode(xmlParts.at(-1))
  for (const target of saved.pivots) add(OFFICE_RELS + "/pivotTable", target)
  const spliced = saved.splice?.(tail, links)
  if (spliced?.declarations) {
    const head = decoder.decode(xmlParts[0])
    xmlParts = xmlParts.with(
      0,
      encoder.encode(head.replace("<worksheet", () => "<worksheet" + spliced.declarations)),
    )
  }
  return xmlParts.toSpliced(-2, 2, encoder.encode(spliced?.tail ?? tail))
}

function addDrawing(zip: ZipWriter, { path, body, charts }: DrawingParts): void {
  addXml(zip, path, body.drawingXml)
  addXml(zip, relsPathFor(path), body.drawingRels)
  for (const image of body.images) zip.add(image.path, image.data, { compress: false })
  for (let i = 0; i < charts.length; i++) {
    const chart = part.chartPath(body.charts[i].globalChartIndex)
    addXml(zip, chart, charts[i].chartXml)
    addXml(zip, relsPathFor(chart), charts[i].chartRels)
  }
}

export function addSheetParts(zip: ZipWriter, entry: SheetParts): void {
  const { sheet, number, result, saved, background, drawing, comments } = entry
  if (entry.foreign) return
  const path = part.worksheetPath(number)
  const links = sheetRelationships(entry)
  const restored = saved && restoreSheetLinks(entry, saved, links)
  if (!saved) zip.add(path, result.xmlParts)
  if (links.length) addXml(zip, relsPathFor(path), relationshipsXml(links))
  // A saved package has always listed the sheet after its relationships.
  if (restored) zip.add(path, restored)
  if (!saved && drawing) addDrawing(zip, drawing)
  if (background && result.pictureRId && sheet.backgroundImage)
    zip.add(background, sheet.backgroundImage, { compress: false })
  if (saved && drawing) addDrawing(zip, drawing)
  if (comments) {
    const legacyNumber = entry.legacyNumber ?? number
    addXml(zip, part.commentsPath(legacyNumber), comments.commentsXml)
    addXml(zip, part.vmlPath(legacyNumber), comments.vmlXml)
  }
  for (let i = 0; i < result.tables.length; i++) {
    const table = sheet.tables![i]
    const n = result.tables[i].globalTableIndex
    const range = table.range || computeTableRange(table, sheet)
    addXml(
      zip,
      part.tablePath(n),
      saved?.tableXml?.[i] ?? writeTable({ ...table, range }, n, n).tableXml,
    )
  }
}
