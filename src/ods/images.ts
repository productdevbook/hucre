// Pictures: ODF puts a `draw:frame` inside the cell it is anchored to, with
// offsets from that cell's corner.

import type { SheetImage, WriteSheet } from "../_types"
import { parseCellRef } from "../_cell-ref"
import { IMAGE_MIME, imageTypeOfPath } from "../_media"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { xmlElement, xmlSelfClose } from "../xml/writer"
import type { XmlElement } from "../xml/parser"
import { splitAddress } from "./address"
import { clampRepeat } from "./cell-decoder"
import { odsEscape } from "./style-writer"

const PIXELS_PER: Record<string, number> = { in: 96, cm: 96 / 2.54, mm: 96 / 25.4, pt: 96 / 72 }

// ── Excel → ODF ─────────────────────────────────────────────────────

export interface Pictures {
  /** Media part by its bytes, so one picture used twice is stored once. */
  parts: Map<Uint8Array, { path: string; type: string }>
}

export const createPictures = (): Pictures => ({ parts: new Map() })

const length = (pixels: number) => `${+(pixels / 96).toFixed(5)}in`

/** The `draw:frame`s of a sheet by row, then column. */
export function sheetFrames(
  pictures: Pictures,
  sheet: WriteSheet,
  cellName: (row: number, col: number) => string,
): Map<number, Map<number, string>> {
  const rows = new Map<number, Map<number, string>>()
  for (const [index, image] of (sheet.images ?? []).entries()) {
    const { from, to } = image.anchor
    if (!(from.row >= 0 && from.row <= MAX_ROW_INDEX)) continue
    if (!(from.col >= 0 && from.col <= MAX_COL_INDEX)) continue
    let part = pictures.parts.get(image.data)
    if (!part) {
      const path = `Pictures/image${pictures.parts.size + 1}.${image.type}`
      pictures.parts.set(image.data, (part = { path, type: IMAGE_MIME[image.type] }))
    }
    const attrs: Record<string, string> = {
      "draw:name": `Picture ${index + 1}`,
      "draw:z-index": String(index),
      "svg:x": length(from.colOff ?? 0),
      "svg:y": length(from.rowOff ?? 0),
      // The size the XLSX writer assumes too.
      "svg:width": length(image.width || 640),
      "svg:height": length(image.height || 480),
    }
    if (to) {
      attrs["table:end-cell-address"] = cellName(to.row, to.col)
      attrs["table:end-x"] = length(to.colOff ?? 0)
      attrs["table:end-y"] = length(to.rowOff ?? 0)
    }
    const children = [
      xmlSelfClose("draw:image", {
        "xlink:href": part.path,
        "xlink:type": "simple",
        "xlink:show": "embed",
        "xlink:actuate": "onLoad",
        "draw:mime-type": part.type,
      }),
    ]
    if (image.title) {
      children.push(xmlElement("svg:title", undefined, odsEscape(image.title)))
    }
    if (image.altText) {
      children.push(xmlElement("svg:desc", undefined, odsEscape(image.altText)))
    }
    let row = rows.get(from.row)
    if (!row) rows.set(from.row, (row = new Map()))
    row.set(from.col, (row.get(from.col) ?? "") + xmlElement("draw:frame", attrs, children))
  }
  return rows
}

/** Put `frames` inside a written `table:table-cell`. */
export function withFrames(cell: string, frames: string): string {
  if (cell.endsWith("/>")) {
    const tag = cell.slice(1, cell.search(/[ />]/))
    return `${cell.slice(0, -2)}>${frames}</${tag}>`
  }
  const end = cell.lastIndexOf("</")
  return cell.slice(0, end) + frames + cell.slice(end)
}

// ── ODF → Excel ─────────────────────────────────────────────────────

/** A picture as its frame states it, its bytes still in the package. */
export interface Frame {
  path: string
  image: Omit<SheetImage, "data">
}

function pixels(value: string | undefined): number {
  const unit = PIXELS_PER[value?.slice(-2) ?? ""]
  const result = unit ? parseFloat(value!) * unit : 0
  return Number.isFinite(result) ? Math.round(result * 100) / 100 : 0
}

function anchorPoint(row: number, col: number, x: string | undefined, y: string | undefined) {
  const point: SheetImage["anchor"]["from"] = { row, col }
  const colOff = pixels(x)
  const rowOff = pixels(y)
  if (colOff > 0) point.colOff = colOff
  if (rowOff > 0) point.rowOff = rowOff
  return point
}

const inGrid = ({ row, col }: { row: number; col: number }) =>
  row >= 0 && row <= MAX_ROW_INDEX && col >= 0 && col <= MAX_COL_INDEX

function readFrame(frame: XmlElement, row: number, col: number): Frame | undefined {
  let path: string | undefined
  let type: SheetImage["type"] | undefined
  let title = ""
  let altText = ""
  for (const c of frame.children) {
    if (typeof c === "string") continue
    if (c.local === "image" && !type) {
      // A frame may offer several formats, the preferred one first.
      path = c.attrs["xlink:href"]?.replace(/^\.\//, "")
      type = path === undefined ? undefined : imageTypeOfPath(path)
    } else if (c.local === "title") title = c.children.join("")
    else if (c.local === "desc") altText = c.children.join("")
  }
  if (!path || !type) return undefined
  const a = frame.attrs
  const anchor: SheetImage["anchor"] = { from: anchorPoint(row, col, a["svg:x"], a["svg:y"]) }
  const end = a["table:end-cell-address"]
  const to = end ? parseCellRef(splitAddress(end).cells[0]!.replaceAll("$", "")) : undefined
  if (to && inGrid(to) && to.row >= row && to.col >= col) {
    anchor.to = anchorPoint(to.row, to.col, a["table:end-x"], a["table:end-y"])
  }
  const image: Frame["image"] = { type, anchor }
  const width = Math.round(pixels(a["svg:width"]))
  const height = Math.round(pixels(a["svg:height"]))
  if (width > 0) image.width = width
  if (height > 0) image.height = height
  if (altText) image.altText = altText
  if (title) image.title = title
  return { path, image }
}

/** Collect the pictures anchored in a row's cells. */
export function readFrames(tableRow: XmlElement, row: number, out: Frame[]): void {
  let col = 0
  for (const cell of tableRow.children) {
    if (typeof cell === "string") continue
    for (const c of cell.children) {
      if (typeof c !== "string" && c.local === "frame" && inGrid({ row, col })) {
        const frame = readFrame(c, row, col)
        if (frame) out.push(frame)
      }
    }
    col += clampRepeat(cell.attrs["table:number-columns-repeated"])
  }
}
