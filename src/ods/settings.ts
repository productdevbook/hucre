// Panes, zoom, gridlines and headings, which ODF keeps in settings.xml as
// Calc's view state.

import type { Sheet, WriteSheet } from "../_types"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { xmlElement } from "../xml/writer"
import type { XmlElement } from "../xml/parser"

const SPLIT = 1
const FROZEN = 2
/** A twip is 1/20 pt and Calc states split positions in 96 DPI pixels. */
const TWIPS_PER_PIXEL = 15

const item = (
  name: string,
  type: "short" | "int" | "string" | "boolean",
  value: number | string | boolean,
) => xmlElement("config:config-item", { "config:name": name, "config:type": type }, String(value))

function paneItems(sheet: WriteSheet): string[] | undefined {
  const { freezePane, splitPane } = sheet
  const frozen = Boolean(freezePane?.rows || freezePane?.columns)
  const axis = (value: number | undefined) =>
    value !== undefined && value > 0 && Number.isFinite(value)
      ? Math.round(frozen ? value : value / TWIPS_PER_PIXEL)
      : 0
  const x = axis(frozen ? freezePane!.columns : splitPane?.xSplit)
  const y = axis(frozen ? freezePane!.rows : splitPane?.ySplit)
  if (!x && !y) return undefined
  const mode = frozen ? FROZEN : SPLIT
  return [
    item("HorizontalSplitMode", "short", x ? mode : 0),
    item("VerticalSplitMode", "short", y ? mode : 0),
    item("HorizontalSplitPosition", "int", x),
    item("VerticalSplitPosition", "int", y),
    // Calc's panes are numbered top left, top right, bottom left, bottom right.
    item("ActiveSplitRange", "short", x ? 3 : 2),
    item("PositionLeft", "int", 0),
    item("PositionRight", "int", frozen ? x : 0),
    item("PositionTop", "int", 0),
    item("PositionBottom", "int", frozen ? y : 0),
  ]
}

function tableItems({ view, ...sheet }: WriteSheet): string[] {
  const items = paneItems({ view, ...sheet }) ?? []
  const zoom = view?.zoomScale
  if (zoom !== undefined && zoom >= 10 && zoom <= 400) {
    items.push(item("ZoomType", "short", 0), item("ZoomValue", "int", Math.round(zoom)))
  }
  if (view?.showGridLines === false) items.push(item("ShowGrid", "boolean", false))
  return items
}

/** The `office:settings` element, or nothing when every view is the default one. */
export function viewSettings(sheets: WriteSheet[]): string {
  const tables: string[] = []
  for (const sheet of sheets) {
    const items = tableItems(sheet)
    if (items.length) {
      tables.push(xmlElement("config:config-item-map-entry", { "config:name": sheet.name }, items))
    }
  }
  // Calc shows or hides headings for the whole document.
  const headless =
    sheets.length > 0 && sheets.every((sheet) => sheet.view?.showRowColHeaders === false)
  if (!tables.length && !headless) return ""
  const view = xmlElement("config:config-item-map-entry", undefined, [
    item("ViewId", "string", "view1"),
    xmlElement("config:config-item-map-named", { "config:name": "Tables" }, tables),
    ...(headless ? [item("HasColumnRowHeaders", "boolean", false)] : []),
  ])
  return xmlElement(
    "office:settings",
    undefined,
    xmlElement(
      "config:config-item-set",
      { "config:name": "ooo:view-settings" },
      xmlElement("config:config-item-map-indexed", { "config:name": "Views" }, [view]),
    ),
  )
}

function named(el: XmlElement | undefined, name?: string): XmlElement | undefined {
  return el?.children.find(
    (child): child is XmlElement =>
      typeof child !== "string" && (name === undefined || child.attrs["config:name"] === name),
  )
}

const itemsOf = (el: XmlElement) => {
  const values = new Map<string, string>()
  for (const child of el.children) {
    if (typeof child !== "string" && child.local === "config-item") {
      values.set(child.attrs["config:name"]!, child.children.join(""))
    }
  }
  return values
}

/** Set the panes and view settings of the sheets from the first view of settings.xml. */
export function readViews(doc: XmlElement, sheets: Sheet[]): void {
  const settings = doc.children.find(
    (child): child is XmlElement => typeof child !== "string" && child.local === "settings",
  )
  const views = named(named(settings, "ooo:view-settings"), "Views")
  const first = named(views)
  if (!first) return
  const general = itemsOf(first)
  if (general.get("HasColumnRowHeaders") === "false") {
    for (const sheet of sheets) sheet.view = { ...sheet.view, showRowColHeaders: false }
  }
  const tables = named(first, "Tables")
  if (!tables) return
  const byName = new Map(sheets.map((sheet) => [sheet.name, sheet]))

  for (const table of tables.children) {
    if (typeof table === "string") continue
    const sheet = byName.get(table.attrs["config:name"]!)
    if (!sheet) continue
    const items = itemsOf(table)
    const values = { get: (name: string) => Number(items.get(name) ?? Number.NaN) }
    const zoom = values.get("ZoomValue")
    if (zoom >= 10 && zoom <= 400 && zoom !== 100) sheet.view = { ...sheet.view, zoomScale: zoom }
    if ((items.get("ShowGrid") ?? general.get("ShowGrid")) === "false") {
      sheet.view = { ...sheet.view, showGridLines: false }
    }
    const axis = (prefix: "Horizontal" | "Vertical", max: number) => {
      const mode = values.get(`${prefix}SplitMode`)
      const position = Math.trunc(values.get(`${prefix}SplitPosition`))
      const valid = (mode === SPLIT || mode === FROZEN) && position > 0 && position <= max
      return { mode, position: valid ? position : 0 }
    }
    const x = axis("Horizontal", MAX_COL_INDEX)
    const y = axis("Vertical", MAX_ROW_INDEX)
    const frozen = (x.position && x.mode === FROZEN) || (y.position && y.mode === FROZEN)
    if (frozen) {
      sheet.freezePane = {
        ...(y.position && y.mode === FROZEN && { rows: y.position }),
        ...(x.position && x.mode === FROZEN && { columns: x.position }),
      }
    } else if (x.position || y.position) {
      sheet.splitPane = {
        ...(x.position && { xSplit: x.position * TWIPS_PER_PIXEL }),
        ...(y.position && { ySplit: y.position * TWIPS_PER_PIXEL }),
      }
    }
  }
}
