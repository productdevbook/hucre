// Frozen and split panes, which ODF keeps in settings.xml as Calc's view state.

import type { Sheet, WriteSheet } from "../_types"
import { MAX_COL_INDEX, MAX_ROW_INDEX } from "../limits"
import { xmlElement } from "../xml/writer"
import type { XmlElement } from "../xml/parser"

const SPLIT = 1
const FROZEN = 2
/** A twip is 1/20 pt and Calc states split positions in 96 DPI pixels. */
const TWIPS_PER_PIXEL = 15

const item = (name: string, type: "short" | "int" | "string", value: number | string) =>
  xmlElement("config:config-item", { "config:name": name, "config:type": type }, String(value))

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

/** The `office:settings` element, or nothing when no sheet has a pane. */
export function viewSettings(sheets: WriteSheet[]): string {
  const tables: string[] = []
  for (const sheet of sheets) {
    const items = paneItems(sheet)
    if (items) {
      tables.push(xmlElement("config:config-item-map-entry", { "config:name": sheet.name }, items))
    }
  }
  if (!tables.length) return ""
  const view = xmlElement("config:config-item-map-entry", undefined, [
    item("ViewId", "string", "view1"),
    xmlElement("config:config-item-map-named", { "config:name": "Tables" }, tables),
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

/** Set `freezePane` or `splitPane` from the first view of a parsed settings.xml. */
export function readPanes(doc: XmlElement, sheets: Sheet[]): void {
  const settings = doc.children.find(
    (child): child is XmlElement => typeof child !== "string" && child.local === "settings",
  )
  const views = named(named(settings, "ooo:view-settings"), "Views")
  const tables = named(named(views), "Tables")
  if (!tables) return
  const byName = new Map(sheets.map((sheet) => [sheet.name, sheet]))

  for (const table of tables.children) {
    if (typeof table === "string") continue
    const sheet = byName.get(table.attrs["config:name"]!)
    if (!sheet) continue
    const values = new Map<string, number>()
    for (const child of table.children) {
      if (typeof child !== "string") {
        values.set(child.attrs["config:name"]!, Number(child.children.join("")))
      }
    }
    const axis = (prefix: "Horizontal" | "Vertical", max: number) => {
      const mode = values.get(`${prefix}SplitMode`)
      const position = Math.trunc(values.get(`${prefix}SplitPosition`) ?? 0)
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
