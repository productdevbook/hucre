import type { OpenedSheet } from "./sheet-capture"
import type { Sheet } from "../_types"
import { xmlElement, xmlSelfClose } from "../xml/writer"

type Attributes = Record<string, string>

export interface SavedSheetViews {
  windows: Map<number, SavedSheetView>
  baseColWidth?: number
  opened?: OpenedSheet
}

export interface SavedSheetView {
  attrs: Attributes
  pane?: Attributes
  selections: Attributes[]
}

// Only unqualified SpreadsheetML attributes can travel to a regenerated
// document. Namespace declarations and extension prefixes belong to the
// source part. Copy strings so a long sqref cannot pin the full SAX input.
export function viewAttributes(attrs: Attributes): Attributes {
  const result: Attributes = {}
  for (const [name, value] of Object.entries(attrs)) {
    if (name !== "xmlns" && /^[a-z][a-zA-Z0-9]*$/.test(name)) {
      result[name] = value
    }
  }
  return structuredClone(result)
}

function samePane(sheet: Sheet, pane?: Attributes): boolean {
  const frozen = pane?.state === "frozen" || pane?.state === "frozenSplit"
  const x = Number(pane?.xSplit ?? 0)
  const y = Number(pane?.ySplit ?? 0)
  if (sheet.freezePane)
    return frozen && x === (sheet.freezePane.columns ?? 0) && y === (sheet.freezePane.rows ?? 0)
  if (sheet.splitPane)
    return !frozen && x === (sheet.splitPane.xSplit ?? 0) && y === (sheet.splitPane.ySplit ?? 0)
  return !x && !y
}

// The editable model describes window zero. Keep other windows separate,
// even when they were written before the first window in the worksheet.
export function restoreSheetViews(
  sheet: Sheet,
  views: SavedSheetViews | undefined,
  selected?: boolean,
): (attrs: Record<string, string | number>, pane: string[]) => string[] {
  return (attrs, pane) => {
    const main = views?.windows.get(0)
    const saved = { ...main?.attrs }
    // Clear the values rendered from the model, including switches the
    // user restored to the default by deleting an existing setting.
    for (const key of ["showGridLines", "showRowColHeaders", "rightToLeft", "zoomScale"])
      delete saved[key]
    if (selected !== undefined) saved.tabSelected = selected ? "1" : "0"
    const result = [
      xmlElement(
        "sheetView",
        { ...saved, ...attrs },
        samePane(sheet, main?.pane) ? viewChildren(main) : pane,
      ),
    ]
    for (const view of views?.windows.values() ?? []) {
      if (view !== main) result.push(xmlElement("sheetView", view.attrs, viewChildren(view)))
    }
    return result
  }
}

function viewChildren(view?: SavedSheetView): string[] {
  const parts = view?.pane ? [xmlSelfClose("pane", view.pane)] : []
  for (const selection of view?.selections ?? []) parts.push(xmlSelfClose("selection", selection))
  return parts
}
