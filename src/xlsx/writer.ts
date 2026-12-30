import type {
  CellValue,
  WorkbookProperties,
  WriteOptions,
  WriteOutput,
  WriteSheet,
} from "../_types"
import { splitInlineCellsInSheets, toCellValue } from "../_inline-cells"
import { validateSheetNames } from "../_validate"
import { unwrapCellValue } from "./hyperlink"
import { createStylesCollector } from "./styles-writer"
import { writePivotTable, resolvePivotSource } from "./pivot-writer"
import { prepareSheetParts } from "./sheet-parts"
import { definitionPath } from "./package-parts"
import { preparePackage, writePackage, type XlsxPackage } from "./package-writer"

export async function writeXlsx(options: WriteOptions): Promise<WriteOutput> {
  const sheets = splitInlineCellsInSheets(options.sheets)
  validateSheetNames(sheets)
  const properties = effectiveProperties(options)
  const styles = createStylesCollector(options.defaultFont, { reuseStyleIdentity: true })
  const pkg = preparePackage({ ...options, sheets, properties }, styles)
  prepareSheetParts(pkg)
  preparePivots(pkg)
  return writePackage(pkg)
}

function effectiveProperties(options: WriteOptions): WorkbookProperties | undefined {
  const props = options.properties
  if (props?.description) return props

  for (const sheet of options.sheets) {
    const summary = sheet.a11y?.summary
    if (summary && summary.trim().length > 0) {
      return { ...props, description: summary }
    }
  }
  return props
}

function preparePivots({ sheets, options, pivots, caches, types }: XlsxPackage): void {
  const indices: number[] = []
  for (const { sheet, result } of sheets) {
    for (let i = 0; i < result.pivotTables.length; i++) {
      const pivot = sheet.pivotTables![i]
      const sourceName = pivot.sourceSheet ?? sheet.name
      const source = options.sheets.find((s) => s.name === sourceName)
      if (!source)
        throw new Error(`Pivot "${pivot.name}" sourceSheet "${sourceName}" not found in workbook`)
      const resolved = resolvePivotSource(pivot, sourceName, collectSourceRows(source))
      const n = result.pivotTables[i].globalPivotIndex
      indices.push(n)
      pivots.push(writePivotTable(pivot, resolved, n - 1, n))
      caches.push({ cacheId: n - 1, rId: `rIdPivot${n}`, target: definitionPath(n).slice(3) })
    }
  }
  types.pivotTableIndices = indices
  types.pivotCacheDefinitionIndices = indices
  types.pivotCacheRecordIndices = indices
}

function collectSourceRows(sheet: WriteSheet): CellValue[][] {
  if (sheet.rows && sheet.rows.length > 0) {
    return sheet.rows.map((row) => row.map(toCellValue))
  }
  if (sheet.data && sheet.data.length > 0 && sheet.columns && sheet.columns.length > 0) {
    const out: CellValue[][] = []
    const headerRow: CellValue[] = sheet.columns.map((c) => c.header ?? c.key ?? "")
    out.push(headerRow)
    for (const obj of sheet.data) {
      const row: CellValue[] = sheet.columns.map((c) => {
        if (!c.key) return null
        const v = obj[c.key]
        return v === undefined ? null : unwrapCellValue(v)
      })
      out.push(row)
    }
    return out
  }
  return []
}
