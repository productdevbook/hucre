import type {
  Sheet,
  SheetTextBox,
  ColumnDef,
  MergeRange,
  DataValidation,
  ConditionalRule,
  TableDefinition,
  AutoFilter,
} from "../_types"
import { InvalidArgumentError } from "../errors"
import { cloneCellStyle } from "../_style"
import { isInRange, parseCellRef, parseRange, rangeRef } from "../cell-utils"
import { point, span, limit, translate, type Shift, type Rewrite } from "./shift"
import { shiftColumns, shiftDefs } from "./grid"
import { pasteMerges, type Paste } from "./copy"

function rectangle(r: MergeRange, s: Shift) {
  const from = s.axis === "row" ? "startRow" : "startCol"
  const to = s.axis === "row" ? "endRow" : "endCol"
  const bounds = span(r[from], r[to], s)
  if (!bounds) return false
  ;[r[from], r[to]] = bounds
  return true
}

function address(r: MergeRange) {
  return rangeRef(r.startRow, r.startCol, r.endRow, r.endCol)
}

function cloneColumn<T extends ColumnDef>(c: T): T {
  return { ...c, style: c.style && cloneCellStyle(c.style) }
}

function tableRange(table: TableDefinition | AutoFilter, s: Shift) {
  if (!table.range) return true
  const r = areaBounds(table.range, false)
  const start = r.startCol,
    end = r.endCol
  if (!rectangle(r, s)) return false
  table.range = address(r)
  if (s.axis === "col" && table.columns) {
    if ("name" in table) {
      const cols = table.columns
      const { at, delta } = s
      if (delta < 0)
        cols.splice(Math.max(at - start, 0), Math.max(0, at - delta - Math.max(at, start)))
      else if (start < at && at <= end) {
        const names = new Set(cols.map((c) => c.name.toLowerCase()))
        let n = 1
        const added = Array.from({ length: Math.min(delta, r.endCol - at + 1) }, () => {
          while (names.has("column" + n)) n++
          return { name: "Column" + n++ }
        })
        cols.splice(at - start, 0, ...added)
      }
      if (cols.length > r.endCol - r.startCol + 1) cols.length = r.endCol - r.startCol + 1
    } else {
      table.columns = table.columns.filter((c) => {
        const i = point(start + c.colIndex, s)
        if (i === undefined || i > r.endCol) return false
        c.colIndex = i - r.startCol
        return true
      })
    }
  }
  return true
}

function drawing({ from, to }: SheetTextBox["anchor"], s: Shift, image = false) {
  const axis = s.axis
  const i = point(from[axis], s)
  if (image && i === undefined && s.delta < 0) return false
  const edge = s.delta > 0 ? limit(axis) : s.at
  if (to) {
    if (s.order || s.to !== undefined) to[axis] = Math.min(limit(axis), to[axis] + i! - from[axis])
    else to[axis] = point(to[axis], s) ?? (image && s.delta < 0 ? to[axis] : edge)
  }
  from[axis] = i ?? edge
  return true
}

function breaks(values: number[], s: Shift) {
  const next = new Set<number>()
  for (const i of values) {
    const moved = point(i, s)
    if (moved !== undefined) next.add(moved)
  }
  return [...next].sort((a, b) => a - b)
}

function comments(sheet: Sheet, _s: Shift, change: Rewrite) {
  const removed = new Set<string>()
  let remaining = sheet.threadedComments!.filter((c) => {
    if (c.ref) c.ref = change(c.ref)
    if (c.ref !== "#REF!") return true
    removed.add(c.id)
    return false
  })
  while (removed.size) {
    const n = removed.size
    remaining = remaining.filter((c) => {
      if (!c.parentId || !removed.has(c.parentId)) return true
      removed.add(c.id)
      return false
    })
    if (n === removed.size) break
  }
  sheet.threadedComments = remaining
}

function ruleFormula(rule: ConditionalRule | DataValidation, change: Rewrite) {
  if ("priority" in rule) {
    if (rule.formula)
      rule.formula = Array.isArray(rule.formula) ? rule.formula.map(change) : change(rule.formula)
  } else {
    if (rule.formula1) rule.formula1 = change(rule.formula1)
    if (rule.formula2) rule.formula2 = change(rule.formula2)
  }
}

function areaBounds(area: string, whole = true) {
  let ref = area.replaceAll("$", "")
  if (whole && /^\d+:\d+$/.test(ref)) ref = "A" + ref.replace(":", ":XFD")
  if (whole && /^[a-z]+:[a-z]+$/i.test(ref)) ref = ref.replace(":", "1:") + "1048576"
  if (/^[a-z]{1,3}[1-9]\d*(?::[a-z]{1,3}[1-9]\d*)?$/i.test(ref)) {
    const r = parseRange(ref)
    if (
      Math.max(r.startRow, r.endRow) <= limit("row") &&
      Math.max(r.startCol, r.endCol) <= limit("col")
    )
      return r
  }
  throw new InvalidArgumentError(`Invalid sheet range: ${area}`)
}

function rules<T extends DataValidation | ConditionalRule>(items: T[], s: Shift, change: Rewrite) {
  return items.filter((rule) => {
    const areas = rule.range.trim().split(/\s+/)
    const base = areaBounds(areas[0]).startRow
    const kept = []
    for (const area of areas) {
      areaBounds(area)
      const next = change(area)
      if (next !== "#REF!") kept.push(next.includes(":") ? next : next + ":" + next)
    }
    if (!kept.length) return false
    rule.range = kept.join(" ")
    if (s.order) {
      const dr = areaBounds(kept[0]).startRow - base
      if (dr) ruleFormula(rule, (text) => translate(text, dr, 0))
    }
    return true
  })
}

function intersection(a: MergeRange, b: MergeRange) {
  const startRow = Math.max(a.startRow, b.startRow),
    endRow = Math.min(a.endRow, b.endRow)
  const startCol = Math.max(a.startCol, b.startCol),
    endCol = Math.min(a.endCol, b.endCol)
  if (startRow <= endRow && startCol <= endCol) return { startRow, endRow, startCol, endCol }
}

function pasteRules<T extends DataValidation | ConditionalRule>(
  items: T[],
  { source, target, dr, dc }: Paste,
) {
  const kept: T[] = [],
    copies: T[] = []
  for (const item of items) {
    const original: string[] = []
    const ranges = item.range.trim().split(/\s+/)
    const base = areaBounds(ranges[0])
    for (const area of ranges) {
      const r = areaBounds(area)
      const cut = intersection(r, target)
      if (!cut) original.push(area)
      else {
        const { startRow: a, endRow: b, startCol: c, endCol: d } = cut
        if (r.startRow < a) original.push(rangeRef(r.startRow, r.startCol, a - 1, r.endCol))
        if (r.startCol < c) original.push(rangeRef(a, r.startCol, b, c - 1))
        if (r.endCol > d) original.push(rangeRef(a, d + 1, b, r.endCol))
        if (r.endRow > b) original.push(rangeRef(b + 1, r.startCol, r.endRow, r.endCol))
      }
      const from = intersection(r, source)
      if (!from) continue
      const copy = structuredClone(item)
      copy.range = translate(address(from), dr, dc)
      ruleFormula(copy, (text) =>
        translate(text, dr + from.startRow - base.startRow, dc + from.startCol - base.startCol),
      )
      copies.push(copy)
    }
    if (original.length) {
      const first = areaBounds(original[0])
      ruleFormula(item, (text) =>
        translate(text, first.startRow - base.startRow, first.startCol - base.startCol),
      )
      item.range = original.join(" ")
      kept.push(item)
    }
  }
  return kept.concat(copies)
}

function pasteSparks(sheet: Sheet, { source, target, dr, dc }: Paste) {
  const copies = []
  const kept = []
  for (const spark of sheet.sparklines!) {
    const { row, col } = parseCellRef(spark.location)
    if (isInRange(row, col, source))
      copies.push({
        ...spark,
        location: translate(spark.location, dr, dc),
        dataRange: translate(spark.dataRange, dr, dc),
      })
    if (!isInRange(row, col, target)) kept.push(spark)
  }
  sheet.sparklines = kept.concat(copies)
}

interface Feature {
  clone?: (source: Sheet, copy: Sheet) => void
  shift?: (sheet: Sheet, s: Shift, change: Rewrite) => void
  refs?: (sheet: Sheet, change: Rewrite, s?: Shift) => void
  paste?: (sheet: Sheet, paste: Paste) => void
}

export const features: Record<keyof Sheet, Feature | null> = {
  name: null,
  kind: null,
  defaultRowHeight: null,
  defaultColWidth: null,
  protection: null,
  headerFooter: null,
  view: {
    clone(sheet, copy) {
      const v = sheet.view!
      copy.view = { ...v, tabColor: v.tabColor && { ...v.tabColor } }
    },
  },
  hidden: null,
  veryHidden: null,
  outlineProperties: null,
  backgroundImage: {
    clone(sheet, copy) {
      copy.backgroundImage = new Uint8Array(sheet.backgroundImage!)
    },
  },
  slicers: null,
  timelines: null,
  freezePane: null,
  splitPane: null,
  cells: null,
  rows: null,
  columns: {
    shift: shiftColumns,
    clone(sheet, copy) {
      copy.columns = sheet.columns!.map(cloneColumn)
    },
  },
  rowDefs: {
    shift: shiftDefs,
    clone(sheet, copy) {
      if (!sheet.rowDefs!.size) return
      copy.rowDefs = new Map()
      for (const [i, d] of sheet.rowDefs!)
        copy.rowDefs.set(i, d.style ? { ...d, style: cloneCellStyle(d.style) } : { ...d })
    },
  },
  columnRanges: {
    clone(sheet, copy) {
      copy.columnRanges = sheet.columnRanges!.map(cloneColumn)
    },
    shift(sheet, s) {
      if (s.axis === "col")
        sheet.columnRanges = sheet.columnRanges!.filter((r) => {
          const moved = span(r.start, r.end, s)
          if (!moved) return false
          ;[r.start, r.end] = moved
          return true
        })
    },
  },
  merges: {
    shift(sheet, s) {
      sheet.merges = sheet.merges!.filter(
        (m) => rectangle(m, s) && (m.startRow !== m.endRow || m.startCol !== m.endCol),
      )
    },
    paste: pasteMerges,
  },
  dataValidations: {
    clone(sheet, copy) {
      copy.dataValidations = sheet.dataValidations!.map((rule) => ({
        ...rule,
        values: rule.values?.slice(),
      }))
    },
    shift(sheet, s, change) {
      sheet.dataValidations = rules(sheet.dataValidations!, s, change)
    },
    refs(sheet, change, s) {
      if (s?.order) return
      for (const rule of sheet.dataValidations!) ruleFormula(rule, change)
    },
    paste(sheet, paste) {
      sheet.dataValidations = pasteRules(sheet.dataValidations!, paste)
    },
  },
  conditionalRules: {
    shift(sheet, s, change) {
      sheet.conditionalRules = rules(sheet.conditionalRules!, s, change)
    },
    refs(sheet, change, s) {
      if (s?.order) return
      for (const rule of sheet.conditionalRules!) ruleFormula(rule, change)
    },
    paste(sheet, paste) {
      sheet.conditionalRules = pasteRules(sheet.conditionalRules!, paste)
    },
  },
  autoFilter: {
    shift(sheet, s) {
      if (!tableRange(sheet.autoFilter!, s)) sheet.autoFilter = undefined
    },
  },
  tables: {
    shift(sheet, s) {
      sheet.tables = sheet.tables!.filter((t) => tableRange(t, s))
    },
    refs(sheet, change) {
      for (const t of sheet.tables!)
        for (const c of t.columns) if (c.totalFormula) c.totalFormula = change(c.totalFormula)
    },
  },
  images: {
    clone(sheet, copy) {
      copy.images = sheet.images!.map(({ data, ...image }) => ({
        ...structuredClone(image),
        data: new Uint8Array(data),
      }))
    },
    shift(sheet, s) {
      sheet.images = sheet.images!.filter((i) => drawing(i.anchor, s, true))
    },
  },
  textBoxes: {
    shift(sheet, s) {
      for (const b of sheet.textBoxes!) drawing(b.anchor, s)
    },
  },
  charts: {
    clone(sheet, copy) {
      if (sheet.charts!.length) copy.charts = structuredClone(sheet.charts)
    },
    shift(sheet, s) {
      for (const c of sheet.charts!) if (c.anchor) drawing(c.anchor, s)
    },
    refs(sheet, change) {
      for (const chart of sheet.charts!) {
        if (chart.formulas) chart.formulas = chart.formulas.map(change)
        for (const series of chart.series ?? []) {
          for (const key of ["valuesRef", "categoriesRef", "bubbleSizeRef"] as const)
            if (series[key]) series[key] = change(series[key])
        }
      }
    },
  },
  threadedComments: { shift: comments },
  sparklines: {
    shift(sheet, _, change) {
      sheet.sparklines = sheet.sparklines!.filter(
        (spark) => (spark.location = change(spark.location)) !== "#REF!",
      )
    },
    refs(sheet, change) {
      sheet.sparklines = sheet.sparklines!.filter(
        (spark) => (spark.dataRange = change(spark.dataRange)) !== "#REF!",
      )
    },
    paste: pasteSparks,
  },
  rowBreaks: {
    shift(sheet, s) {
      if (s.axis === "row") sheet.rowBreaks = breaks(sheet.rowBreaks!, s)
    },
  },
  colBreaks: {
    shift(sheet, s) {
      if (s.axis === "col") sheet.colBreaks = breaks(sheet.colBreaks!, s)
    },
  },
  pageSetup: {
    clone(sheet, copy) {
      const setup = sheet.pageSetup!
      copy.pageSetup = { ...setup, margins: setup.margins && { ...setup.margins } }
    },
    shift(sheet, _, change) {
      const setup = sheet.pageSetup!
      for (const k of ["printArea", "printTitlesColumn", "printTitlesRow"] as const) {
        if (!setup[k]) continue
        const next = setup[k]
          .split(",")
          .map(change)
          .filter((v) => v !== "#REF!")
          .join(",")
        if (next) setup[k] = next
        else delete setup[k]
      }
    },
  },
  pivotTables: {
    shift(sheet, _, change) {
      sheet.pivotTables = sheet.pivotTables!.filter(
        (p) => (p.location = change(p.location)) !== "#REF!",
      )
    },
  },
  a11y: {
    shift(sheet, s) {
      const a = sheet.a11y!
      if (s.axis === "row" && a.headerRow !== undefined) a.headerRow = point(a.headerRow, s)
    },
  },
}
