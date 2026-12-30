import type {
  Chart,
  ChartKind,
  ChartSeries,
  FormattingOverrides,
  SheetChart,
  WriteChartKind,
} from "./chart/types"
import { cloneShape, setDefined } from "./chart/shape"
import { wallFields, resolveView3D } from "./chart/walls"
import { cloneRun, cloneLayout, cloneTitleStyle } from "./chart/title"
import { resolveCloneLegendEntries } from "./chart/legend"
import { applyOverride } from "./chart/util"
import { buildSeriesFromSource } from "./chart/series"
import { resolveAxes } from "./chart/axis"
import { clonePlotOptions, clonePlotExtras } from "./chart/plotArea"
import { resolveCloneDataTable } from "./chart/dataTable"
import { resolveChartDataLabels } from "./chart/dataLabels"
import { cloneChartSettings } from "./chart/chartSpace"

/** Omitted fields inherit. Explicit undefined clears bubbleSize and shape3D. */
export interface CloneChartSeriesOverride extends FormattingOverrides<Omit<ChartSeries, "values">> {
  /** A1 range for numeric values, required if the source has no values reference. */
  values?: string
}

type WriteAxes = NonNullable<SheetChart["axes"]>

type Replacements =
  | "anchor"
  | "gapWidth"
  | "overlap"
  | "holeSize"
  | "firstSliceAng"
  | "showTitle"
  | "altText"
  | "frameTitle"

type ChartOverrides = FormattingOverrides<
  Omit<
    SheetChart,
    | Replacements
    | "type"
    | "series"
    | "axes"
    | "legend"
    | "barGrouping"
    | "lineGrouping"
    | "areaGrouping"
  >
>

/** Omit a setting to inherit it. Pass null where allowed to clear the source value. */
export interface CloneChartOptions extends Pick<SheetChart, Replacements>, ChartOverrides {
  /** Target family. Defaults to the first writable family in the source. */
  type?: WriteChartKind
  /** Replace the full series list and ignore seriesOverrides. */
  series?: ChartSeries[]
  /** Overrides by series position. Each new series needs a values range. */
  seriesOverrides?: ReadonlyArray<CloneChartSeriesOverride | undefined>
  /** Change the legend position or pass false to remove it. */
  legend?: SheetChart["legend"]
  /** Replace grouping for bars and columns. */
  barGrouping?: SheetChart["barGrouping"]
  /** Replace line stacking. Use "standard" to turn stacking off. */
  lineGrouping?: SheetChart["lineGrouping"]
  /** Replace area stacking. Use "standard" to turn stacking off. */
  areaGrouping?: SheetChart["areaGrouping"]
  /** Override individual axis settings on charts with axes. */
  axes?: {
    /** Category axis or first scatter value axis. */
    x?: FormattingOverrides<NonNullable<WriteAxes["x"]>>
    /** Value axis or second scatter value axis. */
    y?: FormattingOverrides<NonNullable<WriteAxes["y"]>>
  }
}

/** Build a writable chart at the supplied anchor using settings from a parsed chart. */
export function cloneChart(source: Chart, options: CloneChartOptions): SheetChart {
  if (!options || !options.anchor) {
    throw new Error("cloneChart: options.anchor is required")
  }
  const type = options.type ?? pickWritableKind(source)
  const title = applyOverride(source.title, options.title)
  let series: ChartSeries[]
  if (options.series) {
    series = options.series.map((s) => ({ ...s }))
  } else {
    series = buildSeriesFromSource(source, options.seriesOverrides)
  }

  const line = type === "line" || type === "scatter"
  const bar = type === "bar" || type === "column"
  const pie = type === "pie" || type === "doughnut"
  for (const s of series) {
    if (!line) {
      if (s.smooth !== undefined) delete s.smooth
      if (s.stroke !== undefined) delete s.stroke
      if (s.marker !== undefined) delete s.marker
    }
    if (!bar) {
      if (s.invertIfNegative !== undefined) delete s.invertIfNegative
      if (s.shape3D !== undefined) delete s.shape3D
    }
    if (pie) {
      if (s.trendlines !== undefined) delete s.trendlines
      if (s.errorBars !== undefined) delete s.errorBars
    } else if (s.explosion !== undefined) delete s.explosion
  }
  if (series.length === 0) {
    throw new Error(
      "cloneChart: produced 0 series; pass `series` or ensure the source has at least one series with a valuesRef",
    )
  }
  const out: SheetChart = {
    type,
    series,
    anchor: options.anchor,
  }
  if (title !== undefined) out.title = title
  const legend = options.legend !== undefined ? options.legend : source.legend
  if (legend !== undefined) out.legend = legend
  if (legend !== false) {
    setDefined(out, "legendOverlay", applyOverride(source.legendOverlay, options.legendOverlay))
    setDefined(
      out,
      "legendEntries",
      resolveCloneLegendEntries(source.legendEntries, options.legendEntries),
    )
    cloneRun(source, options, out, "legend")
    setDefined(out, "legendLayout", cloneLayout(source.legendLayout, options.legendLayout))
    cloneShape(source, options, out, "legend")
  }
  setDefined(out, "plotAreaLayout", cloneLayout(source.plotAreaLayout, options.plotAreaLayout))
  cloneShape(source, options, out, "plotArea")
  cloneShape(source, options, out, "chartSpace")
  clonePlotOptions(source, options, out)
  if (options.showTitle !== undefined) out.showTitle = options.showTitle
  const altText = options.altText !== undefined ? options.altText : source.altText
  if (altText !== undefined) out.altText = altText
  const frameTitle = options.frameTitle !== undefined ? options.frameTitle : source.frameTitle
  if (frameTitle !== undefined) out.frameTitle = frameTitle
  const titleRendered = (out.showTitle ?? Boolean(out.title)) && out.title !== undefined
  if (titleRendered) cloneTitleStyle(source, options, out, "title")
  setDefined(
    out,
    "autoTitleDeleted",
    applyOverride(source.autoTitleDeleted, options.autoTitleDeleted),
  )
  setDefined(out, "dataLabels", resolveChartDataLabels(source.dataLabels, options.dataLabels))
  cloneChartSettings(source, options, out)
  if (!pie) setDefined(out, "dataTable", resolveCloneDataTable(source.dataTable, options.dataTable))
  if (options.protection !== false)
    setDefined(out, "protection", applyOverride(source.protection, options.protection))
  setDefined(out, "view3D", resolveView3D(source.view3D, options.view3D))
  for (const { key } of wallFields) {
    setDefined(out, key, applyOverride(source[key], options[key]))
  }
  clonePlotExtras(source, options, out)
  if (!pie) setDefined(out, "axes", resolveAxes(source.axes, options.axes, type))
  return out
}

export function chartKindToWriteKind(kind: ChartKind): WriteChartKind | undefined {
  switch (kind) {
    case "bar":
    case "bar3D":
      return "column"
    case "line":
    case "line3D":
      return "line"
    case "pie":
    case "pie3D":
      return "pie"
    case "doughnut":
      return "doughnut"
    case "area":
    case "area3D":
      return "area"
    case "scatter":
      return "scatter"
    case "bubble":
    case "radar":
    case "surface":
    case "surface3D":
    case "stock":
    case "ofPie":
      return undefined
  }
}

function pickWritableKind(source: Chart): WriteChartKind {
  if (source.kinds.length === 0) {
    throw new Error("cloneChart: source chart has no kinds; pass `options.type` explicitly")
  }
  for (const k of source.kinds) {
    const mapped = chartKindToWriteKind(k)
    if (mapped) return mapped
  }
  throw new Error(
    `cloneChart: source kind${source.kinds.length > 1 ? "s" : ""} ${source.kinds
      .map((k) => `"${k}"`)
      .join(
        ", ",
      )} cannot be authored on the write side; pass \`options.type\` to coerce a renderable kind`,
  )
}
