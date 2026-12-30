import type { ChartFormatting, AxisFormatting, FormattingOverrides } from "./chart/types"
import type {
  Chart,
  ChartAxisCrossBetween,
  ChartAxisCrosses,
  ChartAxisDispUnit,
  ChartAxisDispUnits,
  ChartAxisGridlines,
  ChartAxisLabelAlign,
  ChartAxisNumberFormat,
  ChartAxisScale,
  ChartAxisTickLabelPosition,
  ChartAxisTickMark,
  ChartColor,
  ChartDataLabels,
  ChartDataPoint,
  ChartDataTable,
  ChartDisplayBlanksAs,
  ChartErrorBars,
  ChartKind,
  ChartLineStroke,
  ChartMarker,
  ChartProtection,
  ChartScatterStyle,
  ChartSeries,
  ChartShape3D,
  ChartTrendline,
  ChartView3D,
  SheetChart,
  WriteChartKind,
} from "../_types"
import { cloneShape, setDefined } from "./chart/shape"
import { WALLS, resolveView3D } from "./chart/walls"
import { cloneRun, cloneLayout, cloneTitleStyle } from "./chart/title"
import { resolveCloneLegendEntries } from "./chart/legend"
import { applyOverride } from "./chart/util"
import { buildSeriesFromSource, resolveShowLineMarkers } from "./chart/series"
import { resolveAxes, resolveCloneAutoTitleDeleted } from "./chart/axis"
import {
  resolveCloneDropLines,
  resolveCloneHiLowLines,
  resolveCloneScatterStyle,
  resolveCloneSerLines,
  resolveCloneUpDownBars,
  resolveCloneUpDownBarsGapWidth,
  resolveCloneVaryColors,
} from "./chart/plotArea"
import { resolveCloneDataTable } from "./chart/dataTable"
import { resolveChartDataLabels } from "./chart/dataLabels"
import {
  resolveCloneDate1904,
  resolveCloneDispBlanksAs,
  resolveCloneLang,
  resolveClonePlotVisOnly,
  resolveCloneProtection,
  resolveCloneRoundedCorners,
  resolveCloneShowDLblsOverMax,
  resolveCloneStyle,
} from "./chart/chartSpace"

/**
 * Per-series override applied on top of the source chart's series.
 *
 * Each field defaults to the value carried by the source series at the
 * matching position. Pass `null` to drop the source value entirely
 * (e.g. `color: null` removes a series tint inherited from the
 * template).
 */
export interface CloneChartSeriesOverride {
  name?: string | null
  /** A1 range for `<c:val>` / `<c:yVal>`. Required when the source has none. */
  values?: string
  /** A1 range for `<c:cat>` / `<c:xVal>`. */
  categories?: string | null
  /** 6-digit RGB hex (e.g. `"1F77B4"`). */
  color?: ChartColor | null
  /**
   * Per-series data label override. `undefined` (or omitted) inherits
   * the source series' `dataLabels`; `null` drops the inherited block;
   * `false` suppresses labels for this series alone (overriding any
   * chart-level default); a `ChartDataLabels` object replaces the
   * inherited block wholesale.
   */
  dataLabels?: ChartDataLabels | false | null
  /**
   * Smoothed-line override. `undefined` (or omitted) inherits the source
   * series' `smooth`; `null` drops the inherited flag (the cloned series
   * renders straight); a `boolean` replaces it wholesale. Only meaningful
   * for `line` and `scatter` clones — silently dropped from the output
   * when the resolved chart type is anything else.
   */
  smooth?: boolean | null
  /**
   * Line stroke override. `undefined` (or omitted) inherits the source
   * series' `stroke`; `null` drops the inherited block (the cloned
   * series falls back to Excel's per-series default); a
   * {@link ChartLineStroke} object replaces the inherited block
   * wholesale (no per-field merge — pass the full shape you want).
   * Only meaningful for `line` and `scatter` clones — silently dropped
   * from the output when the resolved chart type is anything else.
   */
  stroke?: ChartLineStroke | null
  /**
   * Marker override. `undefined` (or omitted) inherits the source
   * series' `marker`; `null` drops the inherited block (the cloned
   * series falls back to Excel's series-rotation default); a
   * {@link ChartMarker} object replaces the inherited block wholesale
   * (no per-field merging — pass every field you want preserved).
   * Only meaningful for `line` and `scatter` clones — silently dropped
   * from the output when the resolved chart type is anything else.
   */
  marker?: ChartMarker | null
  /**
   * Invert-if-negative override. `undefined` (or omitted) inherits the
   * source series' `invertIfNegative`; `null` drops the inherited flag
   * (the cloned series renders negatives in the series fill color);
   * a `boolean` replaces it wholesale. Only meaningful for `bar` and
   * `column` clones — silently dropped from the output when the
   * resolved chart type is anything else.
   */
  invertIfNegative?: boolean | null
  /**
   * Slice-explosion override (in percent of the radius). `undefined`
   * (or omitted) inherits the source series' `explosion`; `null` drops
   * the inherited value (the cloned series falls back to the OOXML
   * default `0`); a finite `number` replaces it wholesale (clamped to
   * the 0..400% band Excel's UI exposes; `0` collapses to absence).
   * Only meaningful for `pie` and `doughnut` clones — silently dropped
   * from the output when the resolved chart type is anything else.
   */
  explosion?: number | null
  /**
   * Per-data-point override array. `undefined` inherits the source
   * series' `dataPoints`; `null` drops them; an array replaces.
   */
  dataPoints?: ChartDataPoint[] | null
  /**
   * Per-series trendline override array. `undefined` inherits the
   * source series' `trendlines`; `null` drops them; an array replaces.
   * Silently dropped on pie / doughnut clones.
   */
  trendlines?: ChartTrendline[] | null
  /**
   * Per-series error-bar override array. `undefined` inherits the
   * source series' `errorBars`; `null` drops them; an array replaces.
   * Silently dropped on pie / doughnut clones.
   */
  errorBars?: ChartErrorBars[] | null
  /**
   * Bubble-size A1 range override. `undefined` inherits the source
   * series' parsed `bubbleSizeRef`; `null` drops it; a string replaces.
   * Silently dropped on every family except `bubble`.
   */
  bubbleSize?: string | null
  /**
   * 3D shape variant override. `undefined` inherits the source series'
   * `shape3D`; `null` drops it; a {@link ChartShape3D} replaces.
   * Silently dropped on every family except `bar3D`.
   */
  shape3D?: ChartShape3D | null
}

type AxisFormattingOverrides = FormattingOverrides<
  Omit<AxisFormatting, "axisTitleBorderCap" | "axisTitleBorderCompound">
>

/**
 * Options accepted by {@link cloneChart}.
 *
 * `anchor` is required because the read-side `Chart` does not capture
 * placement — drawings live in a separate part. Every other field
 * defaults to the source chart. For formatting, omit a field to inherit it,
 * pass `null` to remove it or supply a replacement. Layout objects and legend
 * entry arrays replace the entire inherited value. Hidden legends and absent
 * titles drop their formatting.
 */
export interface CloneChartOptions extends FormattingOverrides<ChartFormatting> {
  /**
   * Cell anchor for the cloned chart. `to` defaults to a 6×15 area
   * below `from`, mirroring `SheetChart.anchor`.
   */
  anchor: SheetChart["anchor"]
  /**
   * Override the chart family. When omitted, the source's first
   * write-compatible kind is used. An explicit value lets callers
   * narrow a combo chart down to one renderable type or flatten a
   * `doughnut` template into a plain `pie`.
   */
  type?: WriteChartKind
  /** Override the chart title. Pass `null` to drop the source title. */
  title?: string | null
  /** Replace the entire series array (skips per-series merging). */
  series?: ChartSeries[]
  /**
   * Per-series overrides. Indices line up with the source's
   * {@link Chart.series}. Use this to remap data ranges without
   * rewriting every other field.
   */
  seriesOverrides?: ReadonlyArray<CloneChartSeriesOverride | undefined>
  /** Override `SheetChart.legend`. */
  legend?: SheetChart["legend"]
  /** Override `SheetChart.barGrouping`. */
  barGrouping?: SheetChart["barGrouping"]
  /**
   * Override `SheetChart.gapWidth` (only meaningful for `bar` /
   * `column`). Dropped silently when the resolved chart type is
   * neither — a gap-width hint inherited from a column template never
   * leaks into a line / pie clone.
   */
  gapWidth?: number
  /**
   * Override `SheetChart.overlap` (only meaningful for `bar` /
   * `column`). Dropped silently when the resolved chart type is
   * neither.
   */
  overlap?: number
  /** Override `SheetChart.lineGrouping`. */
  lineGrouping?: SheetChart["lineGrouping"]
  /** Override `SheetChart.areaGrouping`. */
  areaGrouping?: SheetChart["areaGrouping"]
  /**
   * Override `SheetChart.dropLines`. `undefined` (or omitted) inherits
   * the source's parsed flag; `null` drops the inherited value (the
   * writer falls back to the OOXML default of no `<c:dropLines>`); a
   * `boolean` replaces it. Only meaningful when the resolved chart type
   * is `line` or `area`; silently dropped on every other family.
   */
  dropLines?: boolean | null
  /**
   * Override `SheetChart.hiLowLines`. `undefined` (or omitted) inherits
   * the source's parsed flag; `null` drops the inherited value (the
   * writer falls back to the OOXML default of no `<c:hiLowLines>`); a
   * `boolean` replaces it. Only meaningful when the resolved chart type
   * is `line`; silently dropped on every other family (`<c:hiLowLines>`
   * has no slot on `<c:areaChart>` per OOXML).
   */
  hiLowLines?: boolean | null
  /**
   * Override `SheetChart.serLines`. `undefined` (or omitted) inherits
   * the source's parsed flag; `null` drops the inherited value (the
   * writer falls back to the OOXML default of no `<c:serLines>`); a
   * `boolean` replaces it. Only meaningful when the resolved chart type
   * is `bar` or `column`; silently dropped on every other family
   * (`<c:serLines>` has no slot on `<c:lineChart>` / `<c:areaChart>` /
   * `<c:pieChart>` / `<c:scatterChart>` per OOXML).
   */
  serLines?: boolean | null
  /**
   * Override `SheetChart.holeSize` (only meaningful for `doughnut`).
   * When the resolved chart type is not `doughnut`, the field is
   * dropped from the output so it does not leak into a cloned pie or
   * column chart.
   */
  holeSize?: number
  /**
   * Override `SheetChart.firstSliceAng` (the pie / doughnut starting
   * angle in degrees, clockwise from 12 o'clock). Only meaningful for
   * `pie` and `doughnut`; dropped silently when the resolved chart
   * type is anything else, so a rotation hint inherited from a
   * doughnut template never leaks into a column or scatter clone.
   */
  firstSliceAng?: number
  /** Override `SheetChart.showTitle`. */
  showTitle?: boolean
  /**
   * Override `<c:autoTitleDeleted>` (the "user explicitly deleted the
   * auto-generated title" flag).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `autoTitleDeleted`. `null` drops the inherited value so the
   * writer falls back to its derived default (the value pinned by
   * the title presence on the cloned chart — `true` when no literal
   * title is rendered, `false` when one is). A `boolean` replaces it.
   *
   * The override is independent of the resolved title — `<c:autoTitleDeleted>`
   * sits on `<c:chart>` directly (not nested inside `<c:title>`), so
   * a clone with no literal title can still pin `false` to let Excel
   * synthesise the auto-title from the series name, and a clone with
   * a literal title can pin `true` to suppress the synthesis even
   * though the literal renders.
   *
   * The grammar mirrors `titleOverlay` / `roundedCorners` /
   * `plotVisOnly` so the chart-level title flags compose the same way
   * at the call site.
   */
  autoTitleDeleted?: boolean | null
  /** Override `SheetChart.altText`. */
  altText?: string
  /** Override `SheetChart.frameTitle`. */
  frameTitle?: string
  /**
   * Override the chart-level data labels. `undefined` (or omitted)
   * inherits the source's `dataLabels`; `null` drops the inherited
   * block; a `ChartDataLabels` object replaces it.
   */
  dataLabels?: ChartDataLabels | null
  /**
   * Override how the chart renders missing / blank cells. `undefined`
   * (or omitted) inherits the source's `dispBlanksAs`; `null` drops
   * the inherited value (the writer falls back to the OOXML `"gap"`
   * default); a {@link ChartDisplayBlanksAs} value replaces it. Useful
   * when a template uses `"span"` to bridge gaps but the cloned
   * dashboard chart should render the gaps explicitly (or vice versa).
   */
  dispBlanksAs?: ChartDisplayBlanksAs | null
  /**
   * Override `<c:varyColors>` (the per-point unique-color toggle).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `varyColors`. `null` drops the inherited value so the writer falls
   * back to the per-family default (`true` for pie / doughnut, `false`
   * everywhere else). A `boolean` replaces it — useful for collapsing
   * a doughnut to a single color (`false`) or painting each bar of a
   * single-series column chart in a different color (`true`).
   */
  varyColors?: boolean | null
  /**
   * Override `<c:plotVisOnly>` (the "hide hidden cells" toggle).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `plotVisOnly`. `null` drops the inherited value so the writer
   * falls back to the OOXML `true` default (hidden cells drop out of
   * the chart). A `boolean` replaces it — useful for keeping hidden
   * helper rows in the rendered chart (`false`) or restoring the
   * default behavior on a clone whose template overrode it (`true`).
   *
   * The grammar mirrors `dispBlanksAs` / `varyColors` so the
   * chart-level toggles compose the same way at the call site.
   */
  plotVisOnly?: boolean | null
  /**
   * Override `<c:showDLblsOverMax>` (the "show data labels for values
   * over maximum scale" toggle).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `showDLblsOverMax`. `null` drops the inherited value so the writer
   * falls back to the OOXML `true` default (labels render for every
   * point regardless of the axis ceiling). A `boolean` replaces it —
   * useful for stripping labels off over-max points on a clone whose
   * value axis pins a tight `<c:max>` (`false`), or for restoring the
   * default behavior on a clone whose template overrode it (`true`).
   *
   * The grammar mirrors `plotVisOnly` / `dispBlanksAs` so the
   * chart-level toggles compose the same way at the call site.
   */
  showDLblsOverMax?: boolean | null
  /**
   * Override `<c:roundedCorners>` (the chart-frame rounded-edge toggle).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `roundedCorners`. `null` drops the inherited value so the writer
   * falls back to the OOXML `false` default (square chart frame). A
   * `boolean` replaces it — useful for matching a dashboard whose
   * other charts already carry the rounded look from a template, or
   * for squaring off a clone whose template was rounded.
   *
   * The grammar mirrors `plotVisOnly` / `varyColors` so the
   * chart-frame toggles compose the same way at the call site.
   */
  roundedCorners?: boolean | null
  /**
   * Override `<c:upDownBars>` (the line-chart up / down bars toggle).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `upDownBars`. `null` drops the inherited value so the writer
   * falls back to the OOXML default (no up / down bars). A `boolean`
   * replaces it — useful for adding the bars to a dashboard line clone
   * whose template did not carry them, or stripping them from a
   * template-supplied stock-style line chart.
   *
   * Only meaningful when the resolved chart type is `line` — the OOXML
   * schema places `<c:upDownBars>` on `CT_LineChart` /
   * `CT_Line3DChart` / `CT_StockChart`. The field is silently dropped
   * when the clone targets any other family (so a line-template
   * up/down-bars hint never leaks into a column / pie / doughnut /
   * area / scatter clone).
   */
  upDownBars?: boolean | null
  /**
   * Override `<c:upDownBars><c:gapWidth val=".."/>` (the gap width
   * between up / down bars on a line chart, as a percentage of the
   * bar width).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `upDownBarsGapWidth`. `null` drops the inherited value so the
   * writer falls back to the OOXML default `150` (Excel's reference
   * value for a freshly-toggled "Add Chart Element -> Up/Down Bars").
   * A `number` replaces it — pass any value in the inclusive `0..500`
   * band; out-of-range or non-finite values fall through to the
   * default at write time rather than emit a token Excel rejects.
   *
   * Only meaningful when the resolved chart type is `line` and the
   * resolved `upDownBars` is `true` — the writer drops the value
   * silently otherwise (the OOXML schema scopes `<c:gapWidth>`
   * exclusively to `<c:upDownBars>`, so there is no slot for it when
   * the parent element is not emitted).
   *
   * The grammar mirrors the other line-only overrides
   * ({@link upDownBars} / {@link showLineMarkers}) so the chart-level
   * line-bar knobs compose the same way at the call site.
   */
  upDownBarsGapWidth?: number | null
  /**
   * Override `<c:lineChart><c:marker val=".."/>` (the chart-level
   * line-marker visibility toggle).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `showLineMarkers`. `null` drops the inherited value so the writer
   * falls back to the Excel default (`<c:marker val="1"/>` — markers
   * shown). A `boolean` replaces it — `true` keeps markers on (matches
   * the default), `false` flips the chart-level gate off and emits
   * `<c:marker val="0"/>` so per-series marker definitions stop
   * rendering chart-wide.
   *
   * Only meaningful when the resolved chart type is `line` — the OOXML
   * schema places the chart-level `<c:marker>` (CT_Boolean) exclusively
   * on `CT_LineChart`. The field is silently dropped when the clone
   * targets any other family (so a line-template marker-off hint never
   * leaks into a column / pie / doughnut / area / scatter clone).
   *
   * Independent of any per-series marker overrides — this gate sits at
   * the chart level and decides whether markers paint at all; the
   * per-series block then picks the symbol / size / fill that paints
   * when the gate is open.
   */
  showLineMarkers?: boolean | null
  /**
   * Override `<c:style>` (the built-in chart style preset, 1–48).
   *
   * `undefined` (or omitted) inherits the source's parsed `style`.
   * `null` drops the inherited value so the writer skips the element
   * entirely — Excel falls back to its application default look. A
   * number replaces the preset; out-of-range / non-integer values are
   * dropped at the writer side rather than emit a token Excel would
   * reject.
   *
   * Useful when restyling a cloned chart to a different gallery
   * preset, or stripping a template's pinned style so the clone picks
   * up the host workbook's default. The grammar mirrors
   * `roundedCorners` / `plotVisOnly` so the chart-frame toggles
   * compose the same way at the call site.
   */
  style?: number | null
  /**
   * Override `<c:lang>` (the chart-space editing-locale hint).
   *
   * `undefined` (or omitted) inherits the source's parsed `lang`.
   * `null` drops the inherited value so the writer skips the element
   * entirely — Excel falls back to the host workbook's editing
   * language. A string replaces the locale; malformed culture names
   * are dropped at the writer side rather than emit a token Excel
   * would reject (`<c:lang>` is `xsd:language` per the OOXML schema,
   * the BCP-47 shape `[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*`, e.g.
   * `en-US`, `tr-TR`, `zh-Hant-TW`).
   *
   * Useful when restamping a templated chart for a different locale,
   * or stripping a template's pinned `en-US` so a translated
   * dashboard inherits the host workbook's locale. The grammar
   * mirrors `style` so the chart-space toggles compose the same way
   * at the call site.
   */
  lang?: string | null
  /**
   * Override `<c:date1904>` (the chart-space date-system toggle).
   *
   * `undefined` (or omitted) inherits the source's parsed `date1904`.
   * `null` drops the inherited value so the writer skips the element
   * entirely — Excel falls back to the host workbook's date system.
   * `true` pins the chart to the 1904 base (Excel for Mac's legacy
   * epoch) and `false` collapses to absence on the writer side
   * because `<c:date1904 val="0"/>` is the OOXML default and the
   * writer follows the minimal-shape contract every other chart-space
   * toggle uses.
   *
   * Useful when restamping a chart from a 1904-based template into a
   * 1900-based workbook (or vice versa) — pinning the field keeps the
   * chart's date references anchored to the source's epoch even after
   * the host changes. The grammar mirrors `roundedCorners` /
   * `plotVisOnly` so the chart-space toggles compose the same way at
   * the call site.
   */
  date1904?: boolean | null
  /**
   * Override `<c:plotArea><c:dTable>` (the data-table beneath the plot
   * area).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * {@link Chart.dataTable}. `null` drops the inherited block so the
   * writer skips the element entirely — Excel renders no data table.
   * `false` is equivalent to `null` (suppression). `true` pins every
   * border / outline / key flag to its OOXML default `true`. A
   * {@link ChartDataTable} object replaces the block wholesale (no
   * per-field merge; pass every flag you want preserved). Each
   * unspecified boolean flag inside the object falls back to `true` at
   * the writer side because every `<c:dTable>` boolean child is
   * required on `CT_DTable` and Excel emits all four. The optional
   * {@link ChartDataTable.fontSize} / {@link ChartDataTable.fontColor}
   * / {@link ChartDataTable.bold} typography pins survive the
   * wholesale-replace path along with the four boolean toggles, so a
   * clone that inherits a templated data-table carries the typography
   * forward unchanged.
   *
   * Only meaningful when the resolved chart type has axes — `bar`,
   * `column`, `line`, `area`, `scatter`. The field is silently dropped
   * when the clone targets `pie` / `doughnut` because the OOXML schema
   * places `<c:dTable>` inside `<c:plotArea>` alongside the axes; pie /
   * doughnut have no axes and no slot for the element.
   */
  dataTable?: ChartDataTable | boolean | null
  /**
   * Override `<c:chartSpace><c:protection>` (the chart-space
   * protection block).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * {@link Chart.protection}. `null` drops the inherited block so the
   * writer skips the element entirely — Excel applies no chart-level
   * protection. `false` is equivalent to `null` (suppression). `true`
   * pins every flag to its OOXML default `false` so the writer emits
   * the bare `<c:protection>` shell. A {@link ChartProtection} object
   * replaces the block wholesale (no per-field merge; pass every flag
   * you want preserved). Each unspecified flag inside the object falls
   * back to `false` at the writer side — `<c:protection>` accepts
   * every child as optional and Excel treats a missing child as the
   * unlocked default.
   *
   * Applies to every chart family — `<c:protection>` lives on
   * `<c:chartSpace>` (not inside `<c:plotArea>`), so the element has
   * a slot on pie / doughnut charts too. The grammar mirrors
   * {@link CloneChartOptions.dataTable} so the chart-level block
   * toggles compose the same way at the call site.
   */
  protection?: ChartProtection | boolean | null
  /**
   * Override `<c:chart><c:view3D>` (the 3-D rotation / perspective
   * block).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * {@link Chart.view3D}. `null` drops the inherited block so the
   * writer skips the element entirely — Excel falls back to its
   * per-family default rotation / perspective. A {@link ChartView3D}
   * object replaces the inherited block wholesale (no per-field merge;
   * pass every field you want preserved). Pass an empty object (`{}`)
   * to declare a bare `<c:view3D/>` shell — useful for round-trip
   * parity with templates that author the element with no children
   * pinned. Each unspecified field falls back to absence at the writer
   * side because every CT_View3D child is independently optional and
   * Excel treats a missing child as the per-family default.
   *
   * Applies to every chart family — `<c:view3D>` lives on `<c:chart>`
   * (between `<c:autoTitleDeleted>` and `<c:plotArea>`), so the OOXML
   * schema accepts the element on both 2D and 3D families. The toggle
   * is only meaningful on 3D families (`bar3D`, `line3D`, `pie3D`,
   * `area3D`, `surface3D`), but the writer carries a templated value
   * through every clone so a 3D template chart round-trips losslessly.
   * The grammar mirrors {@link CloneChartOptions.protection} so the
   * chart-level block toggles compose the same way at the call site.
   */
  view3D?: ChartView3D | null
  /**
   * Override `<c:chart><c:floor><c:thickness val="N"/></c:floor>`
   * (the 3-D floor extrusion thickness on `CT_Surface`, ECMA-376
   * Part 1, §21.2.2.69).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * {@link Chart.floorThickness}. `null` drops the inherited value so
   * the writer skips `<c:floor>` entirely — Excel falls back to its
   * per-family floor default (no extrusion). A `number` replaces it —
   * pass any value in the inclusive `1..100` band Excel's "Format
   * Floor -> Floor -> Thickness" pane exposes; out-of-range, `0`, or
   * non-finite values fall through to absence at write time rather
   * than emit a token Excel rejects.
   *
   * Applies to every chart family — `<c:floor>` lives on `<c:chart>`
   * (between `<c:view3D>` and `<c:plotArea>`), so the OOXML schema
   * accepts the element on both 2D and 3D families. The toggle is
   * only meaningful on 3D families (`bar3D`, `line3D`, `pie3D`,
   * `area3D`, `surface3D`), but the writer carries a templated value
   * through every clone so a 3D template chart round-trips losslessly.
   * The grammar mirrors {@link CloneChartOptions.upDownBarsGapWidth}
   * so the chart-level numeric knobs compose the same way at the call
   * site.
   */
  floorThickness?: number | null
  /**
   * Override `<c:chart><c:sideWall><c:thickness val="N"/></c:sideWall>`
   * (the 3-D side-wall extrusion thickness on `CT_Surface`, ECMA-376
   * Part 1, §21.2.2.187).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * {@link Chart.sideWallThickness}. `null` drops the inherited value
   * so the writer skips `<c:sideWall>` entirely — Excel falls back to
   * its per-family side-wall default (no extrusion). A `number`
   * replaces it — pass any value in the inclusive `1..100` band
   * Excel's "Format Side Wall -> Side Wall -> Thickness" pane
   * exposes; out-of-range, `0`, or non-finite values fall through to
   * absence at write time rather than emit a token Excel rejects.
   *
   * Applies to every chart family — `<c:sideWall>` lives on
   * `<c:chart>` (between `<c:floor>` and `<c:backWall>` /
   * `<c:plotArea>`), so the OOXML schema accepts the element on both
   * 2D and 3D families. The toggle is only meaningful on 3D families
   * (`bar3D`, `line3D`, `pie3D`, `area3D`, `surface3D`), but the
   * writer carries a templated value through every clone so a 3D
   * template chart round-trips losslessly. The grammar mirrors
   * {@link CloneChartOptions.upDownBarsGapWidth} so the chart-level
   * numeric knobs compose the same way at the call site.
   */
  sideWallThickness?: number | null
  /**
   * Override `<c:chart><c:backWall><c:thickness val="N"/></c:backWall>`
   * (the 3-D back-wall extrusion thickness on `CT_Surface`, ECMA-376
   * Part 1, §21.2.2.31).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * {@link Chart.backWallThickness}. `null` drops the inherited value
   * so the writer skips `<c:backWall>` entirely — Excel falls back to
   * its per-family back-wall default (no extrusion). A `number`
   * replaces it — pass any value in the inclusive `1..100` band
   * Excel's "Format Back Wall -> Back Wall -> Thickness" pane exposes;
   * out-of-range, `0`, or non-finite values fall through to absence at
   * write time rather than emit a token Excel rejects.
   *
   * Applies to every chart family — `<c:backWall>` lives on `<c:chart>`
   * (between `<c:sideWall>` and `<c:plotArea>`), so the OOXML schema
   * accepts the element on both 2D and 3D families. The toggle is only
   * meaningful on 3D families (`bar3D`, `line3D`, `pie3D`, `area3D`,
   * `surface3D`), but the writer carries a templated value through
   * every clone so a 3D template chart round-trips losslessly. The
   * grammar mirrors {@link CloneChartOptions.floorThickness} so the
   * chart-level numeric knobs compose the same way at the call site.
   */
  backWallThickness?: number | null
  /**
   * Override `<c:scatterStyle>` (the chart-level XY-scatter preset).
   *
   * `undefined` (or omitted) inherits the source's parsed
   * `scatterStyle`. `null` drops the inherited value so the writer
   * falls back to its `"lineMarker"` default. A {@link ChartScatterStyle}
   * value replaces it — useful when a smoothed-line scatter template
   * should clone as a marker-only or straight-line variant.
   *
   * Only meaningful when the resolved chart type is `scatter`; the
   * field is silently dropped when the clone targets any other family
   * since the OOXML schema places `<c:scatterStyle>` exclusively on
   * `<c:scatterChart>`.
   */
  scatterStyle?: ChartScatterStyle | null
  /**
   * Per-axis overrides. Each field accepts a value to replace the
   * source's, or `null` to drop the source value (the cloned chart
   * will render without that axis label / gridline even if the
   * template carried one). Omit a field to inherit the source.
   *
   * Ignored when the resolved chart type is `pie` or `doughnut` since
   * neither has axes; the writer drops the entire `axes` object in
   * those cases.
   */
  axes?: {
    x?: AxisFormattingOverrides & {
      title?: string | null
      gridlines?: ChartAxisGridlines | null
      scale?: ChartAxisScale | null
      numberFormat?: ChartAxisNumberFormat | null
      /**
       * Override the major tick-mark style. `undefined` (or omitted)
       * inherits the source axis' parsed value; `null` drops it (the
       * writer falls back to the OOXML default `"out"`); a value
       * replaces it.
       */
      majorTickMark?: ChartAxisTickMark | null
      /**
       * Override the minor tick-mark style. `undefined` (or omitted)
       * inherits the source axis' parsed value; `null` drops it (the
       * writer falls back to the OOXML default `"none"`); a value
       * replaces it.
       */
      minorTickMark?: ChartAxisTickMark | null
      /**
       * Override the tick-label position. `undefined` (or omitted)
       * inherits the source axis' parsed value; `null` drops it (the
       * writer falls back to the OOXML default `"nextTo"`); a value
       * replaces it.
       */
      tickLblPos?: ChartAxisTickLabelPosition | null
      /**
       * Override the reverse-axis flag. `undefined` (or omitted)
       * inherits the source axis' parsed value; `null` drops it (the
       * writer falls back to the OOXML default `"minMax"` — forward
       * orientation); `true` reverses, `false` forces forward.
       */
      reverse?: boolean | null
      /**
       * Override `SheetChart.axes.x.tickLblSkip`. `undefined` (or
       * omitted) inherits the source axis's skip; `null` drops the
       * inherited value (Excel falls back to showing every label); a
       * positive integer replaces it. Only meaningful for resolved
       * chart types whose X axis is `<c:catAx>` (bar / column / line
       * / area); silently dropped on scatter and pie / doughnut.
       */
      tickLblSkip?: number | null
      /**
       * Override `SheetChart.axes.x.tickMarkSkip`. Same grammar and
       * scope rules as {@link tickLblSkip}.
       */
      tickMarkSkip?: number | null
      /**
       * Override `SheetChart.axes.x.lblOffset`. `undefined` (or
       * omitted) inherits the source axis's label offset; `null`
       * drops the inherited value (the writer falls back to Excel's
       * default `100`); a number in the `0..1000` band replaces it.
       * Only meaningful for resolved chart types whose X axis is
       * `<c:catAx>` (bar / column / line / area); silently dropped
       * on scatter and pie / doughnut.
       */
      lblOffset?: number | null
      /**
       * Override `SheetChart.axes.x.lblAlgn`. `undefined` (or
       * omitted) inherits the source axis's label alignment; `null`
       * drops the inherited value (the writer falls back to Excel's
       * default `"ctr"`); a {@link ChartAxisLabelAlign} token replaces
       * it. Unknown tokens collapse to `undefined` rather than
       * fabricate a value the writer would never emit. Only
       * meaningful for resolved chart types whose X axis is
       * `<c:catAx>` (bar / column / line / area); silently dropped
       * on scatter and pie / doughnut.
       */
      lblAlgn?: ChartAxisLabelAlign | null
      /**
       * Override `SheetChart.axes.x.noMultiLvlLbl`. `undefined` (or
       * omitted) inherits the source axis's flag; `null` drops the
       * inherited value (the writer falls back to the OOXML `false`
       * default — multi-level labels enabled); a `boolean` replaces
       * it. Only meaningful for resolved chart types whose X axis is
       * `<c:catAx>` (bar / column / line / area); silently dropped on
       * scatter and pie / doughnut.
       */
      noMultiLvlLbl?: boolean | null
      /**
       * Override `SheetChart.axes.x.auto`. `undefined` (or omitted)
       * inherits the source axis's flag; `null` drops the inherited
       * value (the writer falls back to the OOXML `true` default —
       * Excel auto-detects whether to render the axis as a date or
       * category axis); a `boolean` replaces it. Only `false` actually
       * surfaces on the cloned `SheetChart` (the writer treats `true`
       * and absence identically — both produce `<c:auto val="1"/>`),
       * so an override of `true` collapses to `undefined`.
       *
       * Only meaningful for resolved chart types whose X axis is
       * `<c:catAx>` (bar / column / line / area); silently dropped on
       * scatter and pie / doughnut.
       */
      auto?: boolean | null
      /**
       * Override `SheetChart.axes.x.hidden`. `undefined` (or omitted)
       * inherits the source axis's flag; `null` drops the inherited
       * value (the writer falls back to the OOXML `false` default —
       * axis visible); a `boolean` replaces it. Useful when porting a
       * "hide axis" template to a chart that should reveal its axis,
       * or vice versa.
       *
       * Silently dropped when the resolved chart type is `pie` /
       * `doughnut` since neither has axes.
       */
      hidden?: boolean | null
      /**
       * Override `SheetChart.axes.x.crosses`. `undefined` (or omitted)
       * inherits the source axis's semantic crossing pin; `null` drops
       * the inherited value (the writer falls back to the OOXML default
       * `"autoZero"`); a {@link ChartAxisCrosses} token replaces it.
       *
       * Mutually exclusive with {@link crossesAt} — when both are set
       * (here or on the source chart) the writer favours `crossesAt`,
       * mirroring how the OOXML schema places the two elements in an
       * XSD choice. Silently dropped on `pie` / `doughnut` charts since
       * neither has axes.
       */
      crosses?: ChartAxisCrosses | null
      /**
       * Override `SheetChart.axes.x.crossesAt`. `undefined` (or omitted)
       * inherits the source axis's numeric crossing pin; `null` drops
       * the inherited value (the writer falls back to the semantic
       * crossing pin from {@link crosses}, or to the OOXML default
       * `"autoZero"`); a finite number replaces it. `0` is preserved —
       * it is a valid pin, distinct from the `"autoZero"` default.
       *
       * When set, takes precedence over {@link crosses} because the
       * OOXML schema places `<c:crosses>` and `<c:crossesAt>` in an XSD
       * choice — only one may legally appear at a time.
       */
      crossesAt?: number | null
      /**
       * Override `SheetChart.axes.x.dispUnits`. `undefined` (or omitted)
       * inherits the source axis's parsed display-unit preset; `null`
       * drops the inherited value (the writer leaves Excel's default
       * "no display unit" state untouched); a {@link ChartAxisDispUnit}
       * shorthand or a {@link ChartAxisDispUnits} object replaces it.
       *
       * `<c:dispUnits>` lives exclusively on `<c:valAx>` per the OOXML
       * schema, so the override only takes effect when the resolved
       * chart type routes the X axis through `<c:valAx>` — that is the
       * scatter family. Bar / column / line / area route the X axis
       * through `<c:catAx>` (which rejects `<c:dispUnits>`); the
       * resolver collapses the field to `undefined` on those families
       * so a stale hint never leaks into the writer. Pie / doughnut
       * have no axes at all.
       */
      dispUnits?: ChartAxisDispUnits | ChartAxisDispUnit | null
      /**
       * Override `SheetChart.axes.x.crossBetween`. `undefined` (or
       * omitted) inherits the source axis's parsed cross-between mode;
       * `null` drops the inherited value (the writer falls back to the
       * per-family default each axis builder pins today); a
       * {@link ChartAxisCrossBetween} token replaces it.
       *
       * `<c:crossBetween>` lives exclusively on `<c:valAx>` per the
       * OOXML schema, so the override only takes effect when the
       * resolved chart type routes the X axis through `<c:valAx>` —
       * that is the scatter family. Bar / column / line / area route
       * the X axis through `<c:catAx>` (which rejects
       * `<c:crossBetween>`); the resolver collapses the field to
       * `undefined` on those families so a stale hint never leaks into
       * the writer. Pie / doughnut have no axes at all.
       */
      crossBetween?: ChartAxisCrossBetween | null
    }
    y?: AxisFormattingOverrides & {
      title?: string | null
      gridlines?: ChartAxisGridlines | null
      scale?: ChartAxisScale | null
      numberFormat?: ChartAxisNumberFormat | null
      /** See {@link CloneChartOptions.axes.x.majorTickMark}. */
      majorTickMark?: ChartAxisTickMark | null
      /** See {@link CloneChartOptions.axes.x.minorTickMark}. */
      minorTickMark?: ChartAxisTickMark | null
      /** See {@link CloneChartOptions.axes.x.tickLblPos}. */
      tickLblPos?: ChartAxisTickLabelPosition | null
      /** See {@link CloneChartOptions.axes.x.hidden}. */
      hidden?: boolean | null
      /** See {@link CloneChartOptions.axes.x.reverse}. */
      reverse?: boolean | null
      /** See {@link CloneChartOptions.axes.x.crosses}. */
      crosses?: ChartAxisCrosses | null
      /** See {@link CloneChartOptions.axes.x.crossesAt}. */
      crossesAt?: number | null
      /**
       * Override `SheetChart.axes.y.dispUnits`. Same `undefined` /
       * `null` / replace grammar as
       * {@link CloneChartOptions.axes.x.dispUnits}.
       *
       * The Y axis is a value axis on every chart family that has axes
       * — bar / column / line / area / scatter — so the override
       * always takes effect on those families. Pie / doughnut have no
       * axes at all and the resolver collapses the field to `undefined`
       * on those types.
       */
      dispUnits?: ChartAxisDispUnits | ChartAxisDispUnit | null
      /**
       * Override `SheetChart.axes.y.crossBetween`. Same `undefined`
       * (inherit) / `null` (drop) / replace grammar as
       * {@link CloneChartOptions.axes.x.crossBetween}.
       *
       * The Y axis is a value axis on every chart family that has axes
       * — bar / column / line / area / scatter — so the override always
       * takes effect on those families. Pie / doughnut have no axes at
       * all and the resolver collapses the field to `undefined` on
       * those types.
       */
      crossBetween?: ChartAxisCrossBetween | null
    }
  }
}

/**
 * Convert a parsed {@link Chart} into a {@link SheetChart} ready for
 * `writeXlsx`. Series formula references (`valuesRef`, `categoriesRef`)
 * become `values` / `categories` on the new chart; per-series colors
 * carry over.
 *
 * @throws {Error} when the source chart kinds cannot be authored on
 *   the write side and no `options.type` override is provided.
 * @throws {Error} when a non-overridden series has no `valuesRef` —
 *   `SheetChart.series[].values` is mandatory.
 *
 * @example
 * ```ts
 * import { parseChart, cloneChart } from "hucre";
 *
 * const source = parseChart(templateChartXml)!;
 * const clone = cloneChart(source, {
 *   anchor: { from: { row: 14, col: 0 } },
 *   title: "Revenue",
 *   seriesOverrides: [{ values: "Dashboard!$B$2:$B$13", color: "1070CA" }],
 * });
 * ```
 */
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
  const barGrouping = options.barGrouping !== undefined ? options.barGrouping : source.barGrouping
  if (barGrouping !== undefined && (type === "bar" || type === "column")) {
    out.barGrouping = barGrouping
  }
  if (type === "bar" || type === "column") {
    const gapWidth = options.gapWidth !== undefined ? options.gapWidth : source.gapWidth
    if (gapWidth !== undefined) out.gapWidth = gapWidth
    const overlap = options.overlap !== undefined ? options.overlap : source.overlap
    if (overlap !== undefined) out.overlap = overlap
  }
  const lineGrouping =
    options.lineGrouping !== undefined ? options.lineGrouping : source.lineGrouping
  if (lineGrouping !== undefined && type === "line") {
    out.lineGrouping = lineGrouping
  }
  const areaGrouping =
    options.areaGrouping !== undefined ? options.areaGrouping : source.areaGrouping
  if (areaGrouping !== undefined && type === "area") {
    out.areaGrouping = areaGrouping
  }
  if (type === "line" || type === "area") {
    const dropLines = resolveCloneDropLines(source.dropLines, options.dropLines)
    if (dropLines !== undefined) out.dropLines = dropLines
  }
  if (type === "line") {
    const hiLowLines = resolveCloneHiLowLines(source.hiLowLines, options.hiLowLines)
    if (hiLowLines !== undefined) out.hiLowLines = hiLowLines
  }
  if (type === "bar" || type === "column") {
    const serLines = resolveCloneSerLines(source.serLines, options.serLines)
    if (serLines !== undefined) out.serLines = serLines
  }
  if (type === "doughnut") {
    const holeSize = options.holeSize !== undefined ? options.holeSize : source.holeSize
    if (holeSize !== undefined) out.holeSize = holeSize
  }
  if (type === "pie" || type === "doughnut") {
    const firstSliceAng =
      options.firstSliceAng !== undefined ? options.firstSliceAng : source.firstSliceAng
    if (firstSliceAng !== undefined) out.firstSliceAng = firstSliceAng
  }
  if (options.showTitle !== undefined) out.showTitle = options.showTitle
  const altText = options.altText !== undefined ? options.altText : source.altText
  if (altText !== undefined) out.altText = altText
  const frameTitle = options.frameTitle !== undefined ? options.frameTitle : source.frameTitle
  if (frameTitle !== undefined) out.frameTitle = frameTitle
  const titleRendered = (out.showTitle ?? Boolean(out.title)) && out.title !== undefined
  if (titleRendered) cloneTitleStyle(source, options, out, "title")
  const resolvedAutoTitleDeleted = resolveCloneAutoTitleDeleted(
    source.autoTitleDeleted,
    options.autoTitleDeleted,
  )
  if (resolvedAutoTitleDeleted !== undefined) out.autoTitleDeleted = resolvedAutoTitleDeleted
  const resolvedDataLabels = resolveChartDataLabels(source.dataLabels, options.dataLabels)
  if (resolvedDataLabels !== undefined) out.dataLabels = resolvedDataLabels
  const resolvedDispBlanks = resolveCloneDispBlanksAs(source.dispBlanksAs, options.dispBlanksAs)
  if (resolvedDispBlanks !== undefined) out.dispBlanksAs = resolvedDispBlanks
  const resolvedVaryColors = resolveCloneVaryColors(source.varyColors, options.varyColors)
  if (resolvedVaryColors !== undefined) out.varyColors = resolvedVaryColors
  const resolvedPlotVisOnly = resolveClonePlotVisOnly(source.plotVisOnly, options.plotVisOnly)
  if (resolvedPlotVisOnly !== undefined) out.plotVisOnly = resolvedPlotVisOnly
  const resolvedShowDLblsOverMax = resolveCloneShowDLblsOverMax(
    source.showDLblsOverMax,
    options.showDLblsOverMax,
  )
  if (resolvedShowDLblsOverMax !== undefined) out.showDLblsOverMax = resolvedShowDLblsOverMax
  const resolvedRoundedCorners = resolveCloneRoundedCorners(
    source.roundedCorners,
    options.roundedCorners,
  )
  if (resolvedRoundedCorners !== undefined) out.roundedCorners = resolvedRoundedCorners
  const resolvedStyle = resolveCloneStyle(source.style, options.style)
  if (resolvedStyle !== undefined) out.style = resolvedStyle
  const resolvedLang = resolveCloneLang(source.lang, options.lang)
  if (resolvedLang !== undefined) out.lang = resolvedLang
  const resolvedDate1904 = resolveCloneDate1904(source.date1904, options.date1904)
  if (resolvedDate1904 !== undefined) out.date1904 = resolvedDate1904
  if (type !== "pie" && type !== "doughnut") {
    const resolvedDataTable = resolveCloneDataTable(source.dataTable, options.dataTable)
    if (resolvedDataTable !== undefined) out.dataTable = resolvedDataTable
  }
  const resolvedProtection = resolveCloneProtection(source.protection, options.protection)
  if (resolvedProtection !== undefined) out.protection = resolvedProtection
  const resolvedView3D = resolveView3D(source.view3D, options.view3D)
  if (resolvedView3D !== undefined) out.view3D = resolvedView3D
  for (const wall of WALLS) {
    const key = `${wall}Thickness` as const
    setDefined(out, key, applyOverride(source[key], options[key]))
  }
  if (type === "scatter") {
    const resolvedScatterStyle = resolveCloneScatterStyle(source.scatterStyle, options.scatterStyle)
    if (resolvedScatterStyle !== undefined) out.scatterStyle = resolvedScatterStyle
  }
  if (type === "line") {
    const resolvedUpDownBars = resolveCloneUpDownBars(source.upDownBars, options.upDownBars)
    if (resolvedUpDownBars !== undefined) out.upDownBars = resolvedUpDownBars
    if (resolvedUpDownBars === true) {
      const resolvedUpDownBarsGapWidth = resolveCloneUpDownBarsGapWidth(
        source.upDownBarsGapWidth,
        options.upDownBarsGapWidth,
      )
      if (resolvedUpDownBarsGapWidth !== undefined) {
        out.upDownBarsGapWidth = resolvedUpDownBarsGapWidth
      }
    }
  }
  if (type === "line") {
    const resolvedShowLineMarkers = resolveShowLineMarkers(
      source.showLineMarkers,
      options.showLineMarkers,
    )
    if (resolvedShowLineMarkers !== undefined) out.showLineMarkers = resolvedShowLineMarkers
  }
  if (type !== "pie" && type !== "doughnut") {
    const axes = resolveAxes(source.axes, options.axes, type)
    if (axes !== undefined) out.axes = axes
  }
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
