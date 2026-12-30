/**
 * Chart kinds supported by {@link writeXlsx} when authoring charts via
 * {@link WriteSheet.charts}. Covers the most common chart families —
 * bar/column, line, pie, doughnut, scatter, and area.
 *
 * Distinct from the read-side {@link ChartKind} (which mirrors the
 * full set of OOXML chart-type element local names) — the write side
 * exposes only the kinds the chart author can emit today.
 */
export type WriteChartKind = "bar" | "column" | "line" | "pie" | "doughnut" | "scatter" | "area"

/**
 * Where a data label is placed relative to its data point.
 *
 * Mirrors the OOXML `c:dLblPos` value space. Not every chart kind
 * accepts every position — Excel will silently fall back to a sensible
 * default when an invalid combination is requested:
 *
 * - **Bar / column**: `"ctr"`, `"inEnd"`, `"inBase"`, `"outEnd"` (clustered) or `"ctr"`, `"inEnd"`, `"inBase"` (stacked).
 * - **Line / area / scatter**: `"t"`, `"b"`, `"l"`, `"r"`, `"ctr"`.
 * - **Pie / doughnut**: `"ctr"`, `"inEnd"`, `"outEnd"`, `"bestFit"`.
 */
export type ChartDataLabelPosition =
  | "t"
  | "b"
  | "l"
  | "r"
  | "ctr"
  | "inEnd"
  | "inBase"
  | "outEnd"
  | "bestFit"

export type DataFormatting = {
  /** Font size in points, rounded to the nearest half point. Values outside 1 to 400 pt after rounding are omitted. */
  fontSize?: number
  /** Text color as RGB or a theme reference. Omit to use the theme default. */
  fontColor?: ChartColor
  /** Bold text. Explicit false is retained for data tables and omitted on read for data labels. */
  bold?: boolean
  /** Italic text. Explicit false is retained for data tables and omitted on read for data labels. */
  italic?: boolean
  /** Single underline. Explicit false is retained for data tables and omitted on read for data labels. */
  underline?: boolean
  /** Single strikethrough. Only `sngStrike` reads as true. False omits the attribute. */
  strikethrough?: boolean
  /** Latin typeface. Leading and trailing whitespace is trimmed. Empty names are omitted. */
  fontFamily?: string
  /** Solid fill as RGB or a theme reference. Omit for automatic fill. */
  fillColor?: ChartColor
  /** Line color as RGB or a theme reference, independent of the fill and line width. */
  borderColor?: ChartColor
  /** Line width in points, rounded to quarter points and clamped to 0.25 to 13.5 pt. Nonpositive XML widths are ignored. */
  borderWidth?: number
  /** Line dash preset. The default `solid` is omitted. */
  borderDash?: ChartBorderDash
  /** Line cap. The default `flat` is omitted. */
  borderCap?: ChartLineCap
  /** Compound line style. The default `sng` is omitted. */
  borderCompound?: ChartLineCompound
}

export type ChartFormatting = {
  /** Draw the legend over the plot area. False reserves separate space and is omitted on read. */
  legendOverlay?: boolean
  /** Legend entries by zero-based series index. On duplicate indices the reader keeps the first and the writer keeps the last. */
  legendEntries?: ChartLegendEntry[]
  /** Legend font size in points, rounded to the nearest half point. Values outside 1 to 400 pt after rounding are omitted. */
  legendFontSize?: number
  /** Legend bold text. False is written explicitly and omitted on read. */
  legendBold?: boolean
  /** Legend italic text. False is written explicitly and omitted on read. */
  legendItalic?: boolean
  /** Legend single underline. False is written explicitly and omitted on read. */
  legendUnderline?: boolean
  /** Legend single strikethrough. Only `sngStrike` reads as true. False omits the attribute. */
  legendStrikethrough?: boolean
  /** Legend text color as RGB or a theme reference. Omit to use the theme default. */
  legendFontColor?: ChartColor
  /** Legend Latin typeface. Leading and trailing whitespace is trimmed. Empty names are omitted. */
  legendFontFamily?: string
  /** Legend manual position and size as fractions of the chart. Invalid coordinates are ignored independently. */
  legendLayout?: ChartManualLayout
  /** Legend solid fill as RGB or a theme reference. Omit for automatic fill. */
  legendFillColor?: ChartColor
  /** Legend line color as RGB or a theme reference, independent of the fill and line width. */
  legendBorderColor?: ChartColor
  /** Legend line width in points, rounded to quarter points and clamped to 0.25 to 13.5 pt. Nonpositive XML widths are ignored. */
  legendBorderWidth?: number
  /** Legend line dash preset. The default `solid` is omitted. */
  legendBorderDash?: ChartBorderDash
  /** Legend line cap. The default `flat` is omitted. */
  legendBorderCap?: ChartLineCap
  /** Legend compound line style. The default `sng` is omitted. */
  legendBorderCompound?: ChartLineCompound
  /** Plot area manual position and size as fractions of the chart. Invalid coordinates are ignored independently. */
  plotAreaLayout?: ChartManualLayout
  /** Plot area solid fill as RGB or a theme reference. Omit for automatic fill. */
  plotAreaFillColor?: ChartColor
  /** Plot area line color as RGB or a theme reference, independent of the fill and line width. */
  plotAreaBorderColor?: ChartColor
  /** Plot area line width in points, rounded to quarter points and clamped to 0.25 to 13.5 pt. Nonpositive XML widths are ignored. */
  plotAreaBorderWidth?: number
  /** Plot area line dash preset. The default `solid` is omitted. */
  plotAreaBorderDash?: ChartBorderDash
  /** Plot area line cap. The default `flat` is omitted. */
  plotAreaBorderCap?: ChartLineCap
  /** Plot area compound line style. The default `sng` is omitted. */
  plotAreaBorderCompound?: ChartLineCompound
  /** Chart frame solid fill as RGB or a theme reference. Omit for automatic fill. */
  chartSpaceFillColor?: ChartColor
  /** Chart frame line color as RGB or a theme reference, independent of the fill and line width. */
  chartSpaceBorderColor?: ChartColor
  /** Chart frame line width in points, rounded to quarter points and clamped to 0.25 to 13.5 pt. Nonpositive XML widths are ignored. */
  chartSpaceBorderWidth?: number
  /** Chart frame line dash preset. The default `solid` is omitted. */
  chartSpaceBorderDash?: ChartBorderDash
  /** Chart frame line cap. The default `flat` is omitted. */
  chartSpaceBorderCap?: ChartLineCap
  /** Chart frame compound line style. The default `sng` is omitted. */
  chartSpaceBorderCompound?: ChartLineCompound
  /** Draw the title over the plot area. False reserves separate space and is omitted on read. */
  titleOverlay?: boolean
  /** Chart title rotation in whole degrees, clamped to -90 to 90. Zero is omitted on read. */
  titleRotation?: number
  /** Chart title font size in points, rounded to the nearest half point. Values outside 1 to 400 pt after rounding are omitted. The writer defaults to 14 pt. */
  titleFontSize?: number
  /** Chart title bold text. Only true is reported on read. */
  titleBold?: boolean
  /** Chart title italic text. Only true is reported on read. */
  titleItalic?: boolean
  /** Chart title text color as RGB or a theme reference. Omit to use the theme default. */
  titleColor?: ChartColor
  /** Chart title single strikethrough. Only `sngStrike` reads as true. False omits the attribute. */
  titleStrike?: boolean
  /** Chart title single underline. Only true is reported on read. */
  titleUnderline?: boolean
  /** Chart title Latin typeface. Leading and trailing whitespace is trimmed. Empty names are omitted. */
  titleFontFamily?: string
  /** Chart title manual position and size as fractions of the chart. Invalid coordinates are ignored independently. */
  titleLayout?: ChartManualLayout
  /** Chart title solid fill as RGB or a theme reference. Omit for automatic fill. */
  titleFillColor?: ChartColor
  /** Chart title line color as RGB or a theme reference, independent of the fill and line width. */
  titleBorderColor?: ChartColor
  /** Chart title line width in points, rounded to quarter points and clamped to 0.25 to 13.5 pt. Nonpositive XML widths are ignored. */
  titleBorderWidth?: number
  /** Chart title line dash preset. The default `solid` is omitted. */
  titleBorderDash?: ChartBorderDash
  /** Chart title line cap. The default `flat` is omitted. */
  titleBorderCap?: ChartLineCap
  /** Chart title compound line style. The default `sng` is omitted. */
  titleBorderCompound?: ChartLineCompound
}

export type AxisFormatting = {
  /** Axis title rotation in whole degrees, clamped to -90 to 90. Zero is omitted on read. */
  axisTitleRotation?: number
  /** Axis title font size in points, rounded to the nearest half point. Values outside 1 to 400 pt after rounding are omitted. The writer defaults to 10 pt. */
  axisTitleFontSize?: number
  /** Axis title bold text. Only true is reported on read. */
  axisTitleBold?: boolean
  /** Axis title italic text. Only true is reported on read. */
  axisTitleItalic?: boolean
  /** Axis title text color as RGB or a theme reference. Omit to use the theme default. */
  axisTitleColor?: ChartColor
  /** Axis title single strikethrough. Only `sngStrike` reads as true. False omits the attribute. */
  axisTitleStrike?: boolean
  /** Axis title single underline. Only true is reported on read. */
  axisTitleUnderline?: boolean
  /** Axis title Latin typeface. Leading and trailing whitespace is trimmed. Empty names are omitted. */
  axisTitleFontFamily?: string
  /** Draw the axis title over the plot area. False reserves separate space and is omitted on read. */
  axisTitleOverlay?: boolean
  /** Axis title manual position and size as fractions of the chart. Invalid coordinates are ignored independently. */
  axisTitleLayout?: ChartManualLayout
  /** Axis title solid fill as RGB or a theme reference. Omit for automatic fill. */
  axisTitleFillColor?: ChartColor
  /** Axis title line color as RGB or a theme reference, independent of the fill and line width. */
  axisTitleBorderColor?: ChartColor
  /** Axis title line width in points, rounded to quarter points and clamped to 0.25 to 13.5 pt. Nonpositive XML widths are ignored. */
  axisTitleBorderWidth?: number
  /** Axis title line dash preset. The default `solid` is omitted. */
  axisTitleBorderDash?: ChartBorderDash
  /** Axis title line cap. The default `flat` is omitted. */
  axisTitleBorderCap?: ChartLineCap
  /** Axis title compound line style. The default `sng` is omitted. */
  axisTitleBorderCompound?: ChartLineCompound
  /** Axis tick label rotation in whole degrees, clamped to -90 to 90. Zero is omitted on read. */
  labelRotation?: number
  /** Axis tick label font size in points, rounded to the nearest half point. Values outside 1 to 400 pt after rounding are omitted. */
  labelFontSize?: number
  /** Axis tick label bold text. False is written explicitly and omitted on read. */
  labelBold?: boolean
  /** Axis tick label italic text. False is written explicitly and omitted on read. */
  labelItalic?: boolean
  /** Axis tick label text color as RGB or a theme reference. Omit to use the theme default. */
  labelColor?: ChartColor
  /** Axis tick label single underline. Only true is reported on read. */
  labelUnderline?: boolean
  /** Axis tick label single strikethrough. Only `sngStrike` reads as true. False omits the attribute. */
  labelStrike?: boolean
  /** Axis tick label Latin typeface. Leading and trailing whitespace is trimmed. Empty names are omitted. */
  labelFontFamily?: string
}

export type FormattingOverrides<T> = { [K in keyof T]?: T[K] | null }

/**
 * Configuration for the small text annotations Excel paints next to
 * each data point. Maps to the OOXML `<c:dLbls>` element.
 *
 * Apply at the chart level via {@link SheetChart.dataLabels} to label
 * every series, or at the series level via
 * {@link ChartSeries.dataLabels} to override a single series. A
 * series-level `dataLabels` always wins over the chart-level default,
 * including when the value is `false` (which suppresses the labels for
 * that series alone).
 *
 * At least one of `showValue`, `showCategoryName`, `showSeriesName`,
 * or `showPercent` should be `true` for the labels to render anything
 * meaningful — Excel hides the label box when no toggle is on.
 */
export interface ChartDataLabels extends DataFormatting {
  /** Show the numeric value of each data point. */
  showValue?: boolean
  /** Show the category (X-axis) label. */
  showCategoryName?: boolean
  /** Show the series name. Useful with multi-series legends collapsed. */
  showSeriesName?: boolean
  /** Show the value as a percent of total. Pie / doughnut only. */
  showPercent?: boolean
  /**
   * Render the legend's color swatch (the small marker / bar Excel
   * paints in the chart legend) inline with each data label. Mirrors
   * Excel's "Format Data Labels -> Legend Key" checkbox.
   *
   * Maps to `<c:showLegendKey val=".."/>` inside `<c:dLbls>`. The OOXML
   * default is `false` (no legend key); set to `true` to repeat the
   * legend swatch alongside every label.
   */
  showLegendKey?: boolean
  /**
   * Where the label sits relative to its point. See
   * {@link ChartDataLabelPosition} for the valid set per chart kind.
   * Omit to let Excel pick a default (`outEnd` for bar/column,
   * `r` for line/scatter, `bestFit` for pie).
   */
  position?: ChartDataLabelPosition
  /**
   * Separator between concatenated label parts when more than one
   * `show*` toggle is on. Defaults to `", "`. Common alternatives:
   * `" "`, `"; "`, `"\n"` (newline).
   */
  separator?: string
  /**
   * Number format applied to the value rendered inside each data label.
   * Mirrors Excel's "Format Data Labels -> Number" panel — pinning a
   * `formatCode` such as `"0.00%"`, `"$#,##0.00"`, or `"#,##0"` lets a
   * dashboard chart show currency / percent labels without the source
   * cells carrying the format. Same shape as
   * {@link ChartAxisNumberFormat} so a single number-format helper can
   * thread through both the axis and the data-labels code paths.
   *
   * Maps to `<c:numFmt formatCode=".." sourceLinked=".."/>` inside
   * `<c:dLbls>`. The element sits right after `<c:dLbl>` (per the
   * `CT_DLbls` schema sequence — `dLbl* -> numFmt? -> spPr? -> txPr? ->
   * dLblPos? -> show*`). Omit to fall back to whatever Excel inherits
   * from the source cell formatting.
   */
  numberFormat?: ChartAxisNumberFormat
  /**
   * Render the leader lines that connect each data label back to its
   * pie / doughnut slice when Excel pushes a label outside the slice it
   * belongs to. Mirrors Excel's "Format Data Labels -> Label Options ->
   * Show Leader Lines" checkbox.
   *
   * Maps to `<c:showLeaderLines val=".."/>` inside `<c:dLbls>`, which
   * sits at the tail of the `EG_DLbls` group (after `<c:separator>`,
   * before `<c:extLst>`). The OOXML schema scopes the element to
   * pie / doughnut chart families exclusively (`EG_DLbls` for
   * `CT_PieChart` / `CT_DoughnutChart` only — bar / column / line /
   * area / scatter route through `EG_DLblsShared` which omits it). The
   * writer drops the field silently on every non-pie / non-doughnut
   * family to mirror Excel's reference serialization.
   *
   * The OOXML default is `true` (Excel paints leader lines on every
   * label that gets pushed outside its slice). Set to `false` to opt
   * out and render labels without the connecting lines.
   */
  showLeaderLines?: boolean
}

/**
 * Preset dash pattern for a chart series line stroke.
 *
 * Mirrors the OOXML `ST_PresetLineDashVal` enum exactly. Each value
 * names a stock pattern Excel paints without needing a custom dash
 * array. The Excel "Format Data Series → Line → Dash type" UI exposes
 * these stock patterns; Excel ignores any unrecognized value.
 */
export type ChartLineDashStyle =
  | "solid"
  | "dot"
  | "dash"
  | "lgDash"
  | "dashDot"
  | "lgDashDot"
  | "lgDashDotDot"
  | "sysDash"
  | "sysDot"
  | "sysDashDot"
  | "sysDashDotDot"

/**
 * Preset dash pattern for a chart-frame border stroke (plot-area /
 * legend / title / chart-space / axis-title / data-table / data-label
 * borders). Mirrors the OOXML `ST_PresetLineDashVal` enum exactly —
 * the same set of preset patterns the per-series
 * {@link ChartLineDashStyle} carries — but lands on `<c:spPr><a:ln>
 * <a:prstDash val="..">` for chart-frame borders.
 *
 * The OOXML default is `"solid"` (no `<a:prstDash>` child); the writer
 * omits the element when `"solid"` (or `undefined`) is passed so a
 * fresh chart matches Excel's reference shape byte-for-byte. Excel
 * ignores any unrecognized value.
 */
export type ChartBorderDash =
  | "solid"
  | "dash"
  | "dashDot"
  | "dot"
  | "lgDash"
  | "lgDashDot"
  | "lgDashDotDot"
  | "sysDash"
  | "sysDashDot"
  | "sysDashDotDot"
  | "sysDot"

/**
 * Per-series line stroke styling for line / scatter charts.
 *
 * Maps to the `<a:ln>` element nested inside `<c:ser><c:spPr>` — the
 * same wrapper that already carries the series fill color. Only
 * meaningful on `line` and `scatter` series; the field is silently
 * dropped on every other chart family at all three layers (read,
 * write, clone), since dashing and stroke width have no visible effect
 * on bar / pie / doughnut / area renderings.
 *
 * Every field is optional — a bare `{}` collapses to no stroke
 * configuration and leaves Excel's per-series default in place. Set
 * `dash: "solid"` to explicitly reset a template's dashed stroke back
 * to a continuous line.
 */
export interface ChartLineStroke {
  /**
   * Preset dash pattern. See {@link ChartLineDashStyle} for the
   * accepted set.
   */
  dash?: ChartLineDashStyle
  /**
   * Stroke width in points. Excel's UI exposes the 0.25 – 13.5 pt band;
   * the writer clamps anything outside that range and rounds to the
   * nearest quarter-point so a round-trip cannot drift. The OOXML
   * attribute is in EMU (1 pt = 12 700 EMU); the writer performs the
   * conversion and the reader inverts it. Non-finite values are
   * dropped so the writer can elide the attribute entirely.
   */
  width?: number
  /**
   * Line end-cap style. Maps to the `cap` attribute on `<a:ln>`
   * (CT_LineProperties, ECMA-376 Part 1, §20.1.2.3.24). Mirrors the
   * OOXML `ST_LineCap` enum. The OOXML default is `"flat"`; absence
   * and `"flat"` round-trip identically.
   */
  cap?: ChartLineCap
  /**
   * Line compound style. Maps to the `cmpd` attribute on `<a:ln>`
   * (CT_LineProperties). Mirrors the OOXML `ST_CompoundLine` enum.
   * The OOXML default is `"sng"`; absence and `"sng"` round-trip
   * identically.
   */
  compound?: ChartLineCompound
}

/**
 * Line end-cap style for a chart-frame stroke.
 *
 * Mirrors the OOXML `ST_LineCap` enum (ECMA-376 Part 1, §20.1.10.32):
 *
 * - `"rnd"`  — rounded cap.
 * - `"sq"`   — square cap (extends past the line end).
 * - `"flat"` — flat cap, ends precisely at the line end (default).
 */
export type ChartLineCap = "rnd" | "sq" | "flat"

/**
 * Line compound style for a chart-frame stroke.
 *
 * Mirrors the OOXML `ST_CompoundLine` enum (ECMA-376 Part 1, §20.1.10.15):
 *
 * - `"sng"`        — single line (default).
 * - `"dbl"`        — two parallel lines.
 * - `"thickThin"`  — a thick line followed by a thin line.
 * - `"thinThick"`  — a thin line followed by a thick line.
 * - `"tri"`        — three parallel lines.
 */
export type ChartLineCompound = "sng" | "dbl" | "thickThin" | "thinThick" | "tri"

/**
 * Theme color slot name. Mirrors the named slots in OOXML
 * `<a:schemeClr val="...">` (CT_SchemeColor, ECMA-376 Part 1,
 * §20.1.2.3.29). The first ten names map to the workbook theme's
 * `<a:clrScheme>` (background / text 1 + 2, the six accent colors,
 * hyperlink / followed-hyperlink); `phClr` is the placeholder color
 * used inside theme styles; `dk1` / `lt1` / `dk2` / `lt2` are the
 * lower-level alternates of `bg1` / `tx1` / `bg2` / `tx2` that some
 * authoring tools emit verbatim.
 */
export type ChartThemeColorName =
  | "bg1"
  | "tx1"
  | "bg2"
  | "tx2"
  | "accent1"
  | "accent2"
  | "accent3"
  | "accent4"
  | "accent5"
  | "accent6"
  | "hlink"
  | "folHlink"
  | "phClr"
  | "dk1"
  | "lt1"
  | "dk2"
  | "lt2"

/**
 * Theme color reference for a chart fill / line / typography slot.
 *
 * Mirrors the OOXML `<a:schemeClr val="...">` element with optional
 * luminance modulation, tint, shade, and alpha modifiers. Excel renders
 * the named theme slot through the workbook theme's `<a:clrScheme>` —
 * a parsed-then-written `ChartThemeColor` survives a round-trip
 * regardless of the workbook theme and tracks Excel's UI behavior of
 * preserving theme-anchored fills across theme switches.
 *
 * Each modifier child of `<a:schemeClr>` (`<a:lumMod>`, `<a:lumOff>`,
 * `<a:tint>`, `<a:shade>`, `<a:alpha>`) carries a `val` integer in the
 * 0..100000 band (or -100000..100000 for `tint`/`shade` per
 * `ST_FixedPercentage`); the writer emits each modifier only when the
 * corresponding field is set so absence and the OOXML defaults
 * (`100000` for `lumMod` / `alpha`, `0` for the rest) round-trip
 * identically.
 */
export interface ChartThemeColor {
  /** Theme color slot name. See {@link ChartThemeColorName}. */
  theme: ChartThemeColorName
  /**
   * Optional luminance modulation, integer 0..100000 (the OOXML
   * `ST_PositivePercentage` range, where `100000` represents 100% =
   * no change). Excel's UI exposes the value as a percentage in the
   * "More Colors" dialog.
   */
  lumMod?: number
  /**
   * Optional luminance offset, integer 0..100000 (the OOXML
   * `ST_PositivePercentage` range). Composes with `lumMod` to
   * produce Excel's "Lighter / Darker" theme color tints.
   */
  lumOff?: number
  /**
   * Optional tint amount, integer -100000..100000 (the OOXML
   * `ST_FixedPercentage` range). Lightens the color toward white at
   * positive values; the negative band collapses to no-op on emit per
   * the schema but is preserved through the round-trip.
   */
  tint?: number
  /**
   * Optional shade amount, integer -100000..100000 (the OOXML
   * `ST_FixedPercentage` range). Darkens the color toward black at
   * positive values.
   */
  shade?: number
  /**
   * Optional alpha amount, integer 0..100000 (the OOXML
   * `ST_PositivePercentage` range, where `100000` = fully opaque).
   * Excel's UI exposes the value as a transparency percentage in the
   * "More Colors" dialog.
   */
  alpha?: number
}

/**
 * Color reference for a chart fill / line / typography slot.
 *
 * - `string` — a literal sRGB triple (`<a:srgbClr val="RRGGBB"/>`).
 *   The reader normalizes to a 6-character uppercase hex form (no
 *   leading `#`) so a parsed value slots straight back into the writer
 *   without further processing.
 * - {@link ChartThemeColor} — a named theme color reference
 *   (`<a:schemeClr val="..."/>`) with optional luminance / tint /
 *   shade / alpha modifiers. Mirrors Excel's "Theme Colors" picker.
 *
 * The string and object forms compose interchangeably across every
 * chart fill / line / typography slot; the type widens but never
 * narrows. A caller passing a literal hex (e.g. `"FF0000"`) keeps
 * working unchanged — the type signature widens to also accept the
 * theme-color object.
 */
export type ChartColor = string | ChartThemeColor

/**
 * Marker symbol shape rendered at each data point on a line / scatter
 * series.
 *
 * Mirrors the OOXML `ST_MarkerStyle` enum exactly. `"none"` suppresses
 * the marker (the Excel default for line charts beyond the first
 * series); `"auto"` defers to Excel's series-rotation default; every
 * other value pins a specific shape. `"picture"` is intentionally
 * omitted — it requires a separately-embedded picture part that Phase 1
 * native chart authoring does not support.
 */
export type ChartMarkerSymbol =
  | "none"
  | "auto"
  | "circle"
  | "square"
  | "diamond"
  | "triangle"
  | "x"
  | "star"
  | "dot"
  | "dash"
  | "plus"

/**
 * Per-series marker styling for line / scatter charts.
 *
 * Maps to `<c:marker>` inside `<c:ser>`. Only meaningful on `line` and
 * `scatter` series — the OOXML schema places `<c:marker>` exclusively
 * on `CT_LineSer` and `CT_ScatterSer`, so the field is silently
 * dropped on every other chart family at all three layers (read,
 * write, clone).
 *
 * Every field is optional — a bare `{}` collapses to no marker
 * configuration and leaves Excel's per-series default in place. Set
 * `symbol: "none"` to explicitly hide the marker (useful for a
 * scatter clone whose template uses markers but the dashboard wants
 * a clean line).
 */
export interface ChartMarker {
  /** Shape of the marker glyph. See {@link ChartMarkerSymbol}. */
  symbol?: ChartMarkerSymbol
  /**
   * Marker glyph size in points, in the OOXML range `2..72`. Excel's
   * UI clamps values outside this band. Default (when omitted): Excel
   * picks a series-rotation default (typically `5`).
   */
  size?: number
  /**
   * Marker fill color. Accepts a 6-digit RGB hex string (e.g.
   * `"1F77B4"`) for `<a:srgbClr>` or a {@link ChartThemeColor} for
   * `<a:schemeClr>`. Maps to `<c:marker><c:spPr><a:solidFill>...`.
   */
  fill?: ChartColor
  /**
   * Marker outline color. Accepts a 6-digit RGB hex string for
   * `<a:srgbClr>` or a {@link ChartThemeColor} for `<a:schemeClr>`.
   * Maps to `<c:marker><c:spPr><a:ln><a:solidFill>...`.
   */
  line?: ChartColor
}

/**
 * How Excel paints a series across cells whose value is missing or
 * blank. Mirrors the OOXML `ST_DispBlanksAs` enum exactly and matches
 * the three options Excel exposes under "Select Data Source → Hidden
 * and Empty Cells":
 *
 * - `"gap"` — leave a gap at the missing point (the OOXML default and
 *   what Excel selects in fresh chart UI). A line chart shows a break,
 *   a bar chart simply skips the bar.
 * - `"zero"` — substitute `0` for the missing value, so a line chart
 *   drops to the X axis and bar charts render a flush-zero bar.
 * - `"span"` — connect adjacent points across the gap (line / scatter
 *   only; Excel falls back to `"gap"` for bar / pie / area).
 */
export type ChartDisplayBlanksAs = "gap" | "zero" | "span"

/**
 * Granular data-table configuration for {@link SheetChart.dataTable}.
 * Maps to the four boolean children of `<c:plotArea><c:dTable>`:
 * `<c:showHorzBorder>`, `<c:showVertBorder>`, `<c:showOutline>`, and
 * `<c:showKeys>`. Each toggle flips one of Excel's "Format Data Table"
 * checkboxes:
 *
 * - {@link showHorzBorder} — paint the horizontal lines between table
 *   rows. Default: `true` (Excel's reference serialization).
 * - {@link showVertBorder} — paint the vertical lines between category
 *   columns. Default: `true`.
 * - {@link showOutline}    — paint the outer border around the table.
 *   Default: `true`.
 * - {@link showKeys}       — render the legend swatch next to each
 *   series row so the table doubles as the chart legend. Default:
 *   `true`.
 *
 * The writer always emits all four children — the OOXML schema marks
 * them required on `CT_DTable` — falling back to the per-field defaults
 * for any field the caller leaves unset. Pass an empty object (`{}`) to
 * accept every default, equivalent to `dataTable: true`.
 */
export interface ChartDataTable extends DataFormatting {
  /** Paint horizontal lines between rows. Default: `true`. */
  showHorzBorder?: boolean
  /** Paint vertical lines between category columns. Default: `true`. */
  showVertBorder?: boolean
  /** Paint the outer border around the table. Default: `true`. */
  showOutline?: boolean
  /** Render the legend swatch next to each series row. Default: `true`. */
  showKeys?: boolean
}

/**
 * Granular chart-protection configuration for {@link SheetChart.protection}.
 *
 * Each flag mirrors a `CT_Boolean` child of `<c:chartSpace><c:protection>`
 * (CT_Protection, ECMA-376 Part 1, §21.2.2.142) — the chart-space-level
 * lock that pairs with the host worksheet's `<sheetProtection>` to
 * decide which interactions Excel still allows when the parent sheet is
 * protected. The element only takes effect when the worksheet that
 * embeds the chart is itself protected; on an unprotected sheet the
 * flags are silently ignored by Excel.
 *
 * Every field defaults to `false` (the OOXML default Excel itself
 * emits) — `false` means the action is permitted, `true` means the
 * action is locked. Each field is independent; pass any combination of
 * the five flags to lock individual interactions.
 *
 * Pass an empty object (`{}`) to declare an empty `<c:protection>`
 * shell with every flag at the OOXML default — equivalent to passing
 * `protection: true` and useful for round-trip parity with templates
 * that author the bare element without pinning any flags.
 */
export interface ChartProtection {
  /**
   * Lock the chart object (its frame, anchor, and contents) against
   * direct manipulation. Maps to `<c:chartObject val=".."/>`.
   * Default: `false` — the chart is movable / resizable on a protected
   * worksheet. Set `true` to freeze the chart's position and contents.
   */
  chartObject?: boolean
  /**
   * Lock the underlying data references the chart points at. Maps to
   * `<c:data val=".."/>`. Default: `false` — Excel allows the user to
   * re-pick data ranges via "Select Data Source" even when the parent
   * sheet is protected. Set `true` to keep the series ranges pinned.
   */
  data?: boolean
  /**
   * Lock chart formatting (colors, fills, fonts, layout). Maps to
   * `<c:formatting val=".."/>`. Default: `false` — the user may still
   * tweak Format-Chart-Element panes on a protected sheet. Set `true`
   * to lock down the rendered look.
   */
  formatting?: boolean
  /**
   * Lock click-to-select on chart elements. Maps to
   * `<c:selection val=".."/>`. Default: `false` — the user can still
   * click into series, legend entries, or labels to inspect them. Set
   * `true` to disable element selection entirely.
   */
  selection?: boolean
  /**
   * Lock chart-level UI affordances such as the floating "+ Chart
   * Elements" button and the right-click context menu. Maps to
   * `<c:userInterface val=".."/>`. Default: `false` — Excel still
   * surfaces the on-canvas affordances. Set `true` to suppress them.
   */
  userInterface?: boolean
}

/**
 * Granular 3D-view configuration for {@link SheetChart.view3D}.
 *
 * Maps to the six optional `CT_View3D` children of `<c:chart><c:view3D>`
 * (ECMA-376 Part 1, §21.2.2.228) — Excel's "3-D Rotation" pane on
 * 3D chart families (`bar3D`, `line3D`, `pie3D`, `area3D`, `surface3D`).
 * The element itself is optional; each child is independently optional
 * and Excel falls back to the per-family default for any field the
 * template leaves unset.
 *
 * Every field is independent — pass any subset to override the matching
 * per-family default. Pin a field to a value at the matching boundary
 * of the OOXML simple type and the writer round-trips it as the literal
 * `val` attribute; out-of-range and non-finite numeric inputs drop at
 * write time rather than emit a token Excel would reject.
 *
 * Although `<c:view3D>` is only meaningful on 3D chart families, the
 * OOXML schema accepts it on every CT_Chart, so the writer pins the
 * element whenever the caller provides a non-empty configuration —
 * Excel silently ignores it on 2D families. Useful primarily for
 * round-tripping a 3D template chart through {@link cloneChart}.
 */
export interface ChartView3D {
  /**
   * Rotation around the X axis in degrees. Maps to
   * `<c:rotX val=".."/>` (`ST_RotX`, signed byte). Accepted range:
   * `-90` – `90`. Excel's default is `15` for most 3D families and
   * `0` for `pie3D`. Values outside the range drop at write time.
   */
  rotX?: number
  /**
   * Height as a percent of the chart width. Maps to
   * `<c:hPercent val=".."/>` (`ST_HPercent`, percent). Accepted range:
   * `5` – `500`. Excel's default is `100`. Values outside the range
   * drop at write time.
   */
  hPercent?: number
  /**
   * Rotation around the Y axis in degrees. Maps to
   * `<c:rotY val=".."/>` (`ST_RotY`, unsigned short). Accepted range:
   * `0` – `360`. Excel's default is `20` for most 3D families and
   * `0` for `pie3D` / `bar3D` (column orientation). Values outside the
   * range drop at write time.
   */
  rotY?: number
  /**
   * Depth as a percent of the chart width. Maps to
   * `<c:depthPercent val=".."/>` (`ST_DepthPercent`, percent). Accepted
   * range: `20` – `2000`. Excel's default is `100`. Values outside the
   * range drop at write time.
   */
  depthPercent?: number
  /**
   * Right-angle-axes flag. Maps to `<c:rAngAx val=".."/>` (CT_Boolean).
   * Default: `false` — perspective foreshortening is applied to the
   * 3D box. Set `true` to draw the chart with axes at right angles
   * (Excel's "Right angle axes" checkbox), which suppresses perspective
   * even when {@link perspective} is non-zero.
   */
  rAngAx?: boolean
  /**
   * Perspective factor. Maps to `<c:perspective val=".."/>`
   * (`ST_Perspective`, percent). Accepted range: `0` – `240`. Excel's
   * default is `30`. Higher values exaggerate the foreshortening; `0`
   * is the orthographic projection. Silently ignored by Excel when
   * {@link rAngAx} is `true`. Values outside the range drop at write
   * time.
   */
  perspective?: number
}

/**
 * Scatter sub-style applied at the chart level. Maps to the OOXML
 * `ST_ScatterStyle` enum which sits inside `<c:scatterChart>` as
 * `<c:scatterStyle val=".."/>`. Excel exposes the same six presets
 * under "Change Chart Type → XY (Scatter)":
 *
 * - `"none"`         — markers only, no connecting line and no curves.
 *                      Equivalent to `"marker"` in modern Excel UI.
 * - `"line"`         — straight-line segments between points, no markers.
 * - `"lineMarker"`   — straight-line segments with markers (Excel's
 *                      reference default and the writer's fallback).
 * - `"marker"`       — markers only, no line. Same render as `"none"`;
 *                      OOXML lists both for legacy compatibility.
 * - `"smooth"`       — smoothed (Catmull-Rom-style) curves between
 *                      points, no markers.
 * - `"smoothMarker"` — smoothed curves with markers.
 *
 * Distinct from the per-series {@link ChartSeries.smooth} flag — the
 * series-level toggle paints individual points, while `scatterStyle`
 * is the chart-wide preset Excel selects in the chart-type picker.
 * When both are set, the OOXML schema lets Excel render the union
 * (smooth chart with the series-level smooth still emitted), but
 * Excel's UI normally pairs them: `scatterStyle: "smooth"` implies
 * smoothed series, `scatterStyle: "lineMarker"` implies straight ones.
 */
export type ChartScatterStyle =
  | "none"
  | "line"
  | "lineMarker"
  | "marker"
  | "smooth"
  | "smoothMarker"

/**
 * A single data series inside a chart.
 *
 * `values` and `categories` are A1-style cell range references.
 * Provide either a sheet-qualified reference (e.g. `"Sheet1!$B$2:$B$4"`)
 * or a bare range (`"B2:B4"`). Bare ranges are auto-qualified with the
 * sheet that owns the chart.
 */
export interface ChartSeries {
  /** Series name shown in the legend (e.g. "Revenue"). */
  name?: string
  /** A1-style range with the series numeric values (e.g. "B2:B10"). */
  values: string
  /** A1-style range with the category labels (e.g. "A2:A10"). */
  categories?: string
  /** Optional fill color as a 6-digit RGB hex string (e.g. "1F77B4"). */
  color?: ChartColor
  /**
   * Per-series data label override. Pass `false` to suppress labels
   * for this series even when the chart-level
   * {@link SheetChart.dataLabels} enables them.
   */
  dataLabels?: ChartDataLabels | false
  /**
   * Smooth the line connecting data points using a Catmull-Rom-style
   * spline. Maps to `<c:smooth val="..">` inside the `<c:ser>` element.
   * Only meaningful for `line` and `scatter` charts — ignored for every
   * other chart kind (the OOXML schema does not allow `<c:smooth>` on
   * bar / column / pie / doughnut / area series).
   *
   * Default: `false` (straight-line segments). Set `true` to render the
   * curved variant Excel offers under "Format Data Series → Line →
   * Smoothed line".
   */
  smooth?: boolean
  /**
   * Per-series line stroke (dash pattern + width) for line / scatter
   * charts. Maps to `<a:ln>` inside `<c:ser><c:spPr>`. Ignored on every
   * other chart family — bar / column / pie / doughnut / area never
   * render a connecting line, so dashing and stroke width have no
   * visible effect there. See {@link ChartLineStroke}.
   */
  stroke?: ChartLineStroke
  /**
   * Per-series marker styling. Only meaningful for `line` and
   * `scatter` charts — the OOXML schema places `<c:marker>` on
   * `CT_LineSer` / `CT_ScatterSer` only. Ignored on every other
   * chart family at write time.
   */
  marker?: ChartMarker
  /**
   * Invert the fill color when the value is negative. Maps to
   * `<c:invertIfNegative val=".."/>` inside the `<c:ser>` element.
   * Only meaningful for `bar` and `column` charts — the OOXML schema
   * places `<c:invertIfNegative>` exclusively on `CT_BarSer` and
   * `CT_Bar3DSer`, so the field is silently dropped on every other
   * chart family at write time.
   *
   * Default: `false` (negative bars share the series fill color).
   * Set `true` to mirror Excel's "Format Data Series → Fill → Invert
   * if negative" toggle, which paints negative bars with white (or
   * the inverted color when the spreadsheet supplies one).
   */
  invertIfNegative?: boolean
  /**
   * Pie / doughnut slice explosion as a percentage of the radius —
   * the distance the slice is pulled away from the center. Maps to
   * `<c:explosion val=".."/>` inside the `<c:ser>` element. Only
   * meaningful for `pie` and `doughnut` charts — the OOXML schema
   * places `<c:explosion>` exclusively on `CT_PieSer`, so the field
   * is silently dropped on every other chart family at write time.
   *
   * Default: `0` (slices flush against each other). Excel's UI
   * exposes 0–400% under "Format Data Point → Series Options → Pie
   * Explosion"; values outside that band are clamped on write so a
   * round-trip stays inside the range Excel will render. Per-data-point
   * explosion (one slice pulled away while the rest stay flush) is
   * supported via {@link dataPoints} — `dataPoints[k].explosion`.
   */
  explosion?: number
  /**
   * Per-data-point overrides. Maps to `<c:ser><c:dPt>` (CT_DPt,
   * ECMA-376 Part 1, §21.2.2.52). Each element pins overrides for a
   * single data point identified by its 0-based `idx`. Useful for
   * pie / doughnut accent slices, highlighting a single bar in a
   * column chart, or pinning a unique marker on one scatter point.
   *
   * The writer emits one `<c:dPt>` per entry in schema order; entries
   * with the same `idx` collapse last-wins to mirror Excel's UI
   * behaviour. See {@link ChartDataPoint} for the per-field shape.
   */
  dataPoints?: ChartDataPoint[]
  /**
   * Per-series trendlines. Maps to `<c:ser><c:trendline>` (CT_Trendline,
   * ECMA-376 Part 1, §21.2.2.211). Multiple trendlines may be attached
   * to a single series (e.g. a linear trend plus a 3-period moving
   * average); the writer emits one `<c:trendline>` per entry in
   * declaration order.
   *
   * Only meaningful for `bar` / `column` / `line` / `area` / `scatter`
   * series — the OOXML schema places `<c:trendline>` on `CT_BarSer`,
   * `CT_LineSer`, `CT_AreaSer`, `CT_ScatterSer`. Pie / doughnut series
   * have no trendline slot and the writer drops the field there.
   */
  trendlines?: ChartTrendline[]
  /**
   * Per-series error bars. Maps to `<c:ser><c:errBars>` (CT_ErrBars,
   * ECMA-376 Part 1, §21.2.2.55). A series may carry separate X and Y
   * error bars (scatter and bubble only) — pin both entries on the
   * array; non-scatter / non-bubble families honour only the Y entry.
   *
   * Only meaningful for `bar` / `column` / `line` / `area` / `scatter`
   * / `bubble` series. The writer emits one `<c:errBars>` block per
   * entry in declaration order; pie / doughnut series have no slot
   * and the writer drops the field there.
   */
  errorBars?: ChartErrorBars[]
  /**
   * Bubble-size reference for `bubble` series. Maps to
   * `<c:ser><c:bubbleSize>` (CT_NumDataSource, ECMA-376 Part 1,
   * §21.2.2.22). The third numeric reference on a bubble series
   * (after `<c:xVal>` and `<c:yVal>`) — Excel reads each row of the
   * range as a bubble radius. Accepts the same A1-style range syntax
   * as {@link values}; bare ranges are auto-qualified with the owning
   * sheet's name.
   *
   * Only meaningful for `bubble` series; the writer drops the field
   * on every other family. The writer authors `bubble` charts on a
   * follow-up — until then, the field surfaces on parse-side
   * {@link ChartSeriesInfo.bubbleSizeRef} so a templated bubble chart
   * can round-trip through {@link cloneChart}.
   */
  bubbleSize?: string
  /**
   * Per-series 3D shape variant for `bar3D` charts. Maps to
   * `<c:ser><c:shape val=".."/>` (CT_Shape, ECMA-376 Part 1,
   * §21.2.2.177). Excel's UI exposes the same six presets under
   * "Change Chart Type → Bar / Column → 3-D" sub-options:
   *
   * - `"box"`           — flat-topped rectangular bar (Excel's default)
   * - `"cone"`          — tapered cone, apex at the value
   * - `"coneToMax"`     — tapered cone scaled to the chart maximum
   * - `"cylinder"`      — straight-sided cylinder
   * - `"pyramid"`       — square pyramid, apex at the value
   * - `"pyramidToMax"`  — square pyramid scaled to the chart maximum
   *
   * Only meaningful for `bar3D` series — the OOXML schema places
   * `<c:shape>` exclusively on `CT_BarSer` inside `<c:bar3DChart>`.
   * The writer drops the field on every other chart family.
   */
  shape3D?: ChartShape3D
}

/**
 * 3-D shape variant for a bar / column 3D series.
 *
 * Mirrors the OOXML `ST_Shape` enum (ECMA-376 Part 1, §21.2.3.42).
 * Only meaningful inside `<c:bar3DChart><c:ser><c:shape val=".."/>`.
 *
 * - `"box"`           — flat-topped rectangular bar (default).
 * - `"cone"`          — tapered cone, apex at the data value.
 * - `"coneToMax"`     — tapered cone scaled so the apex hits the chart maximum.
 * - `"cylinder"`      — straight-sided cylinder.
 * - `"pyramid"`       — square-base pyramid, apex at the data value.
 * - `"pyramidToMax"`  — square-base pyramid scaled to the chart maximum.
 */
export type ChartShape3D = "cone" | "coneToMax" | "box" | "cylinder" | "pyramid" | "pyramidToMax"

/**
 * Per-data-point override inside a series.
 *
 * Maps to `<c:ser><c:dPt>` per CT_DPt (ECMA-376 Part 1, §21.2.2.52).
 * Each field is optional — a `ChartDataPoint` with only `idx` set
 * collapses to a bare `<c:dPt><c:idx val="N"/><c:bubble3D val="0"/></c:dPt>`
 * shell, matching what Excel itself emits on a "no override" anchor.
 *
 * Useful for highlighting a single point: pin a different fill on a
 * single bar to call out a record-breaking month, give a single pie
 * slice a custom explosion, or pin a colored marker on a single
 * scatter outlier.
 */
export interface ChartDataPoint {
  /**
   * 0-based index of the target data point inside the series. Maps
   * to `<c:dPt><c:idx val="N"/></c:dPt>`. Required — entries without
   * an index drop on emit since Excel uses the index to anchor the
   * override on the matching point.
   */
  idx: number
  /**
   * Pie / doughnut per-slice explosion (percent of radius). Maps to
   * `<c:dPt><c:explosion val="N"/></c:dPt>`. Range `0..400` per
   * Excel's UI; values outside that band clamp on emit so a round-trip
   * stays inside the range Excel will render. Only meaningful on pie /
   * doughnut series; the writer drops the field on every other family.
   */
  explosion?: number
  /**
   * Bubble-3D toggle. Maps to `<c:dPt><c:bubble3D val=".."/></c:dPt>`.
   * Surfaces the OOXML default `false` on a fresh writer because the
   * schema lists the element as required on `CT_DPt` — the writer always
   * emits `val="0"` unless the caller pins `true`.
   */
  bubble3D?: boolean
  /**
   * Per-point fill color as a 6-digit RGB hex string. Maps to
   * `<c:dPt><c:spPr><a:solidFill><a:srgbClr val="RRGGBB"/></a:solidFill></c:spPr></c:dPt>`.
   * Mirrors the series-level fill grammar — accepts a leading `#` and
   * any case; malformed input drops to `undefined`.
   */
  fillColor?: ChartColor
  /**
   * Per-point border (line) color as a 6-digit RGB hex string. Maps to
   * `<c:dPt><c:spPr><a:ln><a:solidFill><a:srgbClr val="RRGGBB"/></a:solidFill></a:ln></c:spPr></c:dPt>`.
   * Same hex grammar as {@link fillColor}.
   */
  borderColor?: ChartColor
  /**
   * Per-point border width in points. Maps to the `w` attribute on
   * `<c:dPt><c:spPr><a:ln w="EMU"/></c:spPr></c:dPt>`. Same
   * `0.25..13.5` pt clamp as every other chart-frame border-width slot.
   */
  borderWidth?: number
  /**
   * Per-point border preset dash. Maps to
   * `<c:dPt><c:spPr><a:ln><a:prstDash val=".."/></a:ln></c:spPr></c:dPt>`.
   * Same accept-or-drop grammar as {@link ChartBorderDash}.
   */
  borderDash?: ChartBorderDash
  /**
   * Per-point marker styling override (line / scatter only). Maps to
   * `<c:dPt><c:marker>`. Mirrors {@link ChartMarker} field semantics.
   */
  marker?: ChartMarker
}

/**
 * Trendline type variant.
 *
 * Mirrors the OOXML `ST_TrendlineType` enum (ECMA-376 Part 1,
 * §21.2.3.49). Each token corresponds to one of Excel's "Add Chart
 * Element → Trendline" presets:
 *
 * - `"linear"`     — linear least-squares fit, `y = mx + b`.
 * - `"log"`        — logarithmic fit, `y = a + b ln(x)`.
 * - `"exp"`        — exponential fit, `y = a * exp(bx)`.
 * - `"power"`      — power-curve fit, `y = a * x^b`.
 * - `"poly"`       — polynomial fit, set `order` 2..6.
 * - `"movingAvg"`  — `n`-period moving average, set `period` 2..n-1.
 */
export type ChartTrendlineType = "linear" | "log" | "exp" | "power" | "poly" | "movingAvg"

/**
 * Per-series trendline configuration. Maps to `<c:ser><c:trendline>`
 * per CT_Trendline (ECMA-376 Part 1, §21.2.2.211).
 *
 * Multiple trendlines per series are supported — pin the array on
 * {@link ChartSeries.trendlines}. Each entry emits a `<c:trendline>`
 * block in schema order:
 *
 * `<c:name>?` → `<c:spPr>?` → `<c:trendlineType>` → `<c:order>?`
 *  → `<c:period>?` → `<c:forward>?` → `<c:backward>?` → `<c:intercept>?`
 *  → `<c:dispRSqr>?` → `<c:dispEq>?`
 *
 * Empty trendlines (no type) drop on emit since `<c:trendlineType>`
 * is required on `CT_Trendline`. Style fields ({@link lineColor} /
 * {@link lineWidth} / {@link lineDash}) land inside the optional
 * `<c:spPr>` block alongside the schema-required type.
 */
export interface ChartTrendline {
  /**
   * Trendline type. Maps to `<c:trendlineType val=".."/>`. Required —
   * entries without a type drop on emit since the OOXML schema lists
   * `<c:trendlineType>` as required on `CT_Trendline`.
   */
  type: ChartTrendlineType
  /**
   * Custom name shown in the chart legend. Maps to
   * `<c:name>STRING</c:name>`. When omitted, Excel synthesises a
   * default name (e.g. "Linear (Series 1)").
   */
  name?: string
  /**
   * Polynomial order — only honored when {@link type} is `"poly"`.
   * Maps to `<c:order val="N"/>`. Range `2..6` per Excel's UI;
   * out-of-range values clamp on emit so a round-trip stays inside
   * the range Excel will render.
   */
  order?: number
  /**
   * Moving-average period — only honored when {@link type} is
   * `"movingAvg"`. Maps to `<c:period val="N"/>`. Range `2..N-1`
   * where `N` is the number of points; out-of-range values clamp.
   */
  period?: number
  /**
   * Forward forecast — number of category-axis units to project the
   * trendline forward beyond the last data point. Maps to
   * `<c:forward val="N"/>` (CT_Double per OOXML).
   */
  forward?: number
  /**
   * Backward forecast — number of category-axis units to project the
   * trendline backward before the first data point. Maps to
   * `<c:backward val="N"/>` (CT_Double).
   */
  backward?: number
  /**
   * Pin the y-intercept of the fit. Maps to `<c:intercept val="N"/>`
   * (CT_Double). Only meaningful for `"linear"`, `"poly"`, and `"exp"`
   * trendlines; ignored for the others.
   */
  intercept?: number
  /**
   * Whether to display the trendline equation on the chart. Maps to
   * `<c:dispEq val=".."/>`. The OOXML default `false` collapses to
   * `undefined` on parse so absence and the default round-trip
   * identically through {@link cloneChart}.
   */
  dispEquation?: boolean
  /**
   * Whether to display the R-squared value on the chart. Maps to
   * `<c:dispRSqr val=".."/>`. The OOXML default `false` collapses to
   * `undefined` on parse so absence and the default round-trip
   * identically through {@link cloneChart}.
   */
  dispRSquared?: boolean
  /**
   * Trendline stroke color. Maps to
   * `<c:trendline><c:spPr><a:ln><a:solidFill><a:srgbClr val="RRGGBB"/></a:solidFill></a:ln></c:spPr></c:trendline>`.
   * Same hex grammar as every other chart-frame stroke color.
   */
  lineColor?: ChartColor
  /**
   * Trendline stroke width in points. Same `0.25..13.5` pt clamp as
   * every other chart-frame border-width slot.
   */
  lineWidth?: number
  /**
   * Trendline stroke preset dash. Same accept-or-drop grammar as
   * {@link ChartBorderDash}.
   */
  lineDash?: ChartBorderDash
}

/**
 * Error-bar direction.
 *
 * Mirrors the OOXML `ST_ErrDir` enum (ECMA-376 Part 1, §21.2.3.5):
 *
 * - `"x"` — error bars on the category axis (scatter / bubble only).
 * - `"y"` — error bars on the value axis.
 */
export type ChartErrorBarDirection = "x" | "y"

/**
 * Error-bar polarity.
 *
 * Mirrors the OOXML `ST_ErrBarType` enum (ECMA-376 Part 1, §21.2.3.6):
 *
 * - `"both"`  — bars extend in both directions from the data point.
 * - `"minus"` — bars extend below / left only.
 * - `"plus"`  — bars extend above / right only.
 */
export type ChartErrorBarType = "both" | "minus" | "plus"

/**
 * Error-bar value source.
 *
 * Mirrors the OOXML `ST_ErrValType` enum (ECMA-376 Part 1, §21.2.3.7):
 *
 * - `"cust"`        — custom plus / minus references (not modelled here).
 * - `"fixedVal"`    — every bar has the same fixed length (use {@link ChartErrorBars.value}).
 * - `"percentage"`  — bars are a percentage of the data value.
 * - `"stdDev"`      — bars are `n` standard deviations.
 * - `"stdErr"`      — bars are the standard error.
 */
export type ChartErrorBarValType = "cust" | "fixedVal" | "percentage" | "stdDev" | "stdErr"

/**
 * Per-series error-bar configuration. Maps to `<c:ser><c:errBars>`
 * per CT_ErrBars (ECMA-376 Part 1, §21.2.2.55).
 *
 * Excel paints error bars next to every data point; the bar length is
 * computed from the {@link valType} formula, optionally scaled by the
 * fixed numeric {@link value}. A series can carry separate X and Y
 * error-bar entries on scatter / bubble charts; non-scatter / non-bubble
 * families honour only the `direction: "y"` entry per the OOXML schema.
 *
 * `<c:errBars>` schema sequence:
 *  `<c:errDir>` → `<c:errBarType>` → `<c:errValType>` → `<c:noEndCap>?`
 *   → `<c:plus>?` → `<c:minus>?` → `<c:val>?` → `<c:spPr>?`
 *
 * Custom plus / minus reference data sources (`<c:plus>` /
 * `<c:minus>`) are not modelled here — pass `valType: "cust"` only
 * when the source data should round-trip via {@link cloneChart}.
 */
export interface ChartErrorBars {
  /**
   * Direction the bars extend on. Maps to `<c:errDir val=".."/>`.
   * Required.
   */
  direction: ChartErrorBarDirection
  /**
   * Polarity. Maps to `<c:errBarType val=".."/>`. Required.
   */
  type: ChartErrorBarType
  /**
   * Value source. Maps to `<c:errValType val=".."/>`. Required.
   */
  valType: ChartErrorBarValType
  /**
   * Fixed numeric value used by `valType: "fixedVal" | "percentage" |
   * "stdDev"`. Maps to `<c:val val="N"/>` (CT_Double). Ignored when
   * `valType` is `"stdErr"` or `"cust"`.
   */
  value?: number
  /**
   * Whether to suppress the cross-bar end caps. Maps to
   * `<c:noEndCap val=".."/>`. Default `false` (caps drawn).
   */
  noEndCap?: boolean
  /**
   * Stroke color for the error-bar line. Maps to
   * `<c:errBars><c:spPr><a:ln><a:solidFill><a:srgbClr val="RRGGBB"/></a:solidFill></a:ln></c:spPr></c:errBars>`.
   */
  lineColor?: ChartColor
  /**
   * Stroke width in points. Same `0.25..13.5` pt clamp as every other
   * chart-frame border-width slot.
   */
  lineWidth?: number
  /**
   * Stroke preset dash pattern. Same accept-or-drop grammar as
   * {@link ChartBorderDash}.
   */
  lineDash?: ChartBorderDash
}

/**
 * Per-series legend-entry override. Maps to `<c:legendEntry>` inside
 * `<c:legend>` — Excel's "Format Legend Entries -> Hide" action surfaces
 * the same element. The OOXML schema (CT_LegendEntry) carries an
 * `<c:idx val="N"/>` selector and an optional `<c:delete val=".."/>`
 * flag. Per-entry text formatting lives in `<c:txPr>`.
 *
 * The {@link idx} value is the **0-based series index** as it appears
 * in the chart's flattened series list (the same index the writer emits
 * on `<c:ser><c:idx val="N"/></c:ser>`). Pinning `delete: true` hides
 * that entry from the legend; the chart still renders the underlying
 * series, only its swatch / name disappears from the legend block.
 *
 * Useful when a templated dashboard chart carries a helper series whose
 * data should plot but whose name should not crowd the legend (e.g. a
 * trend baseline rendered as a faint area behind the real data).
 *
 * @see {@link SheetChart.legendEntries}
 * @see {@link Chart.legendEntries}
 */
export interface ChartLegendEntry {
  /**
   * 0-based series index the entry refers to. Must be a non-negative
   * integer (matches the OOXML `xsd:unsignedInt` schema on
   * `<c:idx val=".."/>`); non-finite, negative, or non-integer values
   * are dropped at write time rather than emit a token Excel rejects.
   */
  idx: number
  /**
   * Whether the legend entry is hidden. Maps to
   * `<c:legendEntry><c:delete val=".."/></c:legendEntry>`. Defaults to
   * `false` (the OOXML default — the entry renders); set `true` to
   * mirror Excel's "Format Legend Entries -> Hide" action.
   *
   * The writer emits an entry only when at least one of {@link idx} /
   * {@link delete} carries a meaningful value, and it always emits the
   * `<c:delete>` child explicitly so a re-parse sees the same flag.
   */
  delete?: boolean
  /**
   * Per-entry font size (in points) override. Maps to
   * `<c:legendEntry><c:txPr><a:p><a:pPr><a:defRPr sz="N"/></a:pPr></a:p></c:txPr></c:legendEntry>`.
   * Mirrors the chart-level {@link SheetChart.legendFontSize}; the OOXML
   * `sz` attribute is in 100ths of a point — the writer multiplies by 100
   * at emit time. Out-of-range values (`< 1` or `> 400`) and non-numeric
   * tokens collapse to `undefined`.
   */
  fontSize?: number
  /**
   * Per-entry bold flag. Maps to `<a:defRPr b=".."/>` inside the entry's
   * `<c:txPr>`. Mirrors {@link SheetChart.legendBold}.
   */
  bold?: boolean
  /**
   * Per-entry italic flag. Maps to `<a:defRPr i=".."/>`. Mirrors
   * {@link SheetChart.legendItalic}.
   */
  italic?: boolean
  /**
   * Per-entry underline flag. Maps to `<a:defRPr u=".."/>`. Mirrors
   * {@link SheetChart.legendUnderline} — only `u="sng"` round-trips
   * cleanly.
   */
  underline?: boolean
  /**
   * Per-entry strikethrough flag. Maps to `<a:defRPr strike=".."/>`.
   * Mirrors {@link SheetChart.legendStrikethrough} — only `strike="sngStrike"`
   * round-trips cleanly.
   */
  strikethrough?: boolean
  /**
   * Per-entry font color (6-digit RGB hex). Maps to
   * `<a:defRPr><a:solidFill><a:srgbClr val="RRGGBB"/></a:solidFill></a:defRPr>`
   * inside the entry's `<c:txPr>`.
   */
  color?: ChartColor
  /**
   * Per-entry font family / typeface name. Maps to
   * `<a:defRPr><a:latin typeface=".."/></a:defRPr>` inside the entry's
   * `<c:txPr>`.
   */
  fontFamily?: string
}

/**
 * Manual placement of a chart sub-element (legend / plot area / title /
 * data table) inside the chart frame. Maps to OOXML's `<c:manualLayout>`
 * (`CT_ManualLayout`, ECMA-376 Part 1, §21.2.2.115) — the element block
 * that backs Excel's "Format <element> -> Position -> Custom" knob and
 * pins where the element draws inside the chart's drawing area.
 *
 * All four coordinates are fractions of the chart frame in the range
 * `0..1` — `(0, 0)` is the upper-left of the chart frame, `(1, 1)` is
 * the lower-right; widths / heights are sized as fractions of the chart
 * frame width / height. Each axis is independently optional so a caller
 * can pin only the position ({@link x} / {@link y}) and let the element
 * keep its automatic size, only the size ({@link w} / {@link h}) and
 * let the element keep its automatic anchor, or any combination.
 *
 * The writer always emits the matching `<c:xMode>` / `<c:yMode>` /
 * `<c:wMode>` / `<c:hMode>` children with `val="edge"` (Excel's "Format
 * Legend -> Position" reference shape — the coordinates are absolute
 * fractions of the chart frame, not deltas from the auto-layout
 * baseline). The reader collapses `val="factor"` (delta from
 * auto-layout) onto the same shape so a templated chart that pinned
 * the alternate mode still round-trips through {@link cloneChart}; the
 * writer normalizes to `"edge"` on emit since Excel itself emits the
 * absolute form when the user drags an element to a custom position.
 *
 * @see {@link SheetChart.legendLayout}
 * @see {@link Chart.legendLayout}
 */
export interface ChartManualLayout {
  /**
   * Horizontal anchor as a fraction of the chart frame width. Maps to
   * `<c:manualLayout><c:x val=".."/></c:manualLayout>`. Range: `0..1`
   * (`0` is the chart frame's left edge, `1` is the right edge).
   * Out-of-range / non-finite / non-numeric inputs collapse to
   * `undefined` so the writer skips the `<c:x>` slot rather than emit a
   * token Excel would reject.
   */
  x?: number
  /**
   * Vertical anchor as a fraction of the chart frame height. Maps to
   * `<c:manualLayout><c:y val=".."/></c:manualLayout>`. Range: `0..1`
   * (`0` is the chart frame's top edge, `1` is the bottom edge).
   * Out-of-range / non-finite / non-numeric inputs collapse to
   * `undefined` so the writer skips the `<c:y>` slot.
   */
  y?: number
  /**
   * Width as a fraction of the chart frame width. Maps to
   * `<c:manualLayout><c:w val=".."/></c:manualLayout>`. Range: `0..1`
   * (`0` collapses the element to a hairline, `1` spans the full chart
   * frame width). Out-of-range / non-finite / non-numeric inputs
   * collapse to `undefined` so the writer skips the `<c:w>` slot.
   */
  w?: number
  /**
   * Height as a fraction of the chart frame height. Maps to
   * `<c:manualLayout><c:h val=".."/></c:manualLayout>`. Range: `0..1`
   * (`0` collapses the element to a hairline, `1` spans the full chart
   * frame height). Out-of-range / non-finite / non-numeric inputs
   * collapse to `undefined` so the writer skips the `<c:h>` slot.
   */
  h?: number
}

/**
 * A chart embedded into a worksheet via the drawing layer.
 *
 * Excel anchors charts to cells using the same `xdr:twoCellAnchor`
 * mechanism it uses for images. The chart is stored in
 * `xl/charts/chartN.xml` and wired into the worksheet through a
 * drawing part.
 */
export interface SheetChart extends ChartFormatting {
  /**
   * Chart family. `"bar"` is horizontal, `"column"` is vertical (the
   * Excel default). Both map to `<c:barChart>` with different
   * `<c:barDir>` values.
   */
  type: WriteChartKind
  /** Optional chart title rendered above the plot area. */
  title?: string
  /** One or more data series. */
  series: ChartSeries[]
  /** Cell anchor — `to` defaults to a 6×15 area below `from`. */
  anchor: {
    from: { row: number; col: number; colOff?: number; rowOff?: number }
    to?: { row: number; col: number; colOff?: number; rowOff?: number }
  }
  /**
   * Bar/column subtype. Default: `"clustered"`. `"stacked"` and
   * `"percentStacked"` group series end-to-end. Ignored for non-bar
   * chart kinds.
   */
  barGrouping?: "clustered" | "stacked" | "percentStacked"
  /**
   * Bar/column gap width as a percentage of the bar width — the empty
   * space between adjacent category groups. Accepted range: `0` – `500`
   * (the OOXML `ST_GapAmount` schema). Excel's default is `150` (each
   * group's gap equals 1.5× the bar width). Smaller values pack groups
   * tighter; `0` removes the gap entirely. Maps to
   * `<c:barChart><c:gapWidth val=".."/></c:barChart>`. Ignored for
   * non-bar / non-column chart kinds.
   */
  gapWidth?: number
  /**
   * Bar/column series overlap as a percentage of the bar width.
   * Accepted range: `-100` – `100` (the OOXML `ST_Overlap` schema).
   * Negative values open a gap between series within a group, positive
   * values stack them on top of each other. Excel's default is `0` for
   * `clustered` (side-by-side) and `100` for `stacked` /
   * `percentStacked` (fully overlapped). Maps to
   * `<c:barChart><c:overlap val=".."/></c:barChart>`. Ignored for
   * non-bar / non-column chart kinds.
   */
  overlap?: number
  /**
   * Line subtype. Default: `"standard"`. `"stacked"` accumulates
   * series end-to-end, `"percentStacked"` normalizes each category to
   * 100%. Ignored for non-line chart kinds. Maps to
   * `<c:lineChart><c:grouping val="..."/></c:lineChart>`.
   */
  lineGrouping?: "standard" | "stacked" | "percentStacked"
  /**
   * Area subtype. Default: `"standard"`. `"stacked"` paints series on
   * top of each other, `"percentStacked"` normalizes each category to
   * 100%. Ignored for non-area chart kinds. Maps to
   * `<c:areaChart><c:grouping val="..."/></c:areaChart>`.
   */
  areaGrouping?: "standard" | "stacked" | "percentStacked"
  /**
   * Whether the chart paints `<c:dropLines>` — vertical reference lines
   * that drop from each data point down to the category axis. Mirrors
   * Excel's "Add Chart Element -> Lines -> Drop Lines" toggle.
   *
   * Default: `false` (no drop lines, Excel's reference serialization).
   * Set `true` to emit `<c:dropLines/>` on the chart-type element so
   * Excel paints the connector lines.
   *
   * The OOXML schema places `<c:dropLines>` exclusively on
   * `<c:lineChart>`, `<c:line3DChart>`, `<c:areaChart>`, and
   * `<c:area3DChart>`. Hucre's writer authors `<c:lineChart>` and
   * `<c:areaChart>` only, so the flag is silently ignored on every
   * other chart kind (`bar` / `column` / `pie` / `doughnut` /
   * `scatter`).
   */
  dropLines?: boolean
  /**
   * Whether the chart paints `<c:hiLowLines>` — vertical reference
   * lines that connect the highest and lowest series values at each
   * category position. Mirrors Excel's "Add Chart Element -> Lines ->
   * High-Low Lines" toggle (the same connector painted on stock
   * charts).
   *
   * Default: `false` (no high-low lines, Excel's reference
   * serialization). Set `true` to emit `<c:hiLowLines/>` on the
   * chart-type element so Excel paints the connectors.
   *
   * The OOXML schema places `<c:hiLowLines>` exclusively on
   * `<c:lineChart>`, `<c:line3DChart>`, and `<c:stockChart>`. Hucre's
   * writer authors `<c:lineChart>` only, so the flag is silently
   * ignored on every other chart kind (`bar` / `column` / `pie` /
   * `doughnut` / `area` / `scatter`).
   */
  hiLowLines?: boolean
  /**
   * Whether the chart paints `<c:serLines>` — connector lines drawn
   * between paired data points across consecutive series in a stacked
   * bar / column chart. Mirrors Excel's "Add Chart Element -> Lines ->
   * Series Lines" toggle (visible only on stacked / 100% stacked bar
   * and column charts).
   *
   * Default: `false` (no series lines, Excel's reference serialization).
   * Set `true` to emit `<c:serLines/>` on the chart-type element so
   * Excel paints the connectors.
   *
   * The OOXML schema places `<c:serLines>` exclusively on
   * `<c:barChart>` and `<c:ofPieChart>`. Hucre's writer authors
   * `<c:barChart>` only, so the flag is silently ignored on every
   * other chart kind (`line` / `pie` / `doughnut` / `area` /
   * `scatter`). Excel only renders the connectors on the
   * `stacked` / `percentStacked` groupings — a clustered chart with
   * `serLines: true` still pins the element but Excel paints nothing
   * (matches Excel's own behavior when the toggle is flipped on a
   * clustered chart).
   */
  serLines?: boolean
  /**
   * Doughnut hole size as a percentage of the outer radius. Accepted
   * range: 10 – 90 (Excel's UI clamps values outside this band).
   * Default: `50` — the Excel default. Ignored for non-doughnut chart
   * kinds.
   */
  holeSize?: number
  /**
   * Pie / doughnut starting angle in degrees, measured clockwise from
   * the 12 o'clock position. Accepted range: 0 – 360 (the OOXML schema
   * range). Default: `0` — the Excel default (first slice begins at
   * 12 o'clock). Maps to `<c:firstSliceAng val=".."/>`. Ignored for
   * non-pie / non-doughnut chart kinds.
   *
   * Useful for rotating the first wedge into a specific quadrant when
   * composing a dashboard whose pie / doughnut charts should align
   * visually (e.g. `90` to start at 3 o'clock).
   */
  firstSliceAng?: number
  /**
   * Whether the legend is shown and where. Default: `"right"` for
   * pie/doughnut/bar/line/area, `"bottom"` for scatter. Pass `false`
   * to hide the legend.
   */
  legend?: false | "top" | "bottom" | "left" | "right" | "topRight"
  /** Show the chart-level title element. Default: `true` when `title` is set. */
  showTitle?: boolean
  /**
   * Auto-title-deleted flag. Maps to `<c:chart><c:autoTitleDeleted
   * val=".."/>` — Excel's record of whether the user explicitly deleted
   * the auto-generated title that single-series charts synthesise from
   * the series name. Independent of whether a literal {@link title} is
   * authored: pinning `true` suppresses Excel's auto-title even when
   * no `<c:title>` element is emitted.
   *
   * Default: `undefined` — the writer derives the value from the
   * presence of a literal title. When {@link title} is set (and
   * {@link showTitle} is not `false`) the writer emits
   * `<c:autoTitleDeleted val="0"/>` so Excel keeps the literal title
   * visible; when no literal title is rendered the writer emits
   * `<c:autoTitleDeleted val="1"/>` so single-series charts do not
   * silently grow an auto-title from the series name. Pin the field
   * explicitly to override that derivation — e.g. set `false` on a
   * titleless single-series column chart to let Excel synthesise the
   * series-name title, or `true` on a charted dashboard tile that
   * should stay anonymous.
   *
   * The OOXML schema places `<c:autoTitleDeleted>` on `<c:chart>`
   * (between `<c:title>` and `<c:plotArea>` per CT_Chart, ECMA-376
   * Part 1, §21.2.2.4); the writer always emits the element so the
   * rendered intent is explicit on roundtrip — Excel itself includes
   * it on every reference serialization.
   */
  autoTitleDeleted?: boolean
  /** Alternative text for screen readers (lands in xdr:cNvPr/@descr). */
  altText?: string
  /** Caption for the chart frame (lands in xdr:cNvPr/@title). */
  frameTitle?: string
  /**
   * Chart-level data labels applied to every series that does not set
   * its own {@link ChartSeries.dataLabels}. Pass a single
   * {@link ChartDataLabels} object to enable Excel's small in-chart
   * value/category annotations.
   */
  dataLabels?: ChartDataLabels
  /**
   * How Excel renders missing / blank cells in the source data. Maps
   * to `<c:dispBlanksAs val=".."/>` on `<c:chart>`. Default: `"gap"`
   * (the OOXML default Excel itself emits). Set `"zero"` to anchor the
   * line / bar to the X axis at missing points, or `"span"` to
   * connect across the gap on line and scatter charts. See
   * {@link ChartDisplayBlanksAs} for the accepted set.
   */
  dispBlanksAs?: ChartDisplayBlanksAs
  /**
   * Vary the color of each data point within the same series. Maps to
   * `<c:varyColors val=".."/>` on the chart-type element
   * (`<c:barChart>`, `<c:lineChart>`, `<c:pieChart>`, ...). Excel
   * exposes the same toggle under "Format Data Series → Fill →
   * Vary colors by point".
   *
   * Excel's per-family defaults differ:
   *   - `pie`, `doughnut`         → `true`  (each slice gets a unique color)
   *   - `bar`, `column`, `line`,
   *     `area`, `scatter`         → `false` (every point on a series
   *                                  shares one color)
   *
   * The writer falls back to those per-family defaults when the field
   * is omitted, so a fresh chart matches Excel's reference
   * serialization. Pin `true` on a single-series bar / column chart to
   * paint each bar a different color, or pin `false` on a doughnut to
   * collapse every wedge to the same color (Excel's "single color"
   * preset).
   *
   * The OOXML schema places `<c:varyColors>` on every chart-type
   * element except `surfaceChart`, `surface3DChart`, and `stockChart`.
   * Hucre's writer emits the element on every authored family, so
   * `varyColors` round-trips on bar / column / line / pie / doughnut /
   * area / scatter charts; surface / stock are not authored by hucre's
   * writer.
   */
  varyColors?: boolean
  /**
   * Scatter sub-style for `scatter` charts. Maps to
   * `<c:scatterChart><c:scatterStyle val=".."/></c:scatterChart>`.
   * Default: `"lineMarker"` (Excel's chart-picker default — straight
   * lines with markers). Pass `"smooth"` for Excel's "Scatter with
   * Smooth Lines", `"marker"` / `"none"` for "Scatter with Only
   * Markers", `"line"` for "Scatter with Straight Lines", and
   * `"smoothMarker"` for "Scatter with Smooth Lines and Markers". See
   * {@link ChartScatterStyle} for the full preset list.
   *
   * Ignored for every other chart kind — the OOXML schema places
   * `<c:scatterStyle>` exclusively on `<c:scatterChart>`. Use the
   * per-series {@link ChartSeries.smooth} flag to pick a curve on a
   * line chart or pin smoothing on individual scatter series.
   */
  scatterStyle?: ChartScatterStyle
  /**
   * Whether the chart only plots data from visible cells. Maps to
   * `<c:plotVisOnly val=".."/>` on `<c:chart>`. Mirrors Excel's
   * "Hidden and Empty Cells → Show data in hidden rows and columns"
   * checkbox: when the box is checked, hidden cells stay in the chart
   * and `plotVisOnly` is `false`; when unchecked (the Excel UI
   * default), hidden cells drop out and `plotVisOnly` is `true`.
   *
   * Default: `true` — the OOXML schema default and what every fresh
   * Excel chart emits. Set `false` to keep hidden rows / columns in
   * the rendered chart, useful when the source data range hides helper
   * cells or the dashboard's filter view should not affect the chart.
   *
   * The writer always emits the element so the rendered intent is
   * explicit on roundtrip — Excel itself includes it in every reference
   * serialization.
   */
  plotVisOnly?: boolean
  /**
   * Whether data labels are shown for points whose values exceed the
   * chart's maximum axis bound. Maps to `<c:showDLblsOverMax val=".."/>`
   * on `<c:chart>`. The element sits at the tail of CT_Chart (after
   * `<c:dispBlanksAs>` and before `<c:extLst>`).
   *
   * Default: `true` — the OOXML schema default. When the value axis
   * is auto-scaled the flag has no observable effect because no point
   * exceeds the max; the toggle only matters when the caller pinned a
   * tight `<c:max>` via {@link ChartAxisScale.max} and a series carries
   * values above it. Setting `false` matches Excel's "Format Axis →
   * Labels → Show data labels for values over maximum scale" checkbox
   * unchecked — the labels for the over-max points disappear while the
   * connector / line still draws above the plot area.
   *
   * The writer always emits the element so the rendered intent is
   * explicit on roundtrip — Excel itself includes it in every reference
   * serialization. Mirrors {@link plotVisOnly} / {@link dispBlanksAs}
   * (the other always-emitted chart-level toggles); a value pinned by
   * the caller round-trips identically through {@link cloneChart}.
   */
  showDLblsOverMax?: boolean
  /**
   * Whether the chart frame is drawn with rounded corners. Maps to
   * `<c:roundedCorners val=".."/>` on `<c:chartSpace>` (a sibling of
   * `<c:chart>`, not a child). Mirrors Excel's "Format Chart Area →
   * Border → Rounded corners" toggle.
   *
   * Default: `false` — the OOXML schema default and what every fresh
   * Excel chart emits. Set `true` to soften the chart frame's outer
   * edge, useful when matching a dashboard whose other charts already
   * carry the rounded look from a template.
   *
   * The writer always emits the element so the rendered intent is
   * explicit on roundtrip — Excel itself includes it in every reference
   * serialization.
   */
  roundedCorners?: boolean
  /**
   * Whether to render up / down bars between paired series on a line
   * chart. Maps to `<c:lineChart><c:upDownBars/></c:lineChart>` —
   * Excel's "Add Chart Element -> Up/Down Bars" toggle. The element
   * paints a vertical bar at each category whose top tracks the higher
   * series value and bottom tracks the lower one (typically used to
   * highlight open / close differences on a line-style stock chart).
   *
   * Only meaningful for `line` charts — the OOXML schema places
   * `<c:upDownBars>` on `CT_LineChart`, `CT_Line3DChart`, and
   * `CT_StockChart`; the writer never emits it on bar / column / pie /
   * doughnut / area / scatter, so the field is silently dropped on
   * those families. Default: `false` (no up / down bars; Excel's
   * reference serialization for a fresh line chart omits the element).
   *
   * The writer emits a default `<c:gapWidth val="150"/>` child to
   * mirror Excel's reference serialization — `150` is the OOXML
   * default for `CT_UpDownBars/gapWidth`. Pin
   * {@link upDownBarsGapWidth} to thin or widen the bars.
   */
  upDownBars?: boolean
  /**
   * Width of the gap between up / down bars as a percentage of the bar
   * width. Maps to `<c:lineChart><c:upDownBars><c:gapWidth val=".."/>
   * </c:upDownBars></c:lineChart>` — Excel's "Format Up Bars / Down
   * Bars -> Gap Width" slider. Accepted range: `0` – `500` (the OOXML
   * `ST_GapAmount` schema). Excel's default is `150` (each up/down
   * bar group's gap equals 1.5× the bar width); smaller values pack
   * the bars tighter, `0` removes the gap entirely.
   *
   * Only meaningful when {@link upDownBars} is `true` — the writer
   * silently drops the value on every other line chart configuration
   * (the OOXML schema places `<c:gapWidth>` on `CT_UpDownBars`, so
   * there is no slot for the value when the parent element is not
   * emitted). The writer also drops the field on bar / column / pie /
   * doughnut / area / scatter chart kinds for the same reason
   * {@link upDownBars} is line-only.
   *
   * Out-of-range or non-finite values fall back to the OOXML default
   * `150` so a fresh chart with a corrupt input still matches Excel's
   * reference serialization. Non-integer values round to the nearest
   * whole percent (Excel's UI accepts integer percentages only).
   *
   * Distinct from {@link gapWidth}: the bar-chart gap width controls
   * spacing between category groups on a `<c:barChart>`, while this
   * field controls the spacing between the up / down bars themselves
   * on a line chart. Both share the same `ST_GapAmount` schema range
   * but are independently scoped.
   */
  upDownBarsGapWidth?: number
  /**
   * Whether the line chart paints markers at each data point. Maps to
   * `<c:lineChart><c:marker val=".."/></c:lineChart>` — Excel's
   * "Line vs. Line with Markers" chart-type distinction at the
   * chart level. The flag is the chart-level visibility gate; per-
   * series {@link ChartSeries.marker} still picks the symbol / size /
   * color when this gate lets markers render.
   *
   * Default: `true` (the Excel reference behavior — every authored
   * line chart emits `<c:marker val="1"/>`, and hucre's writer mirrors
   * that for back-compat with existing renders). Set `false` to
   * suppress markers chart-wide (the "Line" preset look) — useful when
   * a templated dashboard line chart should render as a clean stroke
   * without the per-point dots.
   *
   * Only meaningful for `line` charts — the OOXML schema places
   * `<c:marker>` (the chart-level CT_Boolean variant) exclusively on
   * `CT_LineChart`. The `line3D` and `stock` chart-type elements have
   * no slot for it; the writer never authors those families, so the
   * field is silently dropped on every other chart kind (`bar` /
   * `column` / `pie` / `doughnut` / `area` / `scatter`).
   *
   * The writer always emits the element so the rendered intent is
   * explicit on roundtrip — Excel's reference serialization includes
   * `<c:marker>` on every line chart, and matching that contract keeps
   * the rendered shape stable. The reader collapses the default
   * `val="1"` (and absence) to `undefined` so a fresh chart and a
   * marker-on chart round-trip identically through {@link cloneChart};
   * only an explicit `val="0"` surfaces `false`.
   */
  showLineMarkers?: boolean
  /**
   * Built-in chart style preset. Maps to `<c:style val=".."/>` on
   * `<c:chartSpace>` (a sibling of `<c:chart>`, not a child). Mirrors
   * Excel's "Chart Design -> Chart Styles" gallery — each integer
   * picks one of the 48 numbered presets that cycle a colored
   * background, gridline density, border, and label styling across
   * the chart.
   *
   * Default: omitted — when the field is absent the writer skips the
   * element and Excel renders the chart with its application default
   * look. Set an integer in the OOXML range (1–48) to pin a preset;
   * out-of-range and non-integer values are silently dropped rather
   * than emit a token Excel would reject.
   *
   * Useful when matching a dashboard whose other charts already
   * carry a particular preset look from a template — clone-through
   * preserves the parsed value so a fresh chart and a templated chart
   * compose side by side without manual re-styling.
   */
  style?: number
  /**
   * Editing-locale hint. Maps to `<c:lang val=".."/>` on
   * `<c:chartSpace>` (a sibling of `<c:chart>`, not a child). The
   * value is an RFC-1766 / IETF BCP-47 culture name such as `en-US`,
   * `tr-TR`, or `de-DE` — Excel uses it to drive locale-sensitive
   * defaults within the chart (decimal / group separators on
   * unformatted axis ticks, default text font fallback, and the
   * locale recorded for any in-chart text runs).
   *
   * Default: omitted — when the field is absent the writer skips the
   * element and Excel falls back to the workbook's editing language.
   * Excel's reference serialization for a fresh chart authored on an
   * English locale emits `<c:lang val="en-US"/>`; the writer does
   * not pin a default so an unmarked chart and an `en-US` chart do
   * not silently diverge on roundtrip.
   *
   * Useful when restamping a templated chart for a different locale,
   * or carrying a translated dashboard's `tr-TR` / `de-DE` hint
   * through the parse → clone → write loop. Only well-formed culture
   * names are emitted — unrecognized shapes are silently dropped
   * rather than emit a token Excel would reject. The token has to
   * match `[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*` (the IETF language tag
   * subset `<c:lang>` accepts under `xsd:language`).
   */
  lang?: string
  /**
   * Date-system hint. Maps to `<c:date1904 val=".."/>` on
   * `<c:chartSpace>` (a sibling of `<c:chart>`, not a child). The flag
   * mirrors the host workbook's `<workbookPr date1904="1"/>` toggle —
   * `true` means the chart's date-axis values are interpreted under
   * the 1904 base (Excel for Mac's legacy epoch where day 0 falls on
   * 1904-01-01); `false` (the OOXML default) is the 1900 base.
   *
   * Default: omitted — when the field is absent the writer skips the
   * element entirely and Excel falls back to the workbook's date
   * system. Excel itself emits `<c:date1904 val="0"/>` on every
   * authored chart even under the 1900 base; the writer does not pin
   * that default so an unmarked chart re-parses to `undefined` (the
   * minimal-shape contract every other chart-space toggle follows).
   *
   * Useful when restamping a chart from a 1904-based template into a
   * 1900-based workbook (or vice versa) — pinning the field keeps the
   * chart's date references anchored to the source's epoch even after
   * the host changes. The value is emitted as `<c:date1904 val="1"/>`
   * for `true` and skipped (rather than `val="0"`) for `false` so the
   * writer's behavior matches absence — a re-parse drops the default
   * back to `undefined` either way.
   *
   * Note: `<c:date1904>` lives on `<c:chartSpace>` (per CT_ChartSpace
   * the element sits at the head of the sequence, before `<c:lang>`
   * and `<c:roundedCorners>`), not inside `<c:chart>` — the toggle
   * governs date interpretation across the whole chart document, not
   * just the plot area.
   */
  date1904?: boolean
  /**
   * Whether the chart paints a data table beneath the plot area. Maps
   * to `<c:plotArea><c:dTable>...</c:dTable></c:plotArea>` — Excel's
   * "Add Chart Element -> Data Table" toggle, which renders a small
   * table of the underlying series values alongside the plotted shape
   * for a quick read of the numbers behind the picture.
   *
   * Pass `true` to enable the table with Excel's reference defaults
   * (every border drawn, the outline frame on, and the legend keys
   * shown next to each series row). Pass an object to opt individual
   * children in or out — each field maps to the matching `<c:dTable>`
   * boolean child. Pass `false` (or omit the field) to suppress the
   * element entirely so the writer skips emission.
   *
   * Default: omitted — Excel renders no data table on a fresh chart.
   *
   * Only meaningful for chart families that have axes — `bar`, `column`,
   * `line`, `area`, and `scatter`. The OOXML schema places `<c:dTable>`
   * inside `<c:plotArea>` after the axes, and pie / doughnut have no
   * axes at all, so the field is silently dropped on those families.
   * See {@link ChartDataTable}.
   */
  dataTable?: boolean | ChartDataTable
  /**
   * Chart-space protection. Maps to `<c:chartSpace><c:protection>...
   * </c:protection>` (CT_Protection, ECMA-376 Part 1, §21.2.2.142) —
   * the chart-level lock that Excel honors when the parent worksheet
   * is itself protected via `<sheetProtection>`. Each of the five
   * `CT_Boolean` children (`<c:chartObject>`, `<c:data>`,
   * `<c:formatting>`, `<c:selection>`, `<c:userInterface>`) toggles a
   * separate interaction; `false` (the OOXML default) leaves the
   * action permitted and `true` locks it.
   *
   * Pass `true` to declare the bare `<c:protection/>` element with
   * every flag at its OOXML default `false` — equivalent to passing
   * `protection: {}`. Pass an object to opt individual flags in. Pass
   * `false` (or omit the field) to suppress the element entirely so
   * the writer skips emission.
   *
   * Default: omitted — Excel renders no `<c:protection>` element on
   * a fresh chart.
   *
   * Note: Excel only enforces these flags when the host worksheet is
   * itself protected (the chart inherits the sheet's protection
   * boundary). On an unprotected sheet the element round-trips
   * literally but has no observable runtime effect.
   *
   * The element sits on every chart family — pie / doughnut / bar /
   * column / line / area / scatter — because `<c:protection>` lives
   * on `<c:chartSpace>`, not inside `<c:plotArea>`, so axis-shape
   * has no bearing on whether the slot exists. See
   * {@link ChartProtection}.
   */
  protection?: boolean | ChartProtection
  /**
   * 3-D view configuration. Maps to `<c:chart><c:view3D>` (CT_View3D,
   * ECMA-376 Part 1, §21.2.2.228) — Excel's "3-D Rotation" pane,
   * which controls the X / Y rotation, height and depth percentages,
   * the right-angle-axes flag, and the perspective foreshortening
   * factor on 3D chart families.
   *
   * Pass an object to pin one or more of the six `CT_View3D` children;
   * each unspecified field falls back to Excel's per-family default
   * (the writer skips emission of any child the object leaves unset
   * so the rendered shape matches absence). Pass an empty object
   * (`{}`) to declare a bare `<c:view3D>` shell, useful for
   * round-trip parity with templates that author the element with no
   * children pinned. Omit the field to suppress the element entirely
   * so the writer skips emission.
   *
   * Default: omitted — Excel renders no `<c:view3D>` element on a
   * fresh chart and falls back to the per-family default rotation /
   * perspective.
   *
   * Although `<c:view3D>` is only meaningful on 3D chart families
   * (`bar3D`, `line3D`, `pie3D`, `area3D`, `surface3D`) and hucre's
   * writer authors only 2D families, the OOXML schema accepts the
   * element on every CT_Chart, so the writer pins it whenever the
   * caller provides a non-empty configuration — Excel silently
   * ignores it on 2D families. Useful primarily for round-tripping a
   * 3D template chart through {@link cloneChart}. See
   * {@link ChartView3D}.
   */
  view3D?: ChartView3D
  /**
   * 3-D floor thickness, in points. Maps to
   * `<c:chart><c:floor><c:thickness val="N"/></c:floor>` —
   * Excel's "Format Floor -> Floor" pane (the `<c:thickness>` child of
   * `CT_Surface`, ECMA-376 Part 1, §21.2.2.214). Excel renders the
   * floor as a flat plate beneath the plot area on 3D chart families;
   * pinning a positive value extrudes the plate to that depth so the
   * floor reads as a solid slab. Default: omitted — Excel renders no
   * `<c:floor>` element on a fresh chart and the per-family floor
   * default (no extrusion) applies.
   *
   * The OOXML schema (`ST_Thickness`, `xsd:unsignedInt`) accepts any
   * non-negative integer; Excel's UI exposes `0..100` under
   * "Format Floor -> Floor -> Thickness". Out-of-range or non-finite
   * inputs drop at write time rather than emit a token Excel's strict
   * validator would reject. The OOXML default `0` collapses to
   * `undefined` for symmetry with the writer's
   * {@link SheetChart.floorThickness} default — absence and `0` mean
   * the same thing on roundtrip.
   *
   * Although `<c:floor>` is only meaningful on 3D chart families
   * (`bar3D`, `line3D`, `pie3D`, `area3D`, `surface3D`) and hucre's
   * writer authors only 2D families, the OOXML schema accepts the
   * element on every CT_Chart, so the writer pins it whenever the
   * caller provides a positive thickness — Excel silently ignores it
   * on 2D families. Useful primarily for round-tripping a 3D template
   * chart through {@link cloneChart}. The element sits on `<c:chart>`
   * between `<c:view3D>` and `<c:sideWall>` / `<c:backWall>` /
   * `<c:plotArea>` per CT_Chart.
   */
  floorThickness?: number
  /**
   * 3-D side-wall thickness, in points. Maps to
   * `<c:chart><c:sideWall><c:thickness val="N"/></c:sideWall>` —
   * Excel's "Format Side Wall -> Side Wall" pane (the `<c:thickness>`
   * child of `CT_Surface`, ECMA-376 Part 1, §21.2.2.187). Excel
   * renders the side wall as a flat plate flanking the plot area on
   * 3D chart families; pinning a positive value extrudes the plate to
   * that depth so the wall reads as a solid slab. Default: omitted —
   * Excel renders no `<c:sideWall>` element on a fresh chart and the
   * per-family side-wall default (no extrusion) applies.
   *
   * The OOXML schema (`ST_Thickness`, `xsd:unsignedInt`) accepts any
   * non-negative integer; Excel's UI exposes `0..100` under
   * "Format Side Wall -> Side Wall -> Thickness". Out-of-range or
   * non-finite inputs drop at write time rather than emit a token
   * Excel's strict validator would reject. The OOXML default `0`
   * collapses to `undefined` for symmetry with the writer's
   * {@link SheetChart.sideWallThickness} default — absence and `0`
   * mean the same thing on roundtrip.
   *
   * Although `<c:sideWall>` is only meaningful on 3D chart families
   * (`bar3D`, `line3D`, `pie3D`, `area3D`, `surface3D`) and hucre's
   * writer authors only 2D families, the OOXML schema accepts the
   * element on every CT_Chart, so the writer pins it whenever the
   * caller provides a positive thickness — Excel silently ignores it
   * on 2D families. Useful primarily for round-tripping a 3D template
   * chart through {@link cloneChart}. The element sits on `<c:chart>`
   * between `<c:floor>` and `<c:backWall>` / `<c:plotArea>` per
   * CT_Chart; mirrors {@link SheetChart.view3D} as a chart-level 3D
   * styling knob.
   */
  sideWallThickness?: number
  /**
   * 3-D back-wall thickness, in points. Maps to
   * `<c:chart><c:backWall><c:thickness val="N"/></c:backWall>` —
   * Excel's "Format Back Wall -> Back Wall" pane (the `<c:thickness>`
   * child of `CT_Surface`, ECMA-376 Part 1, §21.2.2.214). Excel renders
   * the back wall as a flat plate behind the plot area on 3D chart
   * families; pinning a positive value extrudes the plate to that depth
   * so the wall reads as a solid slab. Default: omitted — Excel renders
   * no `<c:backWall>` element on a fresh chart and the per-family
   * back-wall default (no extrusion) applies.
   *
   * The OOXML schema (`ST_Thickness`, `xsd:unsignedInt`) accepts any
   * non-negative integer; Excel's UI exposes `0..100` under
   * "Format Back Wall -> Back Wall -> Thickness". Out-of-range or
   * non-finite inputs drop at write time rather than emit a token
   * Excel's strict validator would reject. The OOXML default `0`
   * collapses to `undefined` for symmetry with the writer's
   * {@link SheetChart.backWallThickness} default — absence and `0` mean
   * the same thing on roundtrip.
   *
   * Although `<c:backWall>` is only meaningful on 3D chart families
   * (`bar3D`, `line3D`, `pie3D`, `area3D`, `surface3D`) and hucre's
   * writer authors only 2D families, the OOXML schema accepts the
   * element on every CT_Chart, so the writer pins it whenever the
   * caller provides a positive thickness — Excel silently ignores it
   * on 2D families. Useful primarily for round-tripping a 3D template
   * chart through {@link cloneChart}. The element sits on `<c:chart>`
   * between `<c:sideWall>` and `<c:plotArea>` per CT_Chart — `<c:floor>`
   * /  `<c:sideWall>` / `<c:backWall>` are independent siblings on
   * `<c:chart>`.
   */
  backWallThickness?: number
  /**
   * Per-axis configuration rendered alongside the plot area. The `x`
   * axis is the category axis for bar/column/line/area (or the bottom
   * value axis for scatter); the `y` axis is the value axis. Ignored
   * for `pie` and `doughnut` charts because they have no axes in
   * OOXML.
   *
   * `title` maps to a `<c:title>` element nested inside the matching
   * `<c:catAx>` / `<c:valAx>`. Pass an empty string or omit the entry
   * to skip the title — Excel renders no axis label by default.
   *
   * `gridlines` toggles `<c:majorGridlines>` / `<c:minorGridlines>`.
   * Omitting the field skips both — useful when porting a clean look
   * across cloned charts. Set `major: true` to draw the heavier
   * reference lines that Excel shows by default on the value axis;
   * `minor: true` adds the lighter half-step lines.
   *
   * `scale` pins the value axis to explicit `<c:min>` / `<c:max>` /
   * `<c:majorUnit>` / `<c:minorUnit>` / `<c:logBase>` bounds. Excel
   * auto-computes any field omitted from the object. Bar/column/line/
   * area charts apply scaling to the Y axis (`<c:valAx>`); scatter
   * charts apply it to whichever axis the field is set on.
   *
   * `numberFormat` pins the tick-label format via `<c:numFmt>` —
   * useful when the cloned chart needs a different format from the
   * source data range (e.g. forcing `"0.00%"` on a percentage chart
   * whose underlying cells are stored as decimals).
   *
   * `tickLblSkip` and `tickMarkSkip` thin out a crowded category axis.
   * Both map to category-axis-only OOXML elements (`<c:tickLblSkip>` /
   * `<c:tickMarkSkip>` on `CT_CatAx` / `CT_DateAx`); they have no slot
   * on `<c:valAx>` and are silently ignored on the value axis or on
   * scatter charts (whose two axes are both value axes).
   *
   * `hidden` collapses the axis line, tick marks, and tick labels off
   * the rendered chart by emitting `<c:delete val="1"/>`. Maps to
   * Excel's "Format Axis -> Axis Options -> Labels -> Show axis" toggle
   * (and the matching context-menu "Delete" action). Useful for
   * minimal "sparkline-style" dashboard tiles where only the data
   * series should remain visible.
   */
  axes?: {
    /** Category axis (bar/column/line/area) or X value axis (scatter). */
    x?: AxisFormatting & {
      title?: string
      gridlines?: ChartAxisGridlines
      scale?: ChartAxisScale
      numberFormat?: ChartAxisNumberFormat
      /**
       * Major tick-mark style. Maps to
       * `<c:catAx><c:majorTickMark val=".."/></c:catAx>` (or
       * `<c:valAx>` for scatter). Default: `"out"` — Excel's reference
       * serialization. See {@link ChartAxisTickMark}.
       */
      majorTickMark?: ChartAxisTickMark
      /**
       * Minor tick-mark style. Maps to
       * `<c:catAx><c:minorTickMark val=".."/></c:catAx>` (or
       * `<c:valAx>` for scatter). Default: `"none"` — Excel's
       * reference serialization. See {@link ChartAxisTickMark}.
       */
      minorTickMark?: ChartAxisTickMark
      /**
       * Tick-label position. Maps to
       * `<c:catAx><c:tickLblPos val=".."/></c:catAx>` (or
       * `<c:valAx>` for scatter). Default: `"nextTo"` — Excel's
       * reference serialization. See {@link ChartAxisTickLabelPosition}.
       */
      tickLblPos?: ChartAxisTickLabelPosition
      /**
       * Reverse the axis plotting order. Maps to
       * `<c:scaling><c:orientation val="maxMin"/></c:scaling>` —
       * Excel's "Categories in reverse order" / "Values in reverse
       * order" toggle. Default: `false` (the OOXML `"minMax"` default).
       *
       * On a category axis, reversing flips the order in which
       * categories are drawn (right-to-left on a column chart, top-to-
       * bottom on a bar chart). On a value axis, reversing flips the
       * numeric direction so the maximum sits at the origin and the
       * minimum at the far end. Useful when porting templates that
       * pin a specific reading direction (e.g. dates on a horizontal
       * bar chart with the most recent at the top).
       */
      reverse?: boolean
      /**
       * Show every Nth tick label on a category axis. `1` (the OOXML
       * default) shows every label; `2` shows every other one; `3`
       * shows every third, and so on. Maps to
       * `<c:catAx><c:tickLblSkip val="N"/></c:catAx>`. Only meaningful
       * for bar / column / line / area charts (whose X axis is
       * `<c:catAx>`); silently ignored for scatter (both axes are
       * value axes) and pie / doughnut (no axes at all). Accepted
       * range: positive integers 1..32767 (the OOXML
       * `ST_SkipIntervals` schema). Values outside the range or
       * non-positive are dropped at write time.
       */
      tickLblSkip?: number
      /**
       * Show every Nth tick mark on a category axis. Same `1`-default
       * semantics as {@link tickLblSkip} but for the short tick lines
       * Excel paints alongside each label. Maps to
       * `<c:catAx><c:tickMarkSkip val="N"/></c:catAx>`. Same
       * scope-restriction as `tickLblSkip` — category axes only.
       */
      tickMarkSkip?: number
      /**
       * Distance between the tick labels and the axis line on a
       * category axis, expressed as a percentage of the default
       * spacing. `100` (the OOXML default) renders Excel's reference
       * spacing; lower values pull the labels in towards the axis,
       * higher values push them out. Maps to
       * `<c:catAx><c:lblOffset val="N"/></c:catAx>`. Only meaningful
       * for bar / column / line / area charts (whose X axis is
       * `<c:catAx>`); silently ignored for scatter (both axes are
       * value axes) and pie / doughnut (no axes at all). Accepted
       * range: `0..1000` (the OOXML `ST_LblOffsetPercent` schema).
       * Values outside the range are dropped at write time.
       */
      lblOffset?: number
      /**
       * Suppress Excel's automatic multi-level category labels. Maps
       * to `<c:catAx><c:noMultiLvlLbl val=".."/></c:catAx>`. The OOXML
       * default `false` (Excel groups labels into tiers when the
       * category range spans multiple columns / rows); set `true` to
       * flatten every category into a single line of labels regardless
       * of the source range's shape. Mirrors Excel's "Format Axis ->
       * Multi-level Category Labels" checkbox (the checkbox is the
       * inverse — checked means tiered labels, i.e.
       * `noMultiLvlLbl: false`).
       *
       * Only meaningful for bar / column / line / area charts (whose X
       * axis is `<c:catAx>`); silently ignored for scatter (both axes
       * are value axes) and pie / doughnut (no axes at all). The OOXML
       * schema places the element on `CT_CatAx` only — `CT_ValAx`,
       * `CT_DateAx`, and `CT_SerAx` reject it.
       */
      noMultiLvlLbl?: boolean
      /**
       * Automatic axis-type detection on a category axis. Maps to
       * `<c:catAx><c:auto val=".."/></c:catAx>` (CT_CatAx, ECMA-376
       * Part 1, §21.2.2.7). The OOXML default `true` lets Excel inspect
       * the axis labels and decide at render time whether to treat the
       * axis as a discrete category axis or a chronological date axis.
       *
       * Set `false` to pin the axis as a literal category axis — Excel
       * keeps every label as-is regardless of whether the cells parse as
       * dates or numerics. Useful when porting a template that pins the
       * "Text axis" radio button under "Format Axis -> Axis Options ->
       * Axis Type" so a date-shaped category range still renders as a
       * flat category axis without any chronological grouping.
       *
       * Only meaningful for bar / column / line / area charts (whose X
       * axis is `<c:catAx>`); silently ignored for scatter (both axes
       * are value axes) and pie / doughnut (no axes at all). The OOXML
       * schema places the element on `CT_CatAx` only — `CT_ValAx`,
       * `CT_DateAx`, and `CT_SerAx` reject it. Mirrors how the writer
       * always emits Excel's reference `<c:auto val="1"/>` on a stock
       * chart and only flips the value when the caller explicitly
       * pins `auto: false`.
       */
      auto?: boolean
      /**
       * Horizontal alignment of the tick labels on a category axis —
       * `"ctr"` (center, the OOXML default), `"l"` (left), or `"r"`
       * (right). Maps to `<c:catAx><c:lblAlgn val=".."/></c:catAx>`.
       * Useful when category labels are wrapped onto multiple lines
       * and the default centered alignment looks ragged against a
       * column chart's left-aligned bars. Excel's UI exposes the
       * three presets under "Format Axis -> Alignment" on a category
       * axis only.
       *
       * Only meaningful for bar / column / line / area charts (whose X
       * axis is `<c:catAx>`); silently ignored for scatter (both axes
       * are value axes) and pie / doughnut (no axes at all). The OOXML
       * schema (`ST_LblAlgn`) restricts the value to the three tokens
       * above; unknown tokens are dropped at write time. See
       * {@link ChartAxisLabelAlign}.
       */
      lblAlgn?: ChartAxisLabelAlign
      /**
       * Hide the entire axis (line, tick marks, tick labels). Maps to
       * `<c:catAx><c:delete val="1"/></c:catAx>` (or the matching
       * `<c:valAx>` element on scatter). Default: `false` — Excel
       * paints the axis. Set `true` to collapse a noisy axis off a
       * sparkline-style dashboard tile.
       *
       * Excel still reserves the layout slot the axis would have
       * occupied, so a hidden category axis on a column chart leaves a
       * thin gap at the bottom of the plot area where the labels would
       * have rendered — pair with `<c:layout>` overrides on the parent
       * `<c:plotArea>` if you need to reclaim that space (hucre does
       * not surface a layout knob today; the writer falls back to
       * Excel's auto-layout in either case).
       *
       * The flag is silently ignored on `pie` / `doughnut` charts
       * because the OOXML schema places no axes on those families.
       */
      hidden?: boolean
      /**
       * Where the perpendicular axis crosses this axis along its own
       * range. Maps to `<c:catAx><c:crosses val=".."/></c:catAx>` (or
       * `<c:valAx>` for scatter). Default: `"autoZero"` — Excel's
       * reference serialization, the perpendicular axis crosses at zero
       * on a value axis or at the first category on a category axis.
       *
       * Set `"min"` / `"max"` to pin the perpendicular axis to the low
       * / high end of this axis (Excel's "Format Axis -> Axis Options
       * -> Vertical axis crosses" toggle). Mutually exclusive with
       * {@link crossesAt} — when both are set the writer favours
       * `crossesAt`. Silently ignored on `pie` / `doughnut` charts
       * because the OOXML schema places no axes on those families. See
       * {@link ChartAxisCrosses}.
       */
      crosses?: ChartAxisCrosses
      /**
       * Numeric crossing position. Maps to
       * `<c:catAx><c:crossesAt val=".."/></c:catAx>` (or `<c:valAx>` for
       * scatter). When set, takes precedence over {@link crosses}
       * because the OOXML schema (`CT_CatAx` / `CT_ValAx`) places the
       * two elements in an XSD choice — only one may appear at a time.
       *
       * The literal value is preserved (including `0`, which is
       * distinct from the `"autoZero"` default — `crossesAt: 0` pins
       * the crossing point to the numeric value zero, while `crosses:
       * "autoZero"` defers to Excel's auto-placement). Non-finite
       * inputs (`NaN`, `Infinity`) drop at write time. Silently ignored
       * on `pie` / `doughnut` charts.
       */
      crossesAt?: number
      /**
       * Built-in display-unit preset for the X axis. Maps to
       * `<c:valAx><c:dispUnits><c:builtInUnit val=".."/></c:dispUnits></c:valAx>`.
       *
       * Only meaningful for `scatter` charts — both axes there are value
       * axes (`<c:valAx>`), so `<c:dispUnits>` slots onto the X axis as
       * well. The OOXML schema places the element exclusively on
       * `CT_ValAx`, so the writer drops the field on every other family
       * (the X axis on bar / column / line / area is a category axis,
       * which rejects `<c:dispUnits>`; pie / doughnut have no axes at
       * all). Pass a {@link ChartAxisDispUnit} preset directly as a
       * shorthand for `{ unit: ".." }`; pass an object to opt into the
       * automatic unit annotation via `showLabel: true`.
       *
       * See {@link ChartAxisDispUnits} for the surfaced shape and
       * {@link ChartAxisDispUnit} for the accepted preset tokens.
       */
      dispUnits?: ChartAxisDispUnits | ChartAxisDispUnit
      /**
       * Cross-between mode for the X axis. Maps to
       * `<c:valAx><c:crossBetween val=".."/></c:valAx>`.
       *
       * Only meaningful for `scatter` charts — both axes there are
       * value axes (`<c:valAx>`), so `<c:crossBetween>` slots onto the
       * X axis as well. The OOXML schema places the element exclusively
       * on `CT_ValAx`, so the writer drops the field on every other
       * family (the X axis on bar / column / line / area is a category
       * axis, which rejects `<c:crossBetween>`; pie / doughnut have no
       * axes at all). See {@link ChartAxisCrossBetween}.
       */
      crossBetween?: ChartAxisCrossBetween
    }
    /** Value axis. */
    y?: AxisFormatting & {
      title?: string
      gridlines?: ChartAxisGridlines
      scale?: ChartAxisScale
      numberFormat?: ChartAxisNumberFormat
      /**
       * Major tick-mark style for the value axis. Maps to
       * `<c:valAx><c:majorTickMark val=".."/></c:valAx>`. Default:
       * `"out"`. See {@link ChartAxisTickMark}.
       */
      majorTickMark?: ChartAxisTickMark
      /**
       * Minor tick-mark style for the value axis. Maps to
       * `<c:valAx><c:minorTickMark val=".."/></c:valAx>`. Default:
       * `"none"`. See {@link ChartAxisTickMark}.
       */
      minorTickMark?: ChartAxisTickMark
      /**
       * Tick-label position for the value axis. Maps to
       * `<c:valAx><c:tickLblPos val=".."/></c:valAx>`. Default:
       * `"nextTo"`. See {@link ChartAxisTickLabelPosition}.
       */
      tickLblPos?: ChartAxisTickLabelPosition
      /**
       * Hide the entire value axis (line, tick marks, tick labels).
       * Maps to `<c:valAx><c:delete val="1"/></c:valAx>`. Default:
       * `false`. See {@link SheetChart.axes.x.hidden} for the full
       * semantics — the value-axis flag mirrors the X-axis flag.
       */
      hidden?: boolean
      /**
       * Reverse the value axis plotting order. Maps to
       * `<c:valAx><c:scaling><c:orientation val="maxMin"/></c:scaling></c:valAx>`.
       * Default: `false` (the OOXML `"minMax"` default).
       *
       * Mirrors {@link SheetChart.axes.x.reverse} for the value axis —
       * setting `true` flips the numeric direction so the maximum sits
       * at the origin and the minimum at the far end.
       */
      reverse?: boolean
      /**
       * Where the perpendicular axis crosses the value axis along its
       * own range. Maps to `<c:valAx><c:crosses val=".."/></c:valAx>`.
       * Default: `"autoZero"`. Mirrors
       * {@link SheetChart.axes.x.crosses} for the value axis. Mutually
       * exclusive with {@link crossesAt} — when both are set the writer
       * favours `crossesAt`. See {@link ChartAxisCrosses}.
       */
      crosses?: ChartAxisCrosses
      /**
       * Numeric crossing position for the value axis. Maps to
       * `<c:valAx><c:crossesAt val=".."/></c:valAx>`. Mirrors
       * {@link SheetChart.axes.x.crossesAt} — when set, takes
       * precedence over {@link crosses}.
       */
      crossesAt?: number
      /**
       * Built-in display-unit preset for the value axis. Maps to
       * `<c:valAx><c:dispUnits><c:builtInUnit val=".."/></c:dispUnits></c:valAx>`.
       *
       * Excel exposes the same dropdown under "Format Axis -> Display
       * units" — every numeric tick label is divided by the preset's
       * scale before being rendered, so a chart whose source range
       * stores raw amounts (e.g. `1_500_000`) can show compact tick
       * labels (`1.5` with an optional "Millions" annotation) without
       * modifying the underlying cells. The OOXML schema places the
       * element exclusively on `CT_ValAx`, so the writer drops the
       * field on `pie` / `doughnut` charts (no axes at all). Pass a
       * {@link ChartAxisDispUnit} preset directly as a shorthand for
       * `{ unit: ".." }`; pass an object to opt into the automatic
       * unit annotation via `showLabel: true`.
       *
       * See {@link ChartAxisDispUnits} for the surfaced shape and
       * {@link ChartAxisDispUnit} for the accepted preset tokens.
       */
      dispUnits?: ChartAxisDispUnits | ChartAxisDispUnit
      /**
       * Cross-between mode for the value axis. Maps to
       * `<c:valAx><c:crossBetween val=".."/></c:valAx>`.
       *
       * The Y axis is a value axis on every chart family that has axes —
       * bar / column / line / area / scatter — so the override always
       * takes effect on those families. Pie / doughnut have no axes at
       * all, so the field is silently dropped on those families. See
       * {@link ChartAxisCrossBetween}.
       */
      crossBetween?: ChartAxisCrossBetween
    }
  }
}

/**
 * Chart kind reported by {@link Chart.kinds}. Mirrors the OOXML
 * chart-type element local names (`c:barChart`, `c:lineChart`, ...).
 * A single chart can mix multiple kinds (combo chart), in which case
 * every kind appears in `kinds` in the order it's declared.
 */
export type ChartKind =
  | "bar"
  | "bar3D"
  | "line"
  | "line3D"
  | "pie"
  | "pie3D"
  | "doughnut"
  | "area"
  | "area3D"
  | "scatter"
  | "bubble"
  | "radar"
  | "surface"
  | "surface3D"
  | "stock"
  | "ofPie"

/**
 * A single series surfaced from a parsed chart.
 *
 * Field semantics mirror what {@link ChartSeries} accepts on the write
 * side, so a `ChartSeriesInfo` returned by {@link Chart.series} can be
 * used as the basis for cloning a chart with new bindings.
 *
 * `valuesRef` and `categoriesRef` are the raw `<c:f>` formula strings
 * extracted from the chart XML — typically sheet-qualified A1 ranges
 * like `"Sheet1!$B$2:$B$10"`. They may be `undefined` when the series
 * embeds literal numbers (`<c:numLit>`) instead of referencing a range.
 */
export interface ChartSeriesInfo {
  /** Chart kind that owns this series (matches {@link Chart.kinds}). */
  kind: ChartKind
  /** 0-based position inside the chart-type element. */
  index: number
  /** Series name pulled from `<c:tx>` (literal `<c:v>` or strRef cache). */
  name?: string
  /** Raw `<c:f>` for `<c:val>` / `<c:yVal>`. */
  valuesRef?: string
  /** Raw `<c:f>` for `<c:cat>` / `<c:xVal>`. */
  categoriesRef?: string
  /** 6-digit RGB hex from `<c:spPr><a:solidFill><a:srgbClr val>`. */
  color?: ChartColor
  /**
   * Series-level data labels parsed from the `<c:ser><c:dLbls>` block.
   * Falls back to the chart-level {@link Chart.dataLabels} when this
   * series carries no override of its own.
   */
  dataLabels?: ChartDataLabelsInfo
  /**
   * Smoothed-line flag pulled from `<c:ser><c:smooth val=".."/>`.
   * Surfaces only on `line` / `scatter` series — the OOXML schema places
   * `<c:smooth>` exclusively on `CT_LineSer` and `CT_ScatterSer`. `false`
   * collapses to `undefined` because it matches the OOXML default and
   * round-trips identically with absence of the field.
   */
  smooth?: boolean
  /**
   * Line stroke pulled from `<c:ser><c:spPr><a:ln>` — preset dash
   * pattern and width in points. Surfaces only on `line` / `scatter`
   * series so a dashed-stroke template round-trips through
   * `parseChart` → {@link cloneChart} → `writeXlsx`. Field semantics
   * mirror the write-side {@link ChartLineStroke}, so the value can be
   * fed straight into a clone without transformation.
   */
  stroke?: ChartLineStroke
  /**
   * Marker styling parsed from `<c:ser><c:marker>`. Surfaces only on
   * `line` / `scatter` series — the OOXML schema places `<c:marker>`
   * exclusively on `CT_LineSer` and `CT_ScatterSer`. Empty marker
   * blocks (no symbol, size, or color) collapse to `undefined` so a
   * round-trip keeps the read-side shape minimal. Field semantics
   * mirror the write-side {@link ChartMarker}, so the value can be
   * fed straight into {@link cloneChart} without transformation.
   */
  marker?: ChartMarker
  /**
   * Invert-if-negative flag pulled from
   * `<c:ser><c:invertIfNegative val=".."/>`. Surfaces only on `bar`
   * (and `bar3D`) series — the OOXML schema places
   * `<c:invertIfNegative>` exclusively on `CT_BarSer` / `CT_Bar3DSer`.
   * `false` collapses to `undefined` because it matches the OOXML
   * default and round-trips identically with absence of the field.
   */
  invertIfNegative?: boolean
  /**
   * Slice explosion (in percent of the radius) pulled from
   * `<c:ser><c:explosion val=".."/>`. Surfaces only on `pie`,
   * `pie3D`, `doughnut`, and `ofPie` series — the OOXML schema
   * places `<c:explosion>` exclusively on `CT_PieSer` (which is
   * shared across the pie family via `EG_PieSer`). The OOXML
   * default `0` collapses to `undefined` because absence and `0`
   * round-trip identically through the writer's elision logic.
   */
  explosion?: number
  /**
   * Per-data-point overrides parsed from `<c:ser><c:dPt>` (CT_DPt,
   * ECMA-376 Part 1, §21.2.2.52). Empty array collapses to `undefined`.
   * See {@link ChartDataPoint} for the per-field shape.
   */
  dataPoints?: ChartDataPoint[]
  /**
   * Per-series trendlines parsed from `<c:ser><c:trendline>`
   * (CT_Trendline, ECMA-376 Part 1, §21.2.2.211). Empty array collapses
   * to `undefined`. See {@link ChartTrendline} for the per-field shape.
   */
  trendlines?: ChartTrendline[]
  /**
   * Per-series error bars parsed from `<c:ser><c:errBars>`
   * (CT_ErrBars, ECMA-376 Part 1, §21.2.2.55). Empty array collapses to
   * `undefined`. See {@link ChartErrorBars} for the per-field shape.
   */
  errorBars?: ChartErrorBars[]
  /**
   * Bubble size reference (third numeric reference) parsed from
   * `<c:ser><c:bubbleSize>` on bubble series. Surfaces only on `bubble`
   * series — the OOXML schema places `<c:bubbleSize>` exclusively on
   * `CT_BubbleSer`.
   */
  bubbleSizeRef?: string
  /**
   * 3D shape variant parsed from `<c:ser><c:shape val=".."/>` on bar3D
   * series. Surfaces only on `bar3D` series. See {@link ChartShape3D}
   * for the accepted tokens.
   */
  shape3D?: ChartShape3D
}

/**
 * Read-side mirror of {@link ChartDataLabels}. Exposes the same toggle
 * fields parsed from `<c:dLbls>` so a `ChartSeriesInfo` returned by
 * `parseChart` can be fed straight into {@link cloneChart} without
 * transformation.
 */
export interface ChartDataLabelsInfo extends DataFormatting {
  showValue?: boolean
  showCategoryName?: boolean
  showSeriesName?: boolean
  showPercent?: boolean
  /**
   * Mirror of {@link ChartDataLabels.showLegendKey}. Surfaces `true`
   * only when the source `<c:dLbls>` block pinned
   * `<c:showLegendKey val="1"/>` (Excel's "Format Data Labels ->
   * Legend Key" checkbox). The OOXML default `false` collapses to
   * `undefined` so absence and the default round-trip identically
   * through {@link cloneChart}.
   */
  showLegendKey?: boolean
  position?: ChartDataLabelPosition
  separator?: string
  /**
   * Mirror of {@link ChartDataLabels.numberFormat}. Surfaces the
   * `<c:numFmt formatCode=".." sourceLinked=".."/>` parsed from the
   * source `<c:dLbls>` block — Excel's "Format Data Labels -> Number"
   * panel pin. Same shape as the axis-side
   * {@link ChartAxisNumberFormat} so the parsed value can be fed
   * straight back into {@link cloneChart} or {@link writeXlsx} without
   * transformation. Absent when the source data-labels block has no
   * `<c:numFmt>` element or when the parsed `formatCode` is missing /
   * empty.
   */
  numberFormat?: ChartAxisNumberFormat
  /**
   * Mirror of {@link ChartDataLabels.showLeaderLines}. Surfaces the
   * `<c:showLeaderLines val=".."/>` flag parsed from the source
   * `<c:dLbls>` block — Excel's "Format Data Labels -> Show Leader
   * Lines" checkbox.
   *
   * The OOXML default is `true`. Surfaces `false` only when the source
   * pinned `<c:showLeaderLines val="0"/>`; absence and the default
   * `val="1"` collapse to `undefined` so a re-parse of a writer that
   * omits the element matches a re-parse of one that pins the default
   * explicitly.
   *
   * The element only appears on pie / doughnut data-labels per the
   * OOXML schema (`EG_DLbls` is scoped to `CT_PieChart` /
   * `CT_DoughnutChart`); the parser surfaces it on every chart family
   * the source emits it for so a templated chart can round-trip
   * cleanly even when the chart-type element ends up coerced.
   */
  showLeaderLines?: boolean
}

/**
 * Cell-anchored placement for a chart on its host sheet.
 *
 * Mirrors the `<xdr:from>` / `<xdr:to>` pair on the drawing-layer
 * `xdr:twoCellAnchor` (or the `<xdr:from>` alone for a
 * `xdr:oneCellAnchor`). Coordinates are 0-based row/col indices into
 * the worksheet — identical to the convention used by
 * {@link SheetImage.anchor} and {@link SheetChart.anchor}, so a parsed
 * `ChartAnchor` slots straight back into the writer's shape.
 *
 * `to` is optional because Excel also supports `xdr:oneCellAnchor`
 * (chart pinned to a single cell with intrinsic size).
 * `xdr:absoluteAnchor` (EMU-positioned) does not surface here — those
 * charts are reported with `anchor` undefined.
 */
export interface ChartAnchor {
  /** Top-left cell (`<xdr:from>`). */
  from: { row: number; col: number; colOff?: number; rowOff?: number }
  /** Bottom-right cell (`<xdr:to>`). Omitted for one-cell anchors. */
  to?: { row: number; col: number; colOff?: number; rowOff?: number }
}

/**
 * Major / minor gridline visibility for a chart axis.
 *
 * Excel paints horizontal or vertical reference lines across the plot
 * area, anchored to the major or minor tick marks of an axis. The
 * presence of `<c:majorGridlines>` / `<c:minorGridlines>` inside an
 * `<c:catAx>` or `<c:valAx>` toggles them on; absence of the element
 * means the gridline is off (Excel's default for the value axis is
 * major-on/minor-off, but the OOXML serialization is explicit either
 * way — the writer mirrors what the model says).
 */
export interface ChartAxisGridlines {
  /** Whether the axis declares `<c:majorGridlines>`. */
  major?: boolean
  /** Whether the axis declares `<c:minorGridlines>`. */
  minor?: boolean
}

/**
 * Per-axis metadata pulled from the chart's `<c:catAx>` / `<c:valAx>`
 * elements.
 *
 * Surfaces the structural pieces that dashboard cloning needs to
 * preserve through a `parseChart` → {@link cloneChart} → `writeXlsx`
 * round-trip — currently the axis title and the gridline visibility.
 */
/**
 * Value-axis scaling pulled from `<c:scaling>` — bounds plus tick
 * spacing. Excel reports a numeric scale for any value-axis chart;
 * absent on category axes (`<c:catAx>` tolerates `<c:scaling>` but
 * populates only `<c:orientation>` there).
 *
 * All four numeric fields are optional — a chart may declare any
 * subset and Excel auto-computes the rest. Hucre surfaces only the
 * explicitly declared values, so a round-trip cannot accidentally pin
 * an axis to numbers Excel would otherwise have inferred.
 */
export interface ChartAxisScale {
  /** `<c:min>` — value where the axis starts. */
  min?: number
  /** `<c:max>` — value where the axis ends. */
  max?: number
  /** `<c:majorUnit>` — spacing between major tick marks. Must be > 0. */
  majorUnit?: number
  /** `<c:minorUnit>` — spacing between minor tick marks. Must be > 0. */
  minorUnit?: number
  /**
   * `<c:logBase>` — log base for a logarithmic scale. Excel restricts
   * this to 2–1000; the parser does not enforce that range, but the
   * writer rejects values outside it.
   */
  logBase?: number
}

/**
 * Axis number-format spec pulled from `<c:numFmt>`. Mirrors what Excel
 * emits for tick labels — an OOXML number-format code (e.g.
 * `"#,##0"`, `"0.00%"`, `"$#,##0.00"`) and a `sourceLinked` flag that
 * tells Excel whether to inherit the cell number format from the
 * underlying data range.
 */
export interface ChartAxisNumberFormat {
  /** OOXML format code (e.g. `"#,##0"`, `"0.00%"`). */
  formatCode: string
  /**
   * When `true`, Excel ignores `formatCode` and pulls the format
   * straight from the source data range. Defaults to `false` when
   * omitted — the pinned `formatCode` wins.
   */
  sourceLinked?: boolean
}

/**
 * Axis tick-mark style — where Excel paints the short tick lines that
 * mark major or minor unit boundaries on a category or value axis.
 *
 * Maps to the OOXML `ST_TickMark` enumeration which sits inside
 * `<c:catAx>` / `<c:valAx>` / `<c:dateAx>` / `<c:serAx>` as
 * `<c:majorTickMark val=".."/>` and `<c:minorTickMark val=".."/>`:
 *
 * - `"none"`  — no tick marks rendered at all.
 * - `"in"`    — tick marks point inward (toward the plot area).
 * - `"out"`   — tick marks point outward (away from the plot area).
 *               OOXML default for `<c:majorTickMark>`.
 * - `"cross"` — tick marks straddle the axis line.
 *
 * Excel's UI exposes the same four presets under "Format Axis →
 * Tick Marks → Major type / Minor type". The OOXML default for
 * `<c:minorTickMark>` is `"none"` (Excel's UI also defaults to "None"
 * for the minor type on a freshly-drawn axis).
 */
export type ChartAxisTickMark = "none" | "in" | "out" | "cross"

/**
 * Axis tick-label position — where Excel paints the numeric / category
 * labels relative to the axis line.
 *
 * Maps to the OOXML `ST_TickLblPos` enumeration which sits inside
 * `<c:catAx>` / `<c:valAx>` / `<c:dateAx>` / `<c:serAx>` as
 * `<c:tickLblPos val=".."/>`:
 *
 * - `"nextTo"` — labels sit alongside the axis line at the closest
 *                edge of the plot area. OOXML default.
 * - `"low"`    — labels pinned to the low end of the perpendicular
 *                axis (left for value axes, bottom for category axes).
 *                Useful when the axis crosses elsewhere but labels
 *                should stay anchored to the chart edge.
 * - `"high"`   — mirror of `"low"`; labels pinned to the high end.
 * - `"none"`   — no labels rendered. Excel's UI exposes this as
 *                "Format Axis → Labels → Label Position → None".
 */
export type ChartAxisTickLabelPosition = "nextTo" | "low" | "high" | "none"

/**
 * Horizontal alignment for category-axis tick labels — where Excel
 * anchors each label inside its allocated cell along the axis.
 *
 * Maps to the OOXML `ST_LblAlgn` enumeration which sits inside
 * `<c:catAx>` / `<c:dateAx>` as `<c:lblAlgn val=".."/>`. The element
 * does not exist on `<c:valAx>` / `<c:serAx>`:
 *
 * - `"ctr"` — labels centered along the axis. OOXML default and what
 *             Excel paints on a freshly-drawn category axis.
 * - `"l"`   — labels pinned to the left edge of their slot. Useful for
 *             multi-line wrapped labels on a column chart that should
 *             align flush with the leftmost gridline.
 * - `"r"`   — labels pinned to the right edge of their slot.
 *
 * Excel's UI exposes the three presets under "Format Axis ->
 * Alignment -> Text alignment" on a category axis. Pie / doughnut and
 * scatter charts have no category axis, so the field is dropped on
 * those families.
 */
export type ChartAxisLabelAlign = "ctr" | "l" | "r"

/**
 * Axis crossing position — where the perpendicular axis crosses this
 * axis along its own range. Maps to the OOXML `ST_Crosses` enumeration
 * which sits inside `<c:catAx>` / `<c:valAx>` / `<c:dateAx>` /
 * `<c:serAx>` as `<c:crosses val=".."/>`:
 *
 * - `"autoZero"` — the perpendicular axis crosses at zero on a value
 *                  axis (or at the first category on a category axis).
 *                  OOXML default and Excel's reference serialization on
 *                  every freshly-drawn axis.
 * - `"min"`      — the perpendicular axis crosses at the low end of
 *                  this axis (Excel's "Format Axis -> Vertical axis
 *                  crosses -> Automatic / At minimum value" toggle).
 * - `"max"`      — the perpendicular axis crosses at the high end.
 *
 * `<c:crosses>` and `<c:crossesAt>` are mutually exclusive in the OOXML
 * schema (CT_Crosses sits in an XSD choice with CT_Double). The writer
 * favours `crossesAt` whenever the caller pins it; `crosses` is the
 * fallback when only the semantic toggle is set.
 */
export type ChartAxisCrosses = "autoZero" | "min" | "max"

/**
 * Whether the perpendicular axis crosses BETWEEN data points or AT the
 * midpoint of each category on a value axis. Maps to the OOXML
 * `ST_CrossBetween` enumeration which sits inside `<c:valAx>` as
 * `<c:crossBetween val=".."/>`. The element is value-axis-only — the
 * OOXML schema places `<c:crossBetween>` exclusively on `CT_ValAx`, so
 * `<c:catAx>` / `<c:dateAx>` / `<c:serAx>` reject it:
 *
 * - `"between"` — the perpendicular axis crosses between data points,
 *                 leaving a half-category gap on each end of the plot
 *                 area. Excel's reference serialization on bar / column
 *                 charts (so bars sit inside their category slot rather
 *                 than straddling the value-axis line) and the writer's
 *                 default on bar / column / line / area today.
 * - `"midCat"`  — the perpendicular axis crosses at the midpoint of
 *                 each category, so data points (line markers / area
 *                 fill anchors / scatter points) sit ON the
 *                 perpendicular-axis ticks rather than between them.
 *                 Excel's reference serialization on scatter charts —
 *                 useful when porting line / area templates whose first
 *                 / last data point should land flush with the value
 *                 axis instead of inside the plot area.
 *
 * Excel's UI does not expose the toggle as a checkbox — Excel computes
 * it from the chart family on insertion — but Excel preserves the
 * element on round-trip, and a template that pins a non-default value
 * should round-trip through `parseChart -> cloneChart -> writeXlsx`
 * without flattening.
 */
export type ChartAxisCrossBetween = "between" | "midCat"

/**
 * Built-in display-unit preset on a value axis — Excel's "Format Axis ->
 * Display units" dropdown. Every numeric tick label is divided by the
 * preset's scale before being rendered, so a chart whose source range
 * stores raw amounts (e.g. `1_500_000`) can display compact tick labels
 * (`1.5` with a "Millions" annotation) without modifying the underlying
 * cells.
 *
 * Maps to the OOXML `ST_BuiltInUnit` enumeration which sits inside
 * `<c:dispUnits>` on `<c:valAx>` as `<c:builtInUnit val=".."/>`. The
 * tokens mirror Excel's UI labels:
 *
 * - `"hundreds"`         — divide by 1e2.
 * - `"thousands"`        — divide by 1e3.
 * - `"tenThousands"`     — divide by 1e4.
 * - `"hundredThousands"` — divide by 1e5.
 * - `"millions"`         — divide by 1e6.
 * - `"tenMillions"`      — divide by 1e7.
 * - `"hundredMillions"`  — divide by 1e8.
 * - `"billions"`         — divide by 1e9.
 * - `"trillions"`        — divide by 1e12.
 *
 * The OOXML schema also allows a custom numeric divisor via
 * `<c:custUnit val=".."/>`; that variant is not surfaced here — pass a
 * built-in preset instead. Pie / doughnut charts have no value axes, so
 * the field is silently dropped on those families. Category axes
 * (`<c:catAx>`) reject `<c:dispUnits>` entirely, so `dispUnits` only
 * surfaces on the value-axis side of bar / column / line / area
 * charts (the Y axis) and on both axes of scatter charts (both are
 * value axes).
 */
export type ChartAxisDispUnit =
  | "hundreds"
  | "thousands"
  | "tenThousands"
  | "hundredThousands"
  | "millions"
  | "tenMillions"
  | "hundredMillions"
  | "billions"
  | "trillions"

/**
 * Display-unit configuration for a value axis. Maps to the
 * `<c:dispUnits>` element on `<c:valAx>` per ECMA-376 Part 1, §21.2.2.32
 * (CT_ValAx → CT_DispUnits). The element rescales the numeric tick
 * labels by the chosen preset (e.g. `"millions"` divides every label by
 * 1e6) and optionally prints the unit annotation on the chart.
 *
 * The OOXML schema places `<c:builtInUnit>` and `<c:custUnit>` in an
 * `xsd:choice` — exactly one of the two may appear inside `<c:dispUnits>`.
 * Hucre exposes both: pin {@link unit} to pick one of the named OOXML
 * presets (the common path — Excel's "Display units → Hundreds /
 * Thousands / ..." dropdown), or pin {@link custUnit} to declare an
 * arbitrary numeric divisor (Excel's "Display units → Other" path).
 * When both fields are pinned, `custUnit` wins on emit because the
 * OOXML schema forbids emitting both children — the more specific
 * numeric divisor takes precedence so a caller can append a custom unit
 * to a cloned source without manually pruning the inherited preset.
 *
 * `<c:dispUnitsLbl>` is also intentionally minimal: when `showLabel` is
 * `true` the writer emits a bare `<c:dispUnitsLbl/>` so Excel paints its
 * default "Millions" / "Thousands" / ... annotation alongside the axis;
 * the rich-text label customization (`<a:p>` / `<a:r>` inside
 * `<c:dispUnitsLbl>`) is not surfaced. Callers needing a custom label
 * string can layer it on later.
 */
export interface ChartAxisDispUnits {
  /**
   * OOXML `ST_BuiltInUnit` token — the preset divisor. Maps to
   * `<c:dispUnits><c:builtInUnit val=".."/></c:dispUnits>`. Mutually
   * exclusive with {@link custUnit} per the OOXML schema; when both are
   * pinned, `custUnit` wins on emit. Required when `custUnit` is
   * absent — a `ChartAxisDispUnits` object with neither field pinned
   * collapses to no element on emit.
   */
  unit?: ChartAxisDispUnit
  /**
   * Custom numeric divisor — Excel's "Display units → Other" path.
   * Maps to `<c:dispUnits><c:custUnit val=".."/></c:dispUnits>` (CT_Double
   * per the OOXML schema). The divisor rescales every tick label by the
   * given factor (e.g. `1000` divides labels by 1 000, the same as the
   * `"thousands"` preset; `86400` converts seconds to days).
   *
   * Mutually exclusive with {@link unit} per the OOXML `xsd:choice` —
   * when both are pinned, `custUnit` wins on emit. Must be a finite
   * positive number; `0`, negative, non-finite (`NaN`, `Infinity`), and
   * non-number inputs drop silently rather than emit a token Excel
   * would refuse.
   */
  custUnit?: number
  /**
   * Whether to print Excel's automatic display-unit annotation
   * alongside the axis (e.g. "Millions" for `unit: "millions"`). Maps
   * to the presence of `<c:dispUnitsLbl/>` inside `<c:dispUnits>`.
   * Default: `false` (no label rendered, the divisor still applies).
   */
  showLabel?: boolean
  /**
   * Optional custom annotation text for the display-unit label. Maps
   * to `<c:dispUnitsLbl><c:tx><c:rich><a:p><a:r><a:t>...</a:t></a:r></a:p></c:rich></c:tx></c:dispUnitsLbl>`.
   * When pinned, the writer emits the full rich-text block (instead of
   * the bare `<c:dispUnitsLbl/>` placeholder used when only `showLabel`
   * is `true`) so Excel paints the caller-supplied string in place of
   * the default "Millions" / "Thousands" / etc. annotation.
   *
   * Default: omitted — the writer falls back to the bare placeholder
   * when {@link showLabel} is `true`, or skips the label entirely when
   * {@link showLabel} is unset.
   *
   * Empty / whitespace-only strings collapse to `undefined` so the
   * writer never emits an empty `<a:t/>` Excel would render as a
   * zero-width annotation.
   */
  customLabel?: string
}

export interface ChartAxisInfo extends AxisFormatting {
  /** Plain-text title from the axis's `<c:title>`. Omitted when absent. */
  title?: string
  /**
   * Major / minor gridline visibility. Omitted when neither
   * `<c:majorGridlines>` nor `<c:minorGridlines>` is declared on the
   * axis (i.e. Excel's "no gridlines" state for both).
   */
  gridlines?: ChartAxisGridlines
  /**
   * Numeric scaling (`<c:min>` / `<c:max>` / `<c:majorUnit>` /
   * `<c:minorUnit>` / `<c:logBase>`). Omitted when the axis declared
   * none of those children — Excel auto-computes the bounds in that
   * case and the reader leaves the inference up to the consumer.
   */
  scale?: ChartAxisScale
  /**
   * Tick-label number format (`<c:numFmt>`). Omitted when the axis
   * does not declare one. Mirrors `formatCode` / `sourceLinked` on
   * the writer side.
   */
  numberFormat?: ChartAxisNumberFormat
  /**
   * Major tick-mark style pulled from `<c:majorTickMark>`. Omitted
   * when absent or when the axis declared the OOXML default `"out"` —
   * absence and the default round-trip identically through
   * {@link cloneChart}, so collapsing the default keeps the parsed
   * shape minimal. See {@link ChartAxisTickMark}.
   */
  majorTickMark?: ChartAxisTickMark
  /**
   * Minor tick-mark style pulled from `<c:minorTickMark>`. Omitted
   * when absent or when the axis declared the OOXML default `"none"`.
   * See {@link ChartAxisTickMark}.
   */
  minorTickMark?: ChartAxisTickMark
  /**
   * Tick-label position pulled from `<c:tickLblPos>`. Omitted when
   * absent or when the axis declared the OOXML default `"nextTo"` —
   * absence and the default round-trip identically through
   * {@link cloneChart}, so collapsing the default keeps the parsed
   * shape minimal. See {@link ChartAxisTickLabelPosition}.
   */
  tickLblPos?: ChartAxisTickLabelPosition
  /**
   * Reverse-axis flag pulled from
   * `<c:scaling><c:orientation val=".."/></c:scaling>`. Surfaces `true`
   * only when the axis pinned `"maxMin"` (Excel's "Categories /
   * Values in reverse order" toggle); the OOXML default `"minMax"`
   * collapses to `undefined` so absence and the default round-trip
   * identically through {@link cloneChart}. Mirrors the writer-side
   * {@link SheetChart.axes.x.reverse} field, so a parsed value slots
   * straight back into a clone target without transformation.
   */
  reverse?: boolean
  /**
   * Tick-label skip interval pulled from `<c:tickLblSkip val=".."/>`.
   * Surfaces only on category axes (`<c:catAx>` / `<c:dateAx>`) — the
   * OOXML schema does not place this element on `<c:valAx>`. The
   * default `1` (show every label) collapses to `undefined` so absence
   * and the default round-trip identically through {@link cloneChart}.
   * Out-of-range values (non-positive or > 32767) are dropped rather
   * than fabricated.
   */
  tickLblSkip?: number
  /**
   * Tick-mark skip interval pulled from `<c:tickMarkSkip val=".."/>`.
   * Same scope (category axes only) and default-collapse semantics as
   * {@link tickLblSkip}.
   */
  tickMarkSkip?: number
  /**
   * Label offset pulled from `<c:lblOffset val=".."/>`, expressed as a
   * percentage of the default axis-label spacing. Surfaces only on
   * category axes (`<c:catAx>` / `<c:dateAx>`) — the OOXML schema
   * (`ST_LblOffsetPercent`) does not place this element on `<c:valAx>`
   * or `<c:serAx>`. The default `100` (Excel's reference spacing)
   * collapses to `undefined` so absence and the default round-trip
   * identically through {@link cloneChart}. Accepted range is `0..1000`;
   * out-of-range values are dropped rather than fabricated.
   */
  lblOffset?: number
  /**
   * Tick-label horizontal alignment pulled from `<c:lblAlgn val=".."/>`.
   * Surfaces only on category axes (`<c:catAx>` / `<c:dateAx>`) — the
   * OOXML schema (`ST_LblAlgn`) does not place this element on
   * `<c:valAx>` or `<c:serAx>`. The default `"ctr"` (Excel's reference
   * centered alignment) collapses to `undefined` so absence and the
   * default round-trip identically through {@link cloneChart}. Unknown
   * tokens drop to `undefined` rather than fabricate a value the
   * writer would never emit. See {@link ChartAxisLabelAlign}.
   */
  lblAlgn?: ChartAxisLabelAlign
  /**
   * Multi-level-label suppression flag pulled from
   * `<c:noMultiLvlLbl val=".."/>`. Surfaces `true` only when the axis
   * pinned `val="1"` (Excel's "Multi-level Category Labels" checkbox
   * unchecked — every category collapses onto one line). The OOXML
   * default `val="0"` (and absence of the element) collapse to
   * `undefined` so absence and the default round-trip identically
   * through {@link cloneChart}.
   *
   * Surfaces only on category axes (`<c:catAx>`) — the OOXML schema
   * places the element on `CT_CatAx` exclusively (it has no slot on
   * `CT_ValAx`, `CT_DateAx`, or `CT_SerAx`). The reader accepts the
   * OOXML truthy / falsy spellings (`"1"` / `"true"` / `"0"` /
   * `"false"`); unknown values and missing `val` attributes drop to
   * `undefined`.
   */
  noMultiLvlLbl?: boolean
  /**
   * Automatic axis-type detection flag pulled from
   * `<c:auto val=".."/>`. Surfaces `false` only when the axis pinned
   * `val="0"` (Excel's "Text axis" radio under "Format Axis -> Axis
   * Options -> Axis Type" — Excel keeps every label as-is regardless
   * of whether the cells parse as dates / numerics). The OOXML default
   * `val="1"` (and absence of the element) collapse to `undefined` so
   * absence and the default round-trip identically through
   * {@link cloneChart}.
   *
   * Surfaces only on category axes (`<c:catAx>`) — the OOXML schema
   * places the element on `CT_CatAx` exclusively. The reader accepts
   * the OOXML truthy / falsy spellings (`"1"` / `"true"` / `"0"` /
   * `"false"`); unknown values and missing `val` attributes drop to
   * `undefined`.
   */
  auto?: boolean
  /**
   * Axis hidden flag pulled from `<c:delete val=".."/>`. Surfaces
   * `true` when the axis pinned `val="1"` (Excel's "Format Axis ->
   * Show axis = off" toggle). The OOXML default `val="0"` (and absence
   * of the element) collapse to `undefined` so absence and the default
   * round-trip identically through {@link cloneChart}. The reader
   * accepts the OOXML truthy / falsy spellings (`"1"` / `"true"` /
   * `"0"` / `"false"`); unknown values and missing `val` attributes
   * drop to `undefined`.
   */
  hidden?: boolean
  /**
   * Semantic crossing position pulled from `<c:crosses val=".."/>`.
   * Surfaces only when the axis pinned a non-default token — the OOXML
   * default `"autoZero"` collapses to `undefined` so absence and the
   * default round-trip identically through {@link cloneChart}. Unknown
   * tokens drop rather than fabricate a value the writer would never
   * emit. See {@link ChartAxisCrosses}.
   *
   * Mutually exclusive with {@link crossesAt} in the OOXML schema —
   * when both elements appear on the same axis (a malformed template),
   * the reader keeps `crossesAt` and drops `crosses` to mirror the
   * writer's preference.
   */
  crosses?: ChartAxisCrosses
  /**
   * Numeric crossing position pulled from `<c:crossesAt val=".."/>`.
   * Surfaces the literal value Excel paints — `0` is preserved (it is a
   * valid pin, distinct from the `"autoZero"` default). Non-numeric
   * `val` attributes drop to `undefined` rather than fabricate a value
   * the writer would never emit.
   *
   * Mutually exclusive with {@link crosses} in the OOXML schema (CT_Double
   * sits in an XSD choice with CT_Crosses). When both elements appear on
   * the same axis (a malformed template) the reader keeps `crossesAt`
   * and drops `crosses` to mirror the writer's preference.
   */
  crossesAt?: number
  /**
   * Built-in display-unit preset pulled from
   * `<c:dispUnits><c:builtInUnit val=".."/><c:dispUnitsLbl?/></c:dispUnits>`.
   * Surfaces only on value axes — the OOXML schema places `<c:dispUnits>`
   * exclusively on `CT_ValAx`, so `<c:catAx>` / `<c:dateAx>` / `<c:serAx>`
   * never carry one. The reader keeps the parsed `unit` token and the
   * presence of `<c:dispUnitsLbl>` (`showLabel`); the OOXML alternative
   * `<c:custUnit val=".."/>` (custom numeric divisor) and any rich-text
   * `<c:dispUnitsLbl>` body are intentionally not surfaced.
   *
   * The OOXML schema accepts the nine `ST_BuiltInUnit` tokens listed in
   * {@link ChartAxisDispUnit}; unknown tokens drop to `undefined` rather
   * than fabricate a value the writer would never emit. Absence
   * (and any unrecognized payload) collapses to `undefined` so a
   * round-trip leaves Excel's default "no display unit" state untouched.
   */
  dispUnits?: ChartAxisDispUnits
  /**
   * Cross-between mode pulled from `<c:crossBetween val=".."/>`.
   * Surfaces only on value axes — the OOXML schema places the element
   * exclusively on `CT_ValAx`, so `<c:catAx>` / `<c:dateAx>` /
   * `<c:serAx>` never carry one. Unknown / typo'd tokens drop to
   * `undefined` rather than fabricate a value the writer would never
   * emit; absence likewise collapses to `undefined` so a chart that
   * inherited Excel's default still round-trips minimally through
   * {@link cloneChart}. See {@link ChartAxisCrossBetween}.
   */
  crossBetween?: ChartAxisCrossBetween
}

/**
 * A chart anchored on a sheet via the sheet's drawing part.
 *
 * Charts come from `xl/charts/chartN.xml`. Hucre exposes the
 * structural metadata needed to recognize, introspect, and clone the
 * chart; the chart body is preserved verbatim through roundtrip.
 */
/**
 * Legend placement reported by {@link Chart.legend}.
 *
 * Values mirror the {@link SheetChart.legend} options on the writer
 * side, so a parsed legend position slots straight back into a clone
 * target. `false` is reported when the chart explicitly omits the
 * legend element (Excel's "no legend" state); `undefined` means the
 * chart did not declare a legend at all.
 */
export type ChartLegendPosition = "top" | "bottom" | "left" | "right" | "topRight"

/**
 * Bar/column grouping reported by {@link Chart.barGrouping}.
 *
 * Pulled from `<c:barChart><c:grouping val="..."/></c:barChart>`.
 * `"standard"` is the OOXML value for non-stacked, non-percent layouts
 * — it is excluded here because the writer's
 * {@link SheetChart.barGrouping} models the same default as the
 * absence of the field. Only the stacked variants surface, which is
 * what callers need to detect when cloning a stacked template.
 */
export type ChartBarGrouping = "clustered" | "stacked" | "percentStacked"

/**
 * Line/area grouping reported by {@link Chart.lineGrouping} and
 * {@link Chart.areaGrouping}.
 *
 * Pulled from `<c:lineChart><c:grouping val="..."/></c:lineChart>` or
 * `<c:areaChart><c:grouping val="..."/></c:areaChart>`. Only the
 * stacked variants surface — `"standard"` is the OOXML default and
 * is collapsed to `undefined` for symmetry with the writer's
 * {@link SheetChart.lineGrouping} / {@link SheetChart.areaGrouping}
 * defaults.
 */
export type ChartLineAreaGrouping = "stacked" | "percentStacked"

export interface Chart extends ChartFormatting {
  /** Chart-type elements present in `<c:plotArea>`, in declaration order. */
  kinds: ChartKind[]
  /** Number of `<c:ser>` series across every chart-type element. */
  seriesCount: number
  /** Plain-text title pulled from `<c:title>`, when present. */
  title?: string
  /**
   * Per-series metadata across every chart-type element, in
   * declaration order. Empty when the chart has no `<c:ser>` children.
   */
  series?: ChartSeriesInfo[]
  /**
   * Cell anchor pulled from the host drawing's `<xdr:twoCellAnchor>` /
   * `<xdr:oneCellAnchor>`. Undefined when the drawing positions the
   * chart with `<xdr:absoluteAnchor>` (EMU-positioned, no cell anchor)
   * or when the drawing's anchor element is missing the `from` block.
   */
  anchor?: ChartAnchor
  /**
   * Alternative text for screen readers, pulled from the host drawing's
   * `<xdr:graphicFrame><xdr:cNvPr @descr>`. Lives on the drawing rather
   * than in `chartN.xml`, which is why it arrives alongside
   * {@link anchor} rather than from the chart part itself.
   */
  altText?: string
  /**
   * Caption on the chart frame, from `<xdr:cNvPr @title>`. Distinct from
   * {@link title}, which is the `<c:title>` rendered above the plot area.
   */
  frameTitle?: string
  /**
   * Legend placement pulled from `<c:legend><c:legendPos val=".."/>`.
   * Reported as `false` when the chart explicitly omits the legend
   * element (Excel's "no legend" state). `undefined` means the chart
   * did not declare a legend at all — Excel falls back to its default
   * placement in that case.
   */
  legend?: false | ChartLegendPosition
  /**
   * Auto-title-deleted flag pulled from `<c:chart><c:autoTitleDeleted
   * val=".."/>`. Reflects Excel's "the user explicitly deleted the
   * auto-generated title" state — single-series charts where Excel
   * normally synthesises a title from the series name leave the flag
   * `false` (the OOXML default) so the auto-title can render; clicking
   * "Delete" on that auto-title flips it to `true` and suppresses the
   * synthesis even though no `<c:title>` element is emitted.
   *
   * The flag is independent of {@link title} — a chart with an explicit
   * `<c:title>` typically pins `false` (the user has not deleted the
   * auto-title because they overrode it with a literal one), while a
   * chart with no `<c:title>` may be `true` (auto-title suppressed)
   * or `false` (auto-title not suppressed; Excel may still synthesise
   * one for a single-series chart).
   *
   * The OOXML default `false` collapses to `undefined` so absence and
   * `<c:autoTitleDeleted val="0"/>` round-trip identically through
   * {@link cloneChart} — only an explicit `<c:autoTitleDeleted val="1"/>`
   * surfaces `true`. The reader accepts the OOXML truthy / falsy
   * spellings (`"1"` / `"true"` / `"0"` / `"false"`); unknown values
   * and missing `val` attributes drop to `undefined`.
   */
  autoTitleDeleted?: boolean
  /**
   * Grouping pulled from the first `<c:barChart>` element, when the
   * chart has one. Surfaces only the stacked variants — the OOXML
   * `"standard"` / `"clustered"` values both round-trip cleanly to
   * the writer's `"clustered"` default, but only the explicit
   * `clustered` value is reported here for symmetry with the writer's
   * {@link SheetChart.barGrouping} field.
   */
  barGrouping?: ChartBarGrouping
  /**
   * Grouping pulled from the first `<c:lineChart>` element, when the
   * chart has one. Surfaces only `"stacked"` / `"percentStacked"` —
   * the OOXML `"standard"` value is the writer default and collapses
   * to `undefined` here.
   */
  lineGrouping?: ChartLineAreaGrouping
  /**
   * Grouping pulled from the first `<c:areaChart>` element, when the
   * chart has one. Surfaces only `"stacked"` / `"percentStacked"` —
   * the OOXML `"standard"` value is the writer default and collapses
   * to `undefined` here.
   */
  areaGrouping?: ChartLineAreaGrouping
  /**
   * Drop-lines flag pulled from the first `<c:lineChart>` /
   * `<c:areaChart>` element's `<c:dropLines/>` child. Reflects
   * Excel's "Add Chart Element -> Lines -> Drop Lines" toggle. The
   * element is bare (it has no `val` attribute) — its mere presence
   * paints the connector lines, so this field surfaces `true` when the
   * element is present and `undefined` when it is absent.
   *
   * The OOXML schema places `<c:dropLines>` exclusively on
   * `<c:lineChart>`, `<c:line3DChart>`, `<c:areaChart>`, and
   * `<c:area3DChart>`. Surfaces `undefined` on every other chart
   * family.
   */
  dropLines?: boolean
  /**
   * High-low-lines flag pulled from the first `<c:lineChart>`
   * element's `<c:hiLowLines/>` child. Reflects Excel's "Add Chart
   * Element -> Lines -> High-Low Lines" toggle. Like `<c:dropLines>`,
   * the element is bare — its mere presence paints the connectors, so
   * this field surfaces `true` when the element is present and
   * `undefined` when it is absent.
   *
   * The OOXML schema places `<c:hiLowLines>` exclusively on
   * `<c:lineChart>`, `<c:line3DChart>`, and `<c:stockChart>`. Surfaces
   * `undefined` on every other chart family.
   */
  hiLowLines?: boolean
  /**
   * Series-lines flag pulled from the first `<c:barChart>` /
   * `<c:ofPieChart>` element's `<c:serLines/>` child. Reflects Excel's
   * "Add Chart Element -> Lines -> Series Lines" toggle — connector
   * lines drawn between paired data points across consecutive series in
   * a stacked bar / column chart. Like `<c:dropLines>` /
   * `<c:hiLowLines>`, the element is bare — its mere presence paints
   * the connectors, so this field surfaces `true` when the element is
   * present and `undefined` when it is absent.
   *
   * The OOXML schema places `<c:serLines>` exclusively on
   * `<c:barChart>` and `<c:ofPieChart>`. Surfaces `undefined` on every
   * other chart family.
   */
  serLines?: boolean
  /**
   * Chart-level data label defaults parsed from the first chart-type
   * element's `<c:dLbls>` block. Series-level overrides on
   * {@link ChartSeriesInfo.dataLabels} take precedence.
   */
  dataLabels?: ChartDataLabelsInfo
  /**
   * Per-axis metadata. `x` corresponds to the chart's `<c:catAx>`
   * (category axis on bar/column/line/area) or the first `<c:valAx>`
   * on scatter. `y` corresponds to the value axis. Both fields are
   * omitted on charts that have no axes (e.g. pie/doughnut) or when
   * neither axis carries a title.
   */
  axes?: {
    x?: ChartAxisInfo
    y?: ChartAxisInfo
  }
  /**
   * Doughnut hole size pulled from the chart's `<c:doughnutChart>
   * <c:holeSize val=".."/>`, expressed as a percentage of the outer
   * radius (1–99). Omitted on non-doughnut charts and on doughnut
   * charts that do not declare the element.
   */
  holeSize?: number
  /**
   * Bar/column gap width pulled from the first `<c:barChart>` /
   * `<c:bar3DChart>` element's `<c:gapWidth val=".."/>`, expressed as a
   * percentage of the bar width. Range: 0–500. The OOXML default of
   * `150` collapses to `undefined` so absence and the default
   * round-trip identically — symmetric with how the writer's
   * {@link SheetChart.gapWidth} treats the absence of the field.
   * Omitted on non-bar / non-column charts.
   */
  gapWidth?: number
  /**
   * Bar/column series overlap pulled from the first `<c:barChart>` /
   * `<c:bar3DChart>` element's `<c:overlap val=".."/>`, expressed as a
   * percentage of the bar width. Range: -100..100. The OOXML default of
   * `0` collapses to `undefined` so absence and the default round-trip
   * identically — symmetric with how the writer's
   * {@link SheetChart.overlap} treats the absence of the field.
   * Omitted on non-bar / non-column charts.
   */
  overlap?: number
  /**
   * Pie / doughnut starting angle in degrees pulled from the first
   * `<c:pieChart>` / `<c:doughnutChart>` element's
   * `<c:firstSliceAng val=".."/>`. Range: 0–360. `0` collapses to
   * `undefined` because it is the OOXML default (first slice at the
   * 12 o'clock position) — the writer's
   * {@link SheetChart.firstSliceAng} treats the absence of the field
   * the same way. Omitted on non-pie / non-doughnut charts.
   */
  firstSliceAng?: number
  /**
   * How the chart renders missing / blank cells, pulled from
   * `<c:chart><c:dispBlanksAs val=".."/>`. The OOXML default of
   * `"gap"` collapses to `undefined` so absence and the default
   * round-trip identically through {@link cloneChart} — symmetric with
   * the writer's {@link SheetChart.dispBlanksAs} field. Surfaces
   * `"zero"` and `"span"` literally; unknown values are dropped rather
   * than fabricated.
   */
  dispBlanksAs?: ChartDisplayBlanksAs
  /**
   * Vary-colors-by-point flag pulled from the first chart-type
   * element's `<c:varyColors val=".."/>`. Reflects Excel's
   * per-family default by collapsing matching values to `undefined`:
   *
   *   - On `pie`, `pie3D`, `doughnut`, `ofPie` charts, the OOXML
   *     default is `true` — `<c:varyColors val="1"/>` and absence both
   *     collapse to `undefined`; only an explicit `<c:varyColors val="0"/>`
   *     surfaces `false`.
   *   - On every other chart family the OOXML default is `false` —
   *     `<c:varyColors val="0"/>` and absence both collapse to
   *     `undefined`; only an explicit `<c:varyColors val="1"/>`
   *     surfaces `true`.
   *
   * The asymmetric collapse keeps the parsed shape minimal — a pure
   * round-trip of a stock chart returns no `varyColors` field, while
   * a template that overrides the per-family default surfaces the
   * non-default value so {@link cloneChart} can carry it through.
   * Omitted on chart families that have no `<c:varyColors>` slot
   * (`surface`, `surface3D`, `stock`).
   */
  varyColors?: boolean
  /**
   * Scatter sub-style pulled from `<c:scatterChart><c:scatterStyle
   * val=".."/></c:scatterChart>`. Reflects which of Excel's six XY
   * scatter presets the chart was authored with — `"none"`, `"line"`,
   * `"lineMarker"`, `"marker"`, `"smooth"`, or `"smoothMarker"`. The
   * OOXML default `"marker"` collapses to `undefined` (Excel's reference
   * serialization actually emits `"lineMarker"` even at the UI default,
   * so the reader does not pin a default of its own — both `"marker"`
   * and `"lineMarker"` surface literally so a clone preserves what the
   * template said).
   *
   * Omitted on every chart family except `scatter`; the OOXML schema
   * places `<c:scatterStyle>` exclusively on `<c:scatterChart>`.
   */
  scatterStyle?: ChartScatterStyle
  /**
   * Plot-visible-only flag pulled from
   * `<c:chart><c:plotVisOnly val=".."/>`. Reflects Excel's "Hidden and
   * Empty Cells → Show data in hidden rows and columns" toggle (the
   * checkbox is the inverse of this flag — checked means `false`,
   * unchecked means `true`).
   *
   * The OOXML default `true` collapses to `undefined` so absence and
   * the default round-trip identically through {@link cloneChart} —
   * only an explicit `<c:plotVisOnly val="0"/>` surfaces `false`. The
   * reader accepts the OOXML truthy / falsy spellings (`"1"` / `"true"`
   * / `"0"` / `"false"`); unknown values and missing `val` attributes
   * drop to `undefined`.
   */
  plotVisOnly?: boolean
  /**
   * Show-data-labels-over-max flag pulled from
   * `<c:chart><c:showDLblsOverMax val=".."/>`. Reflects Excel's "Format
   * Axis → Labels → Show data labels for values over maximum scale"
   * checkbox — when the box is unchecked, labels are suppressed for any
   * point whose value exceeds the pinned `<c:max>` axis bound and the
   * field surfaces `false`.
   *
   * The OOXML default `true` collapses to `undefined` so absence and
   * the default round-trip identically through {@link cloneChart} —
   * only an explicit `<c:showDLblsOverMax val="0"/>` surfaces `false`.
   * The reader accepts the OOXML truthy / falsy spellings (`"1"` /
   * `"true"` / `"0"` / `"false"`); unknown values and missing `val`
   * attributes drop to `undefined`. Mirrors the parsing semantics of
   * {@link plotVisOnly}.
   *
   * `<c:showDLblsOverMax>` lives on `<c:chart>` at the tail of CT_Chart
   * (after `<c:dispBlanksAs>` and before `<c:extLst>`). The toggle has
   * no observable effect on a chart whose value axis auto-scales (no
   * point exceeds the auto-computed max); it only matters when the
   * caller pinned a tighter axis ceiling.
   */
  showDLblsOverMax?: boolean
  /**
   * Rounded-corners flag pulled from
   * `<c:chartSpace><c:roundedCorners val=".."/>`. Reflects Excel's
   * "Format Chart Area → Border → Rounded corners" toggle, which paints
   * the chart frame with rounded edges instead of the default square
   * border.
   *
   * The OOXML default `false` collapses to `undefined` so absence and
   * the default round-trip identically through {@link cloneChart} —
   * only an explicit `<c:roundedCorners val="1"/>` surfaces `true`.
   * The reader accepts the OOXML truthy / falsy spellings (`"1"` /
   * `"true"` / `"0"` / `"false"`); unknown values and missing `val`
   * attributes drop to `undefined`.
   *
   * Note: `<c:roundedCorners>` lives on `<c:chartSpace>`, not inside
   * `<c:chart>` — the toggle styles the outer frame, not the plot area.
   */
  roundedCorners?: boolean
  /**
   * Up / down bars flag pulled from the first `<c:lineChart>` element's
   * `<c:upDownBars>` child. Reflects Excel's "Add Chart Element ->
   * Up/Down Bars" toggle on a line chart — vertical bars connecting
   * paired series at each category, typically used to visualize open /
   * close differences on a line-style stock chart.
   *
   * Surfaces `true` whenever the element is present (with or without
   * the optional `<c:upBars>` / `<c:downBars>` children — the per-bar
   * styling is not modelled at this layer). The optional
   * `<c:gapWidth>` child is surfaced separately via
   * {@link upDownBarsGapWidth}. Absence collapses to `undefined`. Only
   * line-flavored chart types surface the field; the OOXML schema
   * places `<c:upDownBars>` on `CT_LineChart`, `CT_Line3DChart`, and
   * `CT_StockChart`, so the reader ignores any stray element on bar /
   * column / pie / doughnut / area / scatter chart-type elements.
   */
  upDownBars?: boolean
  /**
   * Up / down bars gap width pulled from
   * `<c:lineChart><c:upDownBars><c:gapWidth val=".."/></c:upDownBars>
   * </c:lineChart>`. The value is a percentage of the bar width
   * (the OOXML `ST_GapAmount` schema, `0..500`).
   *
   * Surfaces the literal value carried by the file when it falls in
   * the schema band and differs from the OOXML default of `150`. The
   * default and absence both collapse to `undefined` so absence and
   * `<c:gapWidth val="150"/>` round-trip identically through
   * {@link cloneChart}. Out-of-range or non-numeric values are dropped
   * rather than clamped so a corrupt template does not silently surface
   * a value the writer would never emit.
   *
   * Only meaningful when {@link upDownBars} is `true` — the OOXML
   * schema scopes `<c:gapWidth>` exclusively to `<c:upDownBars>`, so
   * the reader only inspects the element when the parent toggle is
   * present.
   */
  upDownBarsGapWidth?: number
  /**
   * Chart-level marker visibility flag pulled from
   * `<c:lineChart><c:marker val=".."/></c:lineChart>`. Reflects Excel's
   * "Line vs. Line with Markers" chart-type distinction — the flag
   * gates whether per-series markers paint at all on a line chart.
   *
   * Surfaces `false` only when the chart pinned `<c:marker val="0"/>`
   * (the non-default state — the "Line" preset, no per-point dots).
   * The Excel-default `val="1"` and absence both collapse to
   * `undefined` so absence and the default round-trip identically
   * through {@link cloneChart}. The reader accepts the OOXML truthy /
   * falsy spellings (`"1"` / `"true"` / `"0"` / `"false"`); unknown
   * values and missing `val` attributes drop to `undefined`.
   *
   * Only line-flavored chart types surface the field — the OOXML
   * schema places the chart-level `<c:marker>` (CT_Boolean) exclusively
   * on `CT_LineChart`. `CT_Line3DChart` / `CT_StockChart` have no
   * slot for it, and a stray `<c:marker>` on bar / column / pie /
   * doughnut / area / scatter chart-type elements is ignored — the
   * reader only inspects the line-flavored body.
   *
   * Note: this flag is independent of per-series
   * {@link ChartSeriesInfo.marker} — the chart-level toggle gates
   * marker rendering across every series, while the per-series block
   * picks the symbol / size / fill that paints when the gate is open.
   */
  showLineMarkers?: boolean
  /**
   * Built-in chart style preset pulled from `<c:chartSpace><c:style
   * val=".."/>`. Reflects Excel's "Chart Design -> Chart Styles"
   * gallery — each value picks one of the 48 numbered presets that
   * cycle a colored background, gridline density, border, and label
   * styling across the chart.
   *
   * Surfaces the integer value verbatim when `val` is an integer in
   * the OOXML range (1–48); absence and out-of-range / non-integer
   * values drop to `undefined`. The reader does not pin a default —
   * Excel's reference serialization for a fresh chart emits `<c:style
   * val="2"/>`, but a chart that omits the element renders identically
   * (Excel falls back to its application default). Surfacing only the
   * non-default values keeps the parsed shape minimal and lets a
   * roundtrip of a templated chart preserve its preset while a fresh
   * chart stays unmarked.
   *
   * Note: `<c:style>` lives on `<c:chartSpace>`, not inside
   * `<c:chart>` — the preset styles the outer chart space (frame
   * fill, plot area look, default text font), not just the plot area.
   */
  style?: number
  /**
   * Editing-locale hint pulled from `<c:chartSpace><c:lang val=".."/>`.
   * The value is an IETF BCP-47 culture name such as `en-US`, `tr-TR`,
   * or `de-DE` — Excel records the editing locale on every authored
   * chart and uses it to drive locale-sensitive defaults (decimal /
   * group separators on unformatted axis ticks, default text font
   * fallback, and the locale recorded for any in-chart text runs).
   *
   * Surfaces the value verbatim when `val` matches the IETF subset
   * Excel emits (`[A-Za-z]{2,3}(-[A-Za-z0-9]{2,8})*`); absence and
   * malformed tokens drop to `undefined` rather than fabricate a
   * default. Excel's reference serialization for a fresh chart
   * authored on an English locale emits `<c:lang val="en-US"/>`,
   * but the reader does not pin that — only the value the file
   * actually carries surfaces, so the round-trip stays minimal.
   *
   * Note: `<c:lang>` lives on `<c:chartSpace>` (per CT_ChartSpace
   * the element sits between `<c:date1904>` and `<c:roundedCorners>`),
   * not inside `<c:chart>` — the locale governs the entire chart
   * document, not just the plot area.
   */
  lang?: string
  /**
   * Date-system flag pulled from `<c:chartSpace><c:date1904 val=".."/>`.
   * Mirrors the host workbook's `<workbookPr date1904="1"/>` toggle —
   * `true` signals that date-axis values inside the chart are
   * interpreted under the 1904 base (Excel for Mac's legacy epoch
   * where day 0 falls on 1904-01-01); the OOXML default `false` is
   * the 1900 base.
   *
   * Surfaces `true` only when the chart pinned `<c:date1904 val="1"/>`
   * (the non-default state). The default `val="0"` and absence both
   * collapse to `undefined` so absence and the default round-trip
   * identically through {@link cloneChart}. The reader accepts the
   * OOXML truthy / falsy spellings (`"1"` / `"true"` / `"0"` /
   * `"false"`); unknown values and missing `val` attributes drop to
   * `undefined`.
   *
   * Useful when copying a chart authored on Excel for Mac (or any
   * 1904-based template) into a 1900-based workbook — pinning the
   * flag keeps the chart's date references anchored to the source's
   * epoch instead of silently shifting by 1462 days when the host
   * date system flips. Excel's reference serialization for a fresh
   * chart authored on a 1900-based workbook emits `<c:date1904
   * val="0"/>`, but a chart that omits the element renders identically;
   * surfacing only the non-default value preserves the minimal-shape
   * contract the rest of {@link Chart} follows.
   *
   * Note: `<c:date1904>` lives on `<c:chartSpace>` (per CT_ChartSpace
   * the element sits at the head of the sequence, before `<c:lang>`
   * and `<c:roundedCorners>`), not inside `<c:chart>` — the toggle
   * governs date interpretation across the whole chart document, not
   * just the plot area.
   */
  date1904?: boolean
  /**
   * Data-table configuration pulled from
   * `<c:plotArea><c:dTable>...</c:dTable></c:plotArea>`. Reflects
   * Excel's "Add Chart Element -> Data Table" toggle, which paints a
   * small table of the underlying series values beneath the plot area.
   *
   * Surfaces a {@link ChartDataTable} object whenever the source chart
   * declares the element. Each of the four boolean children
   * (`<c:showHorzBorder>`, `<c:showVertBorder>`, `<c:showOutline>`,
   * `<c:showKeys>`) round-trips literally — the reader does not collapse
   * any per-field default because every field is required on
   * `CT_DTable` and Excel always emits all four. Absent / unknown
   * `val` attributes drop the matching field to `undefined` rather than
   * fabricate a flag the file did not pin.
   *
   * Surfaces `undefined` when the chart has no `<c:dTable>` element at
   * all. Only chart families with axes (`bar`, `column`, `line`,
   * `area`, `scatter`) carry a data table because the OOXML schema
   * places `<c:dTable>` inside `<c:plotArea>` after the axes — pie /
   * doughnut have no axes and surface `undefined`.
   */
  dataTable?: ChartDataTable
  /**
   * Chart-space protection pulled from
   * `<c:chartSpace><c:protection>...</c:protection>`. Reflects the
   * chart-level lock Excel honors when the parent worksheet is
   * protected via `<sheetProtection>`.
   *
   * Surfaces a {@link ChartProtection} object whenever the source
   * chart declares the element. Each of the five boolean children
   * (`<c:chartObject>`, `<c:data>`, `<c:formatting>`, `<c:selection>`,
   * `<c:userInterface>`) is independently optional on `CT_Protection`,
   * so the reader only surfaces the flags the file actually pinned.
   * A child that is missing or carries an unknown `val` attribute drops
   * to `undefined` for that field rather than fabricate a value the
   * file did not declare. The element itself is the gating signal — a
   * `<c:protection>` block with no resolvable children surfaces as an
   * empty `{}`, mirroring how `dataTable` handles a malformed `<c:dTable>`.
   *
   * Surfaces `undefined` when the chart has no `<c:protection>` element
   * at all. The element lives on `<c:chartSpace>` (a sibling of
   * `<c:chart>`, between `<c:style>` / `<c:pivotSource>` and
   * `<c:chart>` per CT_ChartSpace), so every chart family — including
   * pie / doughnut — can carry it.
   */
  protection?: ChartProtection
  /**
   * 3-D view configuration pulled from `<c:chart><c:view3D>` (CT_View3D,
   * ECMA-376 Part 1, §21.2.2.228). Reflects Excel's "3-D Rotation"
   * pane on 3D chart families — the X / Y rotation, height and depth
   * percentages, the right-angle-axes flag, and the perspective
   * foreshortening factor.
   *
   * Surfaces a {@link ChartView3D} object whenever the source chart
   * declares the element. Each of the six children (`<c:rotX>`,
   * `<c:hPercent>`, `<c:rotY>`, `<c:depthPercent>`, `<c:rAngAx>`,
   * `<c:perspective>`) is independently optional on CT_View3D, so the
   * reader only surfaces the fields the file actually pinned. A child
   * that is missing or carries an out-of-range / unparseable `val`
   * attribute drops to `undefined` for that field rather than fabricate
   * a value the file did not declare. The element itself is the gating
   * signal — a `<c:view3D>` block with no resolvable children surfaces
   * as an empty `{}`, mirroring how `dataTable` / `protection` handle
   * a malformed inner block.
   *
   * Surfaces `undefined` when the chart has no `<c:view3D>` element at
   * all. The element lives on `<c:chart>` (between `<c:autoTitleDeleted>`
   * / `<c:pivotFmts>` and `<c:floor>` / `<c:plotArea>` per CT_Chart),
   * so the OOXML schema accepts it on every chart family — though it
   * is only meaningful on 3D families (`bar3D`, `line3D`, `pie3D`,
   * `area3D`, `surface3D`); a stray element on a 2D chart still
   * surfaces here so the round-trip through {@link cloneChart} stays
   * lossless.
   */
  view3D?: ChartView3D
  /**
   * 3-D floor thickness pulled from
   * `<c:chart><c:floor><c:thickness val="N"/></c:floor>` (the
   * `<c:thickness>` child of `CT_Surface`, ECMA-376 Part 1, §21.2.2.214).
   * Reflects Excel's "Format Floor -> Floor -> Thickness" pin on 3D
   * chart families.
   *
   * Surfaces the integer pinned by the source chart. The OOXML default
   * `0` (and absence of the element) collapses to `undefined` so absence
   * and the default round-trip identically through {@link cloneChart} —
   * only an explicit positive thickness surfaces here. Out-of-range or
   * unparseable values also drop to `undefined` rather than fabricate a
   * value the file did not declare.
   *
   * The element lives on `<c:chart>` between `<c:view3D>` and
   * `<c:sideWall>` / `<c:backWall>` / `<c:plotArea>` per CT_Chart, so
   * the OOXML schema accepts it on every chart family — though it is
   * only meaningful on 3D families (`bar3D`, `line3D`, `pie3D`,
   * `area3D`, `surface3D`); a stray element on a 2D chart still
   * surfaces here so the round-trip through {@link cloneChart} stays
   * lossless.
   */
  floorThickness?: number
  /**
   * 3-D side-wall thickness pulled from
   * `<c:chart><c:sideWall><c:thickness val="N"/></c:sideWall>` (the
   * `<c:thickness>` child of `CT_Surface`, ECMA-376 Part 1,
   * §21.2.2.187). Reflects Excel's "Format Side Wall -> Side Wall ->
   * Thickness" pin on 3D chart families.
   *
   * Surfaces the integer pinned by the source chart. The OOXML default
   * `0` (and absence of the element) collapses to `undefined` so absence
   * and the default round-trip identically through {@link cloneChart} —
   * only an explicit positive thickness surfaces here. Out-of-range or
   * unparseable values also drop to `undefined` rather than fabricate a
   * value the file did not declare.
   *
   * The element lives on `<c:chart>` between `<c:floor>` and
   * `<c:backWall>` / `<c:plotArea>` per CT_Chart, so the OOXML schema
   * accepts it on every chart family — though it is only meaningful
   * on 3D families (`bar3D`, `line3D`, `pie3D`, `area3D`,
   * `surface3D`); a stray element on a 2D chart still surfaces here
   * so the round-trip through {@link cloneChart} stays lossless.
   */
  sideWallThickness?: number
  /**
   * 3-D back-wall thickness pulled from
   * `<c:chart><c:backWall><c:thickness val="N"/></c:backWall>` (the
   * `<c:thickness>` child of `CT_Surface`, ECMA-376 Part 1, §21.2.2.214).
   * Reflects Excel's "Format Back Wall -> Back Wall -> Thickness" pin
   * on 3D chart families.
   *
   * Surfaces the integer pinned by the source chart. The OOXML default
   * `0` (and absence of the element) collapses to `undefined` so absence
   * and the default round-trip identically through {@link cloneChart} —
   * only an explicit positive thickness surfaces here. Out-of-range or
   * unparseable values also drop to `undefined` rather than fabricate a
   * value the file did not declare.
   *
   * The element lives on `<c:chart>` between `<c:sideWall>` and
   * `<c:plotArea>` per CT_Chart, so the OOXML schema accepts it on every
   * chart family — though it is only meaningful on 3D families (`bar3D`,
   * `line3D`, `pie3D`, `area3D`, `surface3D`); a stray element on a 2D
   * chart still surfaces here so the round-trip through
   * {@link cloneChart} stays lossless. `<c:floor>` / `<c:sideWall>` /
   * `<c:backWall>` are independent siblings on `<c:chart>`.
   */
  backWallThickness?: number
}
