/** Families the XLSX writer can create. */
export type WriteChartKind = "bar" | "column" | "line" | "pie" | "doughnut" | "scatter" | "area"

/** Chart families recognized in a plot area, including read-only kinds. */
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

/** Position relative to each data point. Available positions depend on the chart family. */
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

type TextFormatting = {
  /** Font size in points, rounded to half points in the range 1–400. */
  fontSize?: number
  /** Use bold text. */
  bold?: boolean
  /** Use italic text. */
  italic?: boolean
  /** Use a single underline for the text. */
  underline?: boolean
  /** Draw a single strike through the text. */
  strikethrough?: boolean
  /** Latin typeface for the text. Blank names are omitted. */
  fontFamily?: string
}

export type DataFormatting = TextFormatting & {
  /** Text color as RGB or a theme reference. */
  fontColor?: ChartColor
  /** Solid fill as RGB or a theme reference. */
  fillColor?: ChartColor
  /** Border color as RGB or a theme reference. */
  borderColor?: ChartColor
  /** Border width in points, rounded to quarter points from 0.25 to 13.5. */
  borderWidth?: number
  /** Border dash pattern. Defaults to solid. */
  borderDash?: ChartBorderDash
  /** Border end cap. Defaults to flat. */
  borderCap?: ChartLineCap
  /** Compound border style. Defaults to a single line. */
  borderCompound?: ChartLineCompound
}

export type ChartFormatting = {
  /** Draw the legend over the plot instead of reserving space. */
  legendOverlay?: boolean
  /** Legend overrides by zero-based series index. */
  legendEntries?: ChartLegendEntry[]
  /** Legend font size in points, rounded to half points in the range 1–400. */
  legendFontSize?: number
  /** Use bold text for the legend. */
  legendBold?: boolean
  /** Use italic text for the legend. */
  legendItalic?: boolean
  /** Use a single underline for the legend. */
  legendUnderline?: boolean
  /** Draw a single strike through the legend. */
  legendStrikethrough?: boolean
  /** Legend text color as RGB or a theme reference. */
  legendFontColor?: ChartColor
  /** Latin typeface for the legend. Blank names are omitted. */
  legendFontFamily?: string
  /** Legend position and size as fractions of the chart frame. */
  legendLayout?: ChartManualLayout
  /** Legend solid fill as RGB or a theme reference. */
  legendFillColor?: ChartColor
  /** Legend border color as RGB or a theme reference. */
  legendBorderColor?: ChartColor
  /** Legend border width in points, rounded to quarter points from 0.25 to 13.5. */
  legendBorderWidth?: number
  /** Legend border dash pattern. Defaults to solid. */
  legendBorderDash?: ChartBorderDash
  /** Legend border end cap. Defaults to flat. */
  legendBorderCap?: ChartLineCap
  /** Legend compound border style. Defaults to a single line. */
  legendBorderCompound?: ChartLineCompound
  /** Plot area position and size as fractions of the chart frame. */
  plotAreaLayout?: ChartManualLayout
  /** Plot area solid fill as RGB or a theme reference. */
  plotAreaFillColor?: ChartColor
  /** Plot area border color as RGB or a theme reference. */
  plotAreaBorderColor?: ChartColor
  /** Plot area border width in points, rounded to quarter points from 0.25 to 13.5. */
  plotAreaBorderWidth?: number
  /** Plot area border dash pattern. Defaults to solid. */
  plotAreaBorderDash?: ChartBorderDash
  /** Plot area border end cap. Defaults to flat. */
  plotAreaBorderCap?: ChartLineCap
  /** Plot area compound border style. Defaults to a single line. */
  plotAreaBorderCompound?: ChartLineCompound
  /** Chart frame solid fill as RGB or a theme reference. */
  chartSpaceFillColor?: ChartColor
  /** Chart frame border color as RGB or a theme reference. */
  chartSpaceBorderColor?: ChartColor
  /** Chart frame border width in points, rounded to quarter points from 0.25 to 13.5. */
  chartSpaceBorderWidth?: number
  /** Chart frame border dash pattern. Defaults to solid. */
  chartSpaceBorderDash?: ChartBorderDash
  /** Chart frame border end cap. Defaults to flat. */
  chartSpaceBorderCap?: ChartLineCap
  /** Chart frame compound border style. Defaults to a single line. */
  chartSpaceBorderCompound?: ChartLineCompound
  /** Draw the chart title over the plot instead of reserving space. */
  titleOverlay?: boolean
  /** Chart title rotation in whole degrees from -90 to 90. */
  titleRotation?: number
  /** Chart title size in half-point steps from 1 to 400 pt. Defaults to 14 pt. */
  titleFontSize?: number
  /** Use bold text for the chart title. */
  titleBold?: boolean
  /** Use italic text for the chart title. */
  titleItalic?: boolean
  /** Chart title color as RGB or a theme reference. */
  titleColor?: ChartColor
  /** Draw a single strike through the chart title. */
  titleStrike?: boolean
  /** Use a single underline for the chart title. */
  titleUnderline?: boolean
  /** Latin typeface for the chart title. Blank names are omitted. */
  titleFontFamily?: string
  /** Chart title position and size as fractions of the chart frame. */
  titleLayout?: ChartManualLayout
  /** Chart title solid fill as RGB or a theme reference. */
  titleFillColor?: ChartColor
  /** Chart title border color as RGB or a theme reference. */
  titleBorderColor?: ChartColor
  /** Chart title border width in points, rounded to quarter points from 0.25 to 13.5. */
  titleBorderWidth?: number
  /** Chart title border dash pattern. Defaults to solid. */
  titleBorderDash?: ChartBorderDash
  /** Chart title border end cap. Defaults to flat. */
  titleBorderCap?: ChartLineCap
  /** Chart title compound border style. Defaults to a single line. */
  titleBorderCompound?: ChartLineCompound
}

export type AxisFormatting = {
  /** Axis title rotation in whole degrees from -90 to 90. */
  axisTitleRotation?: number
  /** Axis title size in half-point steps from 1 to 400 pt. Defaults to 10 pt. */
  axisTitleFontSize?: number
  /** Use bold text for the axis title. */
  axisTitleBold?: boolean
  /** Use italic text for the axis title. */
  axisTitleItalic?: boolean
  /** Axis title color as RGB or a theme reference. */
  axisTitleColor?: ChartColor
  /** Draw a single strike through the axis title. */
  axisTitleStrike?: boolean
  /** Use a single underline for the axis title. */
  axisTitleUnderline?: boolean
  /** Latin typeface for the axis title. Blank names are omitted. */
  axisTitleFontFamily?: string
  /** Draw the axis title over the plot instead of reserving space. */
  axisTitleOverlay?: boolean
  /** Axis title position and size as fractions of the chart frame. */
  axisTitleLayout?: ChartManualLayout
  /** Axis title solid fill as RGB or a theme reference. */
  axisTitleFillColor?: ChartColor
  /** Axis title border color as RGB or a theme reference. */
  axisTitleBorderColor?: ChartColor
  /** Axis title border width in points, rounded to quarter points from 0.25 to 13.5. */
  axisTitleBorderWidth?: number
  /** Axis title border dash pattern. Defaults to solid. */
  axisTitleBorderDash?: ChartBorderDash
  /** Axis title border end cap. Defaults to flat. */
  axisTitleBorderCap?: ChartLineCap
  /** Axis title compound border style. Defaults to a single line. */
  axisTitleBorderCompound?: ChartLineCompound
  /** Tick label rotation in whole degrees from -90 to 90. */
  labelRotation?: number
  /** Tick label font size in points, rounded to half points in the range 1–400. */
  labelFontSize?: number
  /** Use bold text for the tick label. */
  labelBold?: boolean
  /** Use italic text for the tick label. */
  labelItalic?: boolean
  /** Tick label color as RGB or a theme reference. */
  labelColor?: ChartColor
  /** Use a single underline for the tick label. */
  labelUnderline?: boolean
  /** Draw a single strike through the tick label. */
  labelStrike?: boolean
  /** Latin typeface for the tick label. Blank names are omitted. */
  labelFontFamily?: string
}

/** Omit a property to inherit it or pass null to clear it. */
export type FormattingOverrides<T> = { [K in keyof T]?: T[K] | null }

export interface ChartDataLabels extends DataFormatting {
  /** Include the numeric value of the point. */
  showValue?: boolean
  /** Include the corresponding category label. */
  showCategoryName?: boolean
  /** Include the name of the series. */
  showSeriesName?: boolean
  /** Include the share of the total on pie and doughnut charts. */
  showPercent?: boolean
  /** Include the legend swatch alongside the text. */
  showLegendKey?: boolean
  /** Position relative to the point. Omit for automatic placement. */
  position?: ChartDataLabelPosition
  /** Text between label parts, such as a space or newline. */
  separator?: string
  /** Format applied to the displayed numeric value. */
  numberFormat?: ChartAxisNumberFormat
  /** Draw connectors to pie and doughnut slices. Defaults to true. */
  showLeaderLines?: boolean
}

/** Label settings found on a chart or series. */
export interface ChartDataLabelsInfo extends ChartDataLabels {}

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

export type ChartBorderDash = ChartLineDashStyle

export type ChartLineCap = "rnd" | "sq" | "flat"

export type ChartLineCompound = "sng" | "dbl" | "thickThin" | "thinThick" | "tri"

export interface ChartLineStroke {
  /** Preset dash pattern for the connecting line. */
  dash?: ChartLineDashStyle
  /** Stroke width in points, rounded to quarter points from 0.25 to 13.5. */
  width?: number
  /** End cap. Defaults to flat. */
  cap?: ChartLineCap
  /** Compound stroke style. Defaults to a single line. */
  compound?: ChartLineCompound
}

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

export interface ChartThemeColor {
  /** Color slot in the workbook theme. */
  theme: ChartThemeColorName
  /** Luminance multiplier from 0 to 100000, with 100000 leaving it unchanged. */
  lumMod?: number
  /** Luminance offset from 0 to 100000. */
  lumOff?: number
  /** Tint adjustment from -100000 to 100000. */
  tint?: number
  /** Shade adjustment from -100000 to 100000. */
  shade?: number
  /** Opacity from 0 (transparent) to 100000 (opaque). */
  alpha?: number
}

/** Six-digit RGB hex with optional leading #, or a theme color. */
export type ChartColor = string | ChartThemeColor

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

export interface ChartMarker {
  /** Marker shape. Use "none" to hide markers on this series. */
  symbol?: ChartMarkerSymbol
  /** Marker size in points from 2 to 72. */
  size?: number
  /** Marker fill as RGB or a theme reference. */
  fill?: ChartColor
  /** Marker outline as RGB or a theme reference. */
  line?: ChartColor
}

export type ChartDisplayBlanksAs = "gap" | "zero" | "span"

export interface ChartDataTable extends DataFormatting {
  /** Draw separators between rows. Defaults to true. */
  showHorzBorder?: boolean
  /** Draw separators between columns. Defaults to true. */
  showVertBorder?: boolean
  /** Draw the outer border. Defaults to true. */
  showOutline?: boolean
  /** Include the legend swatch in each series row. Defaults to true. */
  showKeys?: boolean
}

/** Each true flag locks an action on a protected sheet. */
export interface ChartProtection {
  /** Lock the chart frame and contents. */
  chartObject?: boolean
  /** Prevent changes to the source ranges. */
  data?: boolean
  /** Lock chart formatting and layout. */
  formatting?: boolean
  /** Prevent selection of chart elements. */
  selection?: boolean
  /** Disable chart editing controls. */
  userInterface?: boolean
}

export interface ChartView3D {
  /** Rotation around the X axis in degrees from -90 to 90. Excel uses 15 for most families. */
  rotX?: number
  /** Height as a percentage of chart width from 5 to 500. */
  hPercent?: number
  /** Rotation around the Y axis in degrees from 0 to 360. Excel uses 20 for most families. */
  rotY?: number
  /** Depth as a percentage of chart width from 20 to 2000. */
  depthPercent?: number
  /** Use right-angle axes, suppressing perspective. */
  rAngAx?: boolean
  /** Perspective from 0 (orthographic) to 240. Excel uses 30. */
  perspective?: number
}

export type ChartScatterStyle =
  | "none"
  | "line"
  | "lineMarker"
  | "marker"
  | "smooth"
  | "smoothMarker"

export type ChartShape3D = "cone" | "coneToMax" | "box" | "cylinder" | "pyramid" | "pyramidToMax"

interface SeriesFields {
  /** Series name displayed in the legend. */
  name?: string
  /** Series fill or line color as RGB or a theme reference. */
  color?: ChartColor
  /** Smooth the connecting line on line and scatter charts. */
  smooth?: boolean
  /** Style of the connecting line on line and scatter charts. */
  stroke?: ChartLineStroke
  /** Point symbols for line and scatter charts. */
  marker?: ChartMarker
  /** Invert the fill on negative bars and columns. */
  invertIfNegative?: boolean
  /** Pie or doughnut slice offset as a percentage of radius from 0 to 400. */
  explosion?: number
  /** Overrides keyed by the zero-based index of each point. */
  dataPoints?: ChartDataPoint[]
  /** Fitted lines in declaration order. Omitted on pie and doughnut charts. */
  trendlines?: ChartTrendline[]
  /** Error bars in declaration order. Omitted on pie and doughnut charts. */
  errorBars?: ChartErrorBars[]
  /** Shape preset retained from 3D bar charts. The writer creates 2D charts. */
  shape3D?: ChartShape3D
}

/** Bare A1 ranges use the sheet that owns the chart. */
export interface ChartSeries extends SeriesFields {
  /** A1 range for numeric values, or Y values on scatter charts. */
  values: string
  /** A1 range for category labels, or X values on scatter charts. */
  categories?: string
  /** Replace the chart's labels for this series or pass false to suppress them. */
  dataLabels?: ChartDataLabels | false
  /** Bubble size range retained when cloning. The writer has no bubble chart kind. */
  bubbleSize?: string
}

export interface ChartSeriesInfo extends SeriesFields {
  /** Family of the chart element containing this series. */
  kind: ChartKind
  /** Zero-based series position within that chart element. */
  index: number
  /** Formula for numeric or Y values, absent for literal data. */
  valuesRef?: string
  /** Formula for category labels or X values, absent for literal data. */
  categoriesRef?: string
  /** Labels declared directly on this series. */
  dataLabels?: ChartDataLabelsInfo
  /** Formula for the size values of a bubble series. */
  bubbleSizeRef?: string
}

export interface ChartDataPoint {
  /** Zero-based position in the series. */
  idx: number
  /** Slice offset as a percentage of radius from 0 to 400. */
  explosion?: number
  /** Render the bubble with a 3D effect. Defaults to false. */
  bubble3D?: boolean
  /** Point fill as RGB or a theme reference. */
  fillColor?: ChartColor
  /** Point outline as RGB or a theme reference. */
  borderColor?: ChartColor
  /** Outline width in points from 0.25 to 13.5. */
  borderWidth?: number
  /** Dash pattern for the outline. */
  borderDash?: ChartBorderDash
  /** Override the series marker for this point. */
  marker?: ChartMarker
}

interface SeriesLine {
  /** Stroke color as RGB or a theme reference. */
  lineColor?: ChartColor
  /** Stroke width in points from 0.25 to 13.5. */
  lineWidth?: number
  /** Preset dash pattern for the stroke. */
  lineDash?: ChartBorderDash
}

export type ChartTrendlineType = "linear" | "log" | "exp" | "power" | "poly" | "movingAvg"

export interface ChartTrendline extends SeriesLine {
  /** Method used to fit the trendline. */
  type: ChartTrendlineType
  /** Custom label for the legend. */
  name?: string
  /** Polynomial degree from 2 to 6 for "poly". */
  order?: number
  /** Window size from 2 to 100 for "movingAvg". */
  period?: number
  /** Forecast distance past the last point in category units. */
  forward?: number
  /** Forecast distance before the first point in category units. */
  backward?: number
  /** Fixed Y intercept of the fitted curve. */
  intercept?: number
  /** Display the fitted equation on the chart. */
  dispEquation?: boolean
  /** Display the coefficient of determination on the chart. */
  dispRSquared?: boolean
}

export type ChartErrorBarDirection = "x" | "y"

export type ChartErrorBarType = "both" | "minus" | "plus"

export type ChartErrorBarValType = "cust" | "fixedVal" | "percentage" | "stdDev" | "stdErr"

export interface ChartErrorBars extends SeriesLine {
  /** Axis along which the bars extend. */
  direction: ChartErrorBarDirection
  /** Show positive, negative or both sides of each bar. */
  type: ChartErrorBarType
  /** Error calculation method. Custom plus and minus ranges are outside this model. */
  valType: ChartErrorBarValType
  /** Fixed amount, percentage or number of standard deviations. */
  value?: number
  /** Hide the crossbars at the ends. */
  noEndCap?: boolean
}

export interface ChartLegendEntry extends TextFormatting {
  /** Zero-based series index in the legend. */
  idx: number
  /** Hide this entry without removing the series. */
  delete?: boolean
  /** Text color for this entry. */
  color?: ChartColor
}

/** Each coordinate is a fraction of the chart frame from 0 to 1. */
export interface ChartManualLayout {
  /** Horizontal offset from the left edge. */
  x?: number
  /** Vertical offset from the top edge. */
  y?: number
  /** Width relative to the chart width. */
  w?: number
  /** Height relative to the chart height. */
  h?: number
}

type ChartCorner = {
  /** Zero-based row containing the corner. */
  row: number
  /** Zero-based column containing the corner. */
  col: number
  /** Horizontal offset from the cell's left edge in pixels at 96 DPI. */
  colOff?: number
  /** Vertical offset from the cell's top edge in pixels at 96 DPI. */
  rowOff?: number
}

type ChartPlacement = {
  /** Cell and offsets for the upper-left corner. */
  from: ChartCorner
  /** Lower-right corner. Defaults to eight columns across and fifteen rows down. */
  to?: ChartCorner
}

export interface ChartAnchor extends ChartPlacement {}

export interface ChartAxisGridlines {
  /** Draw lines at the major ticks. */
  major?: boolean
  /** Draw lines at the minor ticks. */
  minor?: boolean
}

export interface ChartAxisScale {
  /** Lower bound of the axis. Omit for automatic scaling. */
  min?: number
  /** Upper bound. The writer ignores a bound at or below min. */
  max?: number
  /** Positive spacing between major ticks. */
  majorUnit?: number
  /** Positive spacing between minor ticks. */
  minorUnit?: number
  /** Logarithmic base from 2 to 1000. Omit for linear scaling. */
  logBase?: number
}

export interface ChartAxisNumberFormat {
  /** Spreadsheet number format code, such as "0.00%". */
  formatCode: string
  /** Follow the number format of the source cells. */
  sourceLinked?: boolean
}

export type ChartAxisTickMark = "none" | "in" | "out" | "cross"

export type ChartAxisTickLabelPosition = "nextTo" | "low" | "high" | "none"

export type ChartAxisLabelAlign = "ctr" | "l" | "r"

export type ChartAxisCrosses = "autoZero" | "min" | "max"

export type ChartAxisCrossBetween = "between" | "midCat"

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

export interface ChartAxisDispUnits {
  /** Built-in divisor preset, such as "thousands". */
  unit?: ChartAxisDispUnit
  /** Positive divisor that takes precedence over the preset. */
  custUnit?: number
  /** Show the display unit next to the axis. */
  showLabel?: boolean
  /** Custom text that also enables the unit label. */
  customLabel?: string
}

type AxisFields = AxisFormatting & {
  /** Plain text displayed alongside the axis. */
  title?: string
  /** Gridlines at major and minor ticks. */
  gridlines?: ChartAxisGridlines
  /** Axis bounds, tick spacing and logarithmic scaling. */
  scale?: ChartAxisScale
  /** Numeric formatting of tick labels. */
  numberFormat?: ChartAxisNumberFormat
  /** Major tick direction. Defaults to "out". */
  majorTickMark?: ChartAxisTickMark
  /** Minor tick direction. Defaults to "none". */
  minorTickMark?: ChartAxisTickMark
  /** Placement of tick labels. Defaults to "nextTo". */
  tickLblPos?: ChartAxisTickLabelPosition
  /** Reverse the order of values or categories. */
  reverse?: boolean
  /** Hide this axis while retaining its settings. */
  hidden?: boolean
  /** Crossing position when no numeric crossing is supplied. Defaults to "autoZero". */
  crosses?: ChartAxisCrosses
  /** Numeric crossing that takes precedence over crosses, including zero. */
  crossesAt?: number
  /** Cross between category centers or on a center. Applies to value axes. */
  crossBetween?: ChartAxisCrossBetween
}

type CategoryAxisFields = {
  /** Category interval between labels from 1 to 32767. Defaults to 1. */
  tickLblSkip?: number
  /** Category interval between ticks from 1 to 32767. Defaults to 1. */
  tickMarkSkip?: number
  /** Label distance as a percentage of the default from 0 to 1000. Defaults to 100. */
  lblOffset?: number
  /** Horizontal alignment of category labels. Defaults to centered. */
  lblAlgn?: ChartAxisLabelAlign
  /** Use a single level of labels for hierarchical categories. */
  noMultiLvlLbl?: boolean
  /** Allow automatic selection of a date axis. Defaults to true. */
  auto?: boolean
}

export interface ChartAxisInfo extends AxisFields, CategoryAxisFields {
  /** Value-axis divisor and optional unit label. */
  dispUnits?: ChartAxisDispUnits
}

type WriteAxis = AxisFields & {
  /** Value-axis divisor, as a preset name or a configuration with an optional label. */
  dispUnits?: ChartAxisDispUnits | ChartAxisDispUnit
}

export type ChartLegendPosition = "top" | "bottom" | "left" | "right" | "topRight"

export type ChartBarGrouping = "clustered" | "stacked" | "percentStacked"

export type ChartLineAreaGrouping = "stacked" | "percentStacked"

interface ChartFields extends ChartFormatting {
  /** Plain text for the chart title. */
  title?: string
  /** Alternative description stored on the drawing for screen readers. */
  altText?: string
  /** Accessible title stored on the drawing frame. */
  frameTitle?: string
  /** Legend position or false to hide it. Defaults to bottom for scatter and right otherwise. */
  legend?: false | ChartLegendPosition
  /** Suppress the automatically generated title. Defaults to true when no title is shown. */
  autoTitleDeleted?: boolean
  /** Grouping of bars and columns. Defaults to "clustered". */
  barGrouping?: ChartBarGrouping
  /** Gap between categories as a percentage of bar width from 0 to 500. */
  gapWidth?: number
  /** Overlap within a group as a percentage of bar width from -100 to 100. */
  overlap?: number
  /** Connect line or area points to the category axis. */
  dropLines?: boolean
  /** Connect each category's highest and lowest line values. */
  hiLowLines?: boolean
  /** Connect neighboring categories on stacked bars and columns. */
  serLines?: boolean
  /** Doughnut hole as a percentage of the radius written from 10 to 90, read from 1 to 99. Defaults to 50. */
  holeSize?: number
  /** Clockwise angle of the first pie or doughnut slice in degrees from twelve o'clock. */
  firstSliceAng?: number
  /** Treatment of empty cells. Defaults to "gap". */
  dispBlanksAs?: ChartDisplayBlanksAs
  /** Use different colors for each point. Defaults to true on pie and doughnut charts. */
  varyColors?: boolean
  /** Combination of scatter lines and markers. Defaults to "lineMarker". */
  scatterStyle?: ChartScatterStyle
  /** Exclude data from hidden rows and columns. Defaults to true. */
  plotVisOnly?: boolean
  /** Allow labels beyond the axis maximum. Defaults to true. */
  showDLblsOverMax?: boolean
  /** Round the corners of the chart frame. */
  roundedCorners?: boolean
  /** Show bars between the first and last series of a line chart. */
  upDownBars?: boolean
  /** Gap between up/down bars as a percentage from 0 to 500. Defaults to 150. */
  upDownBarsGapWidth?: number
  /** Show point markers on line charts. Defaults to true. */
  showLineMarkers?: boolean
  /** Built-in chart style number from 1 to 48. */
  style?: number
  /** Language tag for chart text, such as "en-US". */
  lang?: string
  /** Interpret chart dates using the 1904 date system. */
  date1904?: boolean
  /** Rotation, size and perspective for the 3D view. */
  view3D?: ChartView3D
  /** Thickness of the 3D chart floor from 1 to 100. */
  floorThickness?: number
  /** Thickness of the 3D chart side wall from 1 to 100. */
  sideWallThickness?: number
  /** Thickness of the 3D chart back wall from 1 to 100. */
  backWallThickness?: number
}

/** Chart metadata read from an XLSX chart part and its drawing. */
export interface Chart extends ChartFields {
  /** Formulas of an opened chart that no other field holds, such as series names. Sheet edits keep them current. */
  formulas?: string[]
  /** Distinct chart families in plot order. */
  kinds: ChartKind[]
  /** Total series count across all chart families. */
  seriesCount: number
  /** Series across all chart elements in declaration order. */
  series?: ChartSeriesInfo[]
  /** Cell placement when supplied by the drawing. */
  anchor?: ChartAnchor
  /** Stacking mode on a line chart. Standard grouping is omitted. */
  lineGrouping?: ChartLineAreaGrouping
  /** Stacking mode on an area chart. Standard grouping is omitted. */
  areaGrouping?: ChartLineAreaGrouping
  /** Labels declared on a chart element, separate from series overrides. */
  dataLabels?: ChartDataLabelsInfo
  /** Axis metadata from the plot area. */
  axes?: {
    /** Category axis or first scatter value axis. */
    x?: ChartAxisInfo
    /** Value axis or second scatter value axis. */
    y?: ChartAxisInfo
  }
  /** Settings of the data table below the plot. */
  dataTable?: ChartDataTable
  /** Chart restrictions declared in the file. */
  protection?: ChartProtection
}

/** Chart to place on a worksheet when writing XLSX. */
export interface SheetChart extends ChartFields {
  /** Chart family. Bars are horizontal and columns are vertical. */
  type: WriteChartKind
  /** One or more series in plotting order. */
  series: ChartSeries[]
  /** Placement of the chart in worksheet cells. */
  anchor: ChartPlacement
  /** Render the title. Defaults to whether title text is present. */
  showTitle?: boolean
  /** Stacking mode for lines. Defaults to "standard". */
  lineGrouping?: "standard" | ChartLineAreaGrouping
  /** Stacking mode for areas. Defaults to "standard". */
  areaGrouping?: "standard" | ChartLineAreaGrouping
  /** Default labels for all series without their own settings. */
  dataLabels?: ChartDataLabels
  /** Axes for all chart families except pie and doughnut. */
  axes?: {
    /** Category axis, or a value axis on scatter charts. */
    x?: WriteAxis & CategoryAxisFields
    /** Value axis for the plotted data. */
    y?: WriteAxis
  }
  /** Show a table below the plot. True uses defaults. Ignored for pie and doughnut charts. */
  dataTable?: boolean | ChartDataTable
  /** Apply chart restrictions. True writes the default unlocked flags. */
  protection?: boolean | ChartProtection
}
