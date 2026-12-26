/* tslint:disable */
/* eslint-disable */

/**
 *  Data type that can be written to Excel's cells.
 *  You can write data to cells via {@link Worksheet#write}.
 */
export type ExcelData = undefined | null | string | number | boolean | Date | ExcelDateTime | Formula | Url | RichString;

type ExcelDataArray = ExcelData[];

type ExcelDataMatrix = ExcelData[][];



/**
 * A value of a conditional format rule. Strings are compared as text, and
 * a `Date` is compared as the Excel serial date of its UTC date and time.
 */
export type ConditionalFormatValue = number | string | boolean | Formula | Date | ExcelDateTime;

/**
 * The rule of a {@link ConditionalFormatCell}, such as `{ GreaterThan: 5 }`
 * or `{ Between: [1, 10] }`.
 */
export type ConditionalFormatCellRule =
| { EqualTo: ConditionalFormatValue }
| { NotEqualTo: ConditionalFormatValue }
| { GreaterThan: ConditionalFormatValue }
| { GreaterThanOrEqualTo: ConditionalFormatValue }
| { LessThan: ConditionalFormatValue }
| { LessThanOrEqualTo: ConditionalFormatValue }
| { Between: [ConditionalFormatValue, ConditionalFormatValue] }
| { NotBetween: [ConditionalFormatValue, ConditionalFormatValue] };

/**
 * The rule of a {@link DataValidation}, such as `{ GreaterThan: 5 }` or
 * `{ Between: [1, 10] }`. The value type depends on the kind of validation.
 */
export type DataValidationRule<T> =
| { EqualTo: T }
| { NotEqualTo: T }
| { GreaterThan: T }
| { GreaterThanOrEqualTo: T }
| { LessThan: T }
| { LessThanOrEqualTo: T }
| { Between: [T, T] }
| { NotBetween: [T, T] };

/**
 * The type of {@link ChartErrorBars}. `Custom` takes the ranges of the plus
 * and minus values.
 */
export type ChartErrorBarsType =
| "StandardError"
| { FixedValue: number }
| { Percentage: number }
| { StandardDeviation: number }
| { Custom: [ChartRangeLike, ChartRangeLike] };

/**
 * A range given as a string such as `"Sheet1!$A$1:$A$5"`, a {@link ChartRange},
 * or a `[sheet, row, col]` or `[sheet, first_row, first_col, last_row, last_col]`
 * array.
 */
export type ChartRangeLike = string | ChartRange | [string, number, number] | [string, number, number, number, number];

/**
 * The function in the total row of a {@link TableColumn}, such as `"Sum"` or
 * `{ Custom: "SUM([Column5])" }`.
 */
export type TableFunction =
| "None"
| "Average"
| "Count"
| "CountNumbers"
| "Max"
| "Min"
| "Sum"
| "StdDev"
| "Var"
| { Custom: string | Formula };

/** Any of the conditional format types. */
export type ConditionalFormat =
| ConditionalFormat2ColorScale
| ConditionalFormat3ColorScale
| ConditionalFormatAverage
| ConditionalFormatBlank
| ConditionalFormatCell
| ConditionalFormatDataBar
| ConditionalFormatDate
| ConditionalFormatDuplicate
| ConditionalFormatError
| ConditionalFormatFormula
| ConditionalFormatIconSet
| ConditionalFormatText
| ConditionalFormatTop;


export type CalculationMode = "Automatic" | "Manual" | "Partial";

export type ChartAxisCrossing = "Automatic" | "Min" | "Max" | { CategoryNumber: number } | { AxisValue: number };

export type ChartAxisDateUnitType = "Days" | "Months" | "Years";

export type ChartAxisDisplayUnitType = "None" | "Hundreds" | "Thousands" | "TenThousands" | "HundredThousands" | "Millions" | "TenMillions" | "HundredMillions" | "Billions" | "Trillions";

export type ChartAxisLabelAlignment = "Center" | "Left" | "Right";

export type ChartAxisLabelPosition = "NextTo" | "High" | "Low" | "None";

export type ChartAxisTickType = "None" | "Inside" | "Outside" | "Cross";

export type ChartBorder = ChartLine;


export type ChartDataLabelPosition = "Default" | "Center" | "Right" | "Left" | "Above" | "Below" | "InsideBase" | "InsideEnd" | "OutsideEnd" | "BestFit";

export type ChartEmptyCells = "Gaps" | "Zero" | "Connected";

export type ChartErrorBarsDirection = "Both" | "Minus" | "Plus";

export type ChartGradientFillType = "Linear" | "Radial" | "Rectangular" | "Path";

export type ChartLegendPosition = "Right" | "Left" | "Top" | "Bottom" | "TopRight";

export type ChartLineDashType = "Solid" | "RoundDot" | "SquareDot" | "Dash" | "DashDot" | "LongDash" | "LongDashDot" | "LongDashDotDot";

export type ChartMarkerType = "Square" | "Diamond" | "Triangle" | "X" | "Star" | "ShortDash" | "LongDash" | "Circle" | "PlusSign";

export type ChartPatternFillType = "Dotted5Percent" | "Dotted10Percent" | "Dotted20Percent" | "Dotted25Percent" | "Dotted30Percent" | "Dotted40Percent" | "Dotted50Percent" | "Dotted60Percent" | "Dotted70Percent" | "Dotted75Percent" | "Dotted80Percent" | "Dotted90Percent" | "DiagonalStripesLightDownwards" | "DiagonalStripesLightUpwards" | "DiagonalStripesDarkDownwards" | "DiagonalStripesDarkUpwards" | "DiagonalStripesWideDownwards" | "DiagonalStripesWideUpwards" | "VerticalStripesLight" | "HorizontalStripesLight" | "VerticalStripesNarrow" | "HorizontalStripesNarrow" | "VerticalStripesDark" | "HorizontalStripesDark" | "StripesBackslashes" | "StripesForwardSlashes" | "HorizontalStripesAlternating" | "VerticalStripesAlternating" | "SmallConfetti" | "LargeConfetti" | "Zigzag" | "Wave" | "DiagonalBrick" | "HorizontalBrick" | "Weave" | "Plaid" | "Divot" | "DottedGrid" | "DottedDiamond" | "Shingle" | "Trellis" | "Sphere" | "SmallGrid" | "LargeGrid" | "SmallCheckerboard" | "LargeCheckerboard" | "OutlinedDiamondGrid" | "SolidDiamondGrid";

export type ChartTrendlineType = "None" | "Exponential" | "Linear" | "Logarithmic" | { Polynomial: number } | "Power" | { MovingAverage: number };

export type ChartType = "Area" | "AreaStacked" | "AreaPercentStacked" | "Bar" | "BarStacked" | "BarPercentStacked" | "Column" | "ColumnStacked" | "ColumnPercentStacked" | "Doughnut" | "Line" | "LineStacked" | "LinePercentStacked" | "Pie" | "Radar" | "RadarWithMarkers" | "RadarFilled" | "Scatter" | "ScatterStraight" | "ScatterStraightWithMarkers" | "ScatterSmooth" | "ScatterSmoothWithMarkers" | "Stock";

export type Color = { RGB: number } | { Theme: [number, number] } | "Default" | "Automatic" | "Black" | "Blue" | "Brown" | "Cyan" | "Gray" | "Green" | "Lime" | "Magenta" | "Navy" | "Orange" | "Pink" | "Purple" | "Red" | "Silver" | "White" | "Yellow";

export type ConditionalFormatAverageRule = "AboveAverage" | "BelowAverage" | "EqualOrAboveAverage" | "EqualOrBelowAverage" | "OneStandardDeviationAbove" | "OneStandardDeviationBelow" | "TwoStandardDeviationsAbove" | "TwoStandardDeviationsBelow" | "ThreeStandardDeviationsAbove" | "ThreeStandardDeviationsBelow";

export type ConditionalFormatDataBarAxisPosition = "Automatic" | "Midpoint" | "None";

export type ConditionalFormatDataBarDirection = "Context" | "LeftToRight" | "RightToLeft";

export type ConditionalFormatDateRule = "Yesterday" | "Today" | "Tomorrow" | "Last7Days" | "LastWeek" | "ThisWeek" | "NextWeek" | "LastMonth" | "ThisMonth" | "NextMonth";

export type ConditionalFormatIconType = "ThreeArrows" | "ThreeArrowsGray" | "ThreeFlags" | "ThreeTrafficLights" | "ThreeTrafficLightsWithRim" | "ThreeSigns" | "ThreeSymbolsCircled" | "ThreeSymbols" | "ThreeStars" | "ThreeTriangles" | "FourArrows" | "FourArrowsGray" | "FourRedToBlack" | "FourHistograms" | "FourTrafficLights" | "FiveArrows" | "FiveArrowsGray" | "FiveHistograms" | "FiveQuadrants" | "FiveBoxes";

export type ConditionalFormatTextRule = { Contains: string } | { DoesNotContain: string } | { BeginsWith: string } | { EndsWith: string };

export type ConditionalFormatTopRule = { Top: number } | { Bottom: number } | { TopPercent: number } | { BottomPercent: number };

export type ConditionalFormatType = "Automatic" | "Lowest" | "Number" | "Percent" | "Formula" | "Percentile" | "Highest";

export type DataValidationErrorStyle = "Stop" | "Warning" | "Information";

export type FilterCriteria = "EqualTo" | "NotEqualTo" | "GreaterThan" | "GreaterThanOrEqualTo" | "LessThan" | "LessThanOrEqualTo" | "BeginsWith" | "DoesNotBeginWith" | "EndsWith" | "DoesNotEndWith" | "Contains" | "DoesNotContain";

export type FontScheme = "Body" | "Headings" | "None";

export type FormatAlign = "General" | "Left" | "Center" | "Right" | "Fill" | "Justify" | "CenterAcross" | "Distributed" | "Top" | "Bottom" | "VerticalCenter" | "VerticalJustify" | "VerticalDistributed";

export type FormatBorder = "None" | "Thin" | "Medium" | "Dashed" | "Dotted" | "Thick" | "Double" | "Hair" | "MediumDashed" | "DashDot" | "MediumDashDot" | "DashDotDot" | "MediumDashDotDot" | "SlantDashDot";

export type FormatDiagonalBorder = "None" | "BorderUp" | "BorderDown" | "BorderUpDown";

export type FormatPattern = "None" | "Solid" | "MediumGray" | "DarkGray" | "LightGray" | "DarkHorizontal" | "DarkVertical" | "DarkDown" | "DarkUp" | "DarkGrid" | "DarkTrellis" | "LightHorizontal" | "LightVertical" | "LightDown" | "LightUp" | "LightGrid" | "LightTrellis" | "Gray125" | "Gray0625";

export type FormatScript = "None" | "Superscript" | "Subscript";

export type FormatUnderline = "None" | "Single" | "Double" | "SingleAccounting" | "DoubleAccounting";

export type HeaderImagePosition = "Left" | "Center" | "Right";

export type IgnoreError = "NumberStoredAsText" | "FormulaError" | "FormulaDiffers" | "FormulaRefersToEmptyCells" | "FormulaOmitsCells" | "DataValidationError" | "TwoDigitTextYear" | "UnlockedCellsWithFormula" | "InconsistentColumnFormula";

export type ObjectMovement = "MoveAndSizeWithCells" | "MoveButDontSizeWithCells" | "DontMoveOrSizeWithCells" | "MoveAndSizeWithCellsAfter";

export type PivotTableFunction = "Sum" | "Count" | "Average" | "Max" | "Min" | "Product" | "CountNumbers" | "StdDev" | "StdDevP" | "Var" | "VarP";

export type PivotTableLayout = "Compact" | "Outline" | "Tabular";

export type PivotTableStyle = "None" | "Light1" | "Light2" | "Light3" | "Light4" | "Light5" | "Light6" | "Light7" | "Light8" | "Light9" | "Light10" | "Light11" | "Light12" | "Light13" | "Light14" | "Light15" | "Light16" | "Light17" | "Light18" | "Light19" | "Light20" | "Light21" | "Light22" | "Light23" | "Light24" | "Light25" | "Light26" | "Light27" | "Light28" | "Medium1" | "Medium2" | "Medium3" | "Medium4" | "Medium5" | "Medium6" | "Medium7" | "Medium8" | "Medium9" | "Medium10" | "Medium11" | "Medium12" | "Medium13" | "Medium14" | "Medium15" | "Medium16" | "Medium17" | "Medium18" | "Medium19" | "Medium20" | "Medium21" | "Medium22" | "Medium23" | "Medium24" | "Medium25" | "Medium26" | "Medium27" | "Medium28" | "Dark1" | "Dark2" | "Dark3" | "Dark4" | "Dark5" | "Dark6" | "Dark7" | "Dark8" | "Dark9" | "Dark10" | "Dark11" | "Dark12" | "Dark13" | "Dark14" | "Dark15" | "Dark16" | "Dark17" | "Dark18" | "Dark19" | "Dark20" | "Dark21" | "Dark22" | "Dark23" | "Dark24" | "Dark25" | "Dark26" | "Dark27" | "Dark28";

export type ShapeGradientFillType = "Linear" | "Radial" | "Rectangular" | "Path";

export type ShapeLineDashType = "Solid" | "RoundDot" | "SquareDot" | "Dash" | "DashDot" | "LongDash" | "LongDashDot" | "LongDashDotDot";

export type ShapePatternFillType = "Dotted5Percent" | "Dotted10Percent" | "Dotted20Percent" | "Dotted25Percent" | "Dotted30Percent" | "Dotted40Percent" | "Dotted50Percent" | "Dotted60Percent" | "Dotted70Percent" | "Dotted75Percent" | "Dotted80Percent" | "Dotted90Percent" | "DiagonalStripesLightDownwards" | "DiagonalStripesLightUpwards" | "DiagonalStripesDarkDownwards" | "DiagonalStripesDarkUpwards" | "DiagonalStripesWideDownwards" | "DiagonalStripesWideUpwards" | "VerticalStripesLight" | "HorizontalStripesLight" | "VerticalStripesNarrow" | "HorizontalStripesNarrow" | "VerticalStripesDark" | "HorizontalStripesDark" | "StripesBackslashes" | "StripesForwardSlashes" | "HorizontalStripesAlternating" | "VerticalStripesAlternating" | "SmallConfetti" | "LargeConfetti" | "Zigzag" | "Wave" | "DiagonalBrick" | "HorizontalBrick" | "Weave" | "Plaid" | "Divot" | "DottedGrid" | "DottedDiamond" | "Shingle" | "Trellis" | "Sphere" | "SmallGrid" | "LargeGrid" | "SmallCheckerboard" | "LargeCheckerboard" | "OutlinedDiamondGrid" | "SolidDiamondGrid";

export type ShapeTextDirection = "Horizontal" | "Rotate270" | "Rotate90" | "Rotate90EastAsian" | "Stacked";

export type ShapeTextHorizontalAlignment = "Default" | "Left" | "Center" | "Right";

export type ShapeTextVerticalAlignment = "Top" | "Middle" | "Bottom" | "TopCentered" | "MiddleCentered" | "BottomCentered";

export type SparklineType = "Line" | "Column" | "WinLose";

export type TableStyle = "None" | "Light1" | "Light2" | "Light3" | "Light4" | "Light5" | "Light6" | "Light7" | "Light8" | "Light9" | "Light10" | "Light11" | "Light12" | "Light13" | "Light14" | "Light15" | "Light16" | "Light17" | "Light18" | "Light19" | "Light20" | "Light21" | "Medium1" | "Medium2" | "Medium3" | "Medium4" | "Medium5" | "Medium6" | "Medium7" | "Medium8" | "Medium9" | "Medium10" | "Medium11" | "Medium12" | "Medium13" | "Medium14" | "Medium15" | "Medium16" | "Medium17" | "Medium18" | "Medium19" | "Medium20" | "Medium21" | "Medium22" | "Medium23" | "Medium24" | "Medium25" | "Medium26" | "Medium27" | "Medium28" | "Dark1" | "Dark2" | "Dark3" | "Dark4" | "Dark5" | "Dark6" | "Dark7" | "Dark8" | "Dark9" | "Dark10" | "Dark11";


export class Button {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Button;
    constructor();
    setAltText(alt_text: string): Button;
    setCaption(caption: string): Button;
    setHeight(height: number): Button;
    setMacro(name: string): Button;
    setObjectMovement(option: ObjectMovement): Button;
    setWidth(width: number): Button;
}

export class Chart {
    free(): void;
    [Symbol.dispose](): void;
    chartArea(): ChartArea;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Chart;
    combine(chart: Chart): Chart;
    legend(): ChartLegend;
    static newArea(): Chart;
    static newBar(): Chart;
    static newColumn(): Chart;
    static newDoughnut(): Chart;
    static newLine(): Chart;
    static newPie(): Chart;
    static newRadar(): Chart;
    static newScatter(): Chart;
    static newStock(): Chart;
    constructor(chart_type: ChartType);
    plotArea(): ChartPlotArea;
    pushSeries(series: ChartSeries): Chart;
    setAltText(alt_text: string): Chart;
    setDataTable(table: ChartDataTable): Chart;
    setDecorative(enable: boolean): Chart;
    setDownBarFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    setDropLinesFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    setDropLines(enable: boolean): Chart;
    setHeight(height: number): Chart;
    setHighLowLinesFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    setHighLowLines(enable: boolean): Chart;
    setHoleSize(hole_size: number): Chart;
    setName(name: string): Chart;
    setObjectMovement(option: ObjectMovement): Chart;
    setRotation(rotation: number): Chart;
    setScaleHeight(scale: number): Chart;
    setScaleWidth(scale: number): Chart;
    setStyle(style: number): Chart;
    setUpBarFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    setUpDownBars(enable: boolean): Chart;
    setWidth(width: number): Chart;
    showEmptyCellsAs(option: ChartEmptyCells): Chart;
    showHiddenData(): Chart;
    showNaAsEmptyCell(): Chart;
    title(): ChartTitle;
    validate(): Chart;
    x2Axis(): ChartAxis;
    xAxis(): ChartAxis;
    y2Axis(): ChartAxis;
    yAxis(): ChartAxis;
}

export class ChartArea {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartArea;
}

export class ChartAxis {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    setAutomaticAxis(enable: boolean): ChartAxis;
    setCrossing(crossing: ChartAxisCrossing): ChartAxis;
    setDateAxis(enable: boolean): ChartAxis;
    setDisplayUnitType(unit_type: ChartAxisDisplayUnitType): ChartAxis;
    setDisplayUnitsVisible(enable: boolean): ChartAxis;
    setFont(font: ChartFont): ChartAxis;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartAxis;
    setHidden(enable: boolean): ChartAxis;
    setLabelAlignment(alignment: ChartAxisLabelAlignment): ChartAxis;
    setLabelInterval(interval: number): ChartAxis;
    setLabelLayout(layout: ChartLayout): ChartAxis;
    setLabelPosition(position: ChartAxisLabelPosition): ChartAxis;
    setLogBase(base: number): ChartAxis;
    setMajorGridlinesLine(line: ChartLine): ChartAxis;
    setMajorGridlines(enable: boolean): ChartAxis;
    setMajorTickType(tick_type: ChartAxisTickType): ChartAxis;
    setMajorUnitDateType(unit_type: ChartAxisDateUnitType): ChartAxis;
    setMajorUnit(value: number): ChartAxis;
    setMaxDate(datetime: Date | ExcelDateTime): ChartAxis;
    setMax(max: number): ChartAxis;
    setMinDate(datetime: Date | ExcelDateTime): ChartAxis;
    setMin(min: number): ChartAxis;
    setMinorGridlinesLine(line: ChartLine): ChartAxis;
    setMinorGridlines(enable: boolean): ChartAxis;
    setMinorTickType(tick_type: ChartAxisTickType): ChartAxis;
    setMinorUnitDateType(unit_type: ChartAxisDateUnitType): ChartAxis;
    setMinorUnit(value: number): ChartAxis;
    setNameFont(font: ChartFont): ChartAxis;
    setNameFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartAxis;
    setName(name: ChartRangeLike): ChartAxis;
    setNumFormat(num_format: string): ChartAxis;
    setPositionBetweenTicks(enable: boolean): ChartAxis;
    setReverse(): ChartAxis;
    setTextAxis(enable: boolean): ChartAxis;
    setTickInterval(interval: number): ChartAxis;
}

export class ChartDataLabel {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartDataLabel;
    constructor();
    setFont(font: ChartFont): ChartDataLabel;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartDataLabel;
    setHidden(): ChartDataLabel;
    setNumFormat(num_format: string): ChartDataLabel;
    setPosition(position: ChartDataLabelPosition): ChartDataLabel;
    setSeparator(separator: string): ChartDataLabel;
    setValue(value: ChartRangeLike): ChartDataLabel;
    showCategoryName(): ChartDataLabel;
    showLeaderLines(): ChartDataLabel;
    showLegendKey(): ChartDataLabel;
    showPercentage(): ChartDataLabel;
    showSeriesName(): ChartDataLabel;
    showValue(): ChartDataLabel;
    showXValue(): ChartDataLabel;
    showYValue(): ChartDataLabel;
    toCustom(): ChartDataLabel;
}

export class ChartDataTable {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartDataTable;
    constructor();
    setFont(font: ChartFont): ChartDataTable;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartDataTable;
    showHorizontalBorders(enable: boolean): ChartDataTable;
    showLegendKeys(enable: boolean): ChartDataTable;
    showOutlineBorders(enable: boolean): ChartDataTable;
    showVerticalBorders(enable: boolean): ChartDataTable;
}

export class ChartErrorBars {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartErrorBars;
    constructor();
    setDirection(direction: ChartErrorBarsDirection): ChartErrorBars;
    setEndCap(enable: boolean): ChartErrorBars;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartErrorBars;
    setType(error_type: ChartErrorBarsType): ChartErrorBars;
}

export class ChartFont {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartFont;
    constructor();
    setBold(): ChartFont;
    setCharacterSet(character_set: number): ChartFont;
    setColor(color: Color | number | (string & {})): ChartFont;
    setItalic(): ChartFont;
    setName(font_name: string): ChartFont;
    setPitchFamily(family: number): ChartFont;
    setRightToLeft(enable: boolean): ChartFont;
    setRotation(rotation: number): ChartFont;
    setSize(font_size: number): ChartFont;
    setStrikethrough(): ChartFont;
    setUnderline(): ChartFont;
    unsetBold(): ChartFont;
}

export class ChartFormat {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartFormat;
    constructor();
    setBorder(line: ChartLine): ChartFormat;
    setGradientFill(fill: ChartGradientFill): ChartFormat;
    setLine(line: ChartLine): ChartFormat;
    setNoBorder(): ChartFormat;
    setNoFill(): ChartFormat;
    setNoLine(): ChartFormat;
    setPatternFill(fill: ChartPatternFill): ChartFormat;
    setSolidFill(fill: ChartSolidFill): ChartFormat;
}

export class ChartGradientFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartGradientFill;
    constructor();
    setAngle(angle: number): ChartGradientFill;
    setGradientStops(gradient_stops: ChartGradientStop[]): ChartGradientFill;
    setType(gradient_type: ChartGradientFillType): ChartGradientFill;
}

export class ChartGradientStop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartGradientStop;
    constructor(color: Color | number | (string & {}), position: number);
}

export class ChartLayout {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartLayout;
    constructor();
    setDimensions(width: number, height: number): ChartLayout;
    setOffset(x_offset: number, y_offset: number): ChartLayout;
}

export class ChartLegend {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    deleteEntries(entries: number[]): ChartLegend;
    setFont(font: ChartFont): ChartLegend;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartLegend;
    setHidden(): ChartLegend;
    setLayout(layout: ChartLayout): ChartLegend;
    setOverlay(enable: boolean): ChartLegend;
    setPosition(position: ChartLegendPosition): ChartLegend;
}

export class ChartLine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartLine;
    constructor();
    setColor(color: Color | number | (string & {})): ChartLine;
    setDashType(dash_type: ChartLineDashType): ChartLine;
    setHidden(enable: boolean): ChartLine;
    setTransparency(transparency: number): ChartLine;
    setWidth(width: number): ChartLine;
}

export class ChartMarker {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartMarker;
    constructor();
    setAutomatic(): ChartMarker;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartMarker;
    setNone(): ChartMarker;
    setSize(size: number): ChartMarker;
    setType(marker_type: ChartMarkerType): ChartMarker;
}

export class ChartPatternFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartPatternFill;
    constructor();
    setBackgroundColor(color: Color | number | (string & {})): ChartPatternFill;
    setForegroundColor(color: Color | number | (string & {})): ChartPatternFill;
    setPattern(pattern: ChartPatternFillType): ChartPatternFill;
}

export class ChartPlotArea {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartPlotArea;
    setLayout(layout: ChartLayout): ChartPlotArea;
}

export class ChartPoint {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartPoint;
    constructor();
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartPoint;
}

export class ChartRange {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartRange;
    static newFromRange(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): ChartRange;
    static newFromString(range_string: string): ChartRange;
}

export class ChartSeries {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartSeries;
    deleteFromLegend(enable: boolean): ChartSeries;
    constructor();
    setCategories(range: ChartRangeLike): ChartSeries;
    setCustomDataLabels(data_labels: ChartDataLabel[]): ChartSeries;
    setDataLabel(data_label: ChartDataLabel): ChartSeries;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartSeries;
    setGap(gap: number): ChartSeries;
    setInvertIfNegativeColor(color: Color | number | (string & {})): ChartSeries;
    setInvertIfNegative(): ChartSeries;
    setMarker(marker: ChartMarker): ChartSeries;
    setName(name: ChartRangeLike): ChartSeries;
    setOverlap(overlap: number): ChartSeries;
    setPointColors(colors: (Color | number | (string & {}))[]): ChartSeries;
    setPoints(points: ChartPoint[]): ChartSeries;
    setSecondaryAxis(enable: boolean): ChartSeries;
    setSmooth(enable: boolean): ChartSeries;
    setTrendline(trendline: ChartTrendline): ChartSeries;
    setValues(range: ChartRangeLike): ChartSeries;
    setXErrorBars(error_bars: ChartErrorBars): ChartSeries;
    setYErrorBars(error_bars: ChartErrorBars): ChartSeries;
}

export class ChartSolidFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartSolidFill;
    constructor();
    setColor(color: Color | number | (string & {})): ChartSolidFill;
    setTransparency(transparency: number): ChartSolidFill;
}

export class ChartTitle {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    setFont(font: ChartFont): ChartTitle;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTitle;
    setHidden(): ChartTitle;
    setLayout(layout: ChartLayout): ChartTitle;
    setName(name: ChartRangeLike): ChartTitle;
    setOverlay(enable: boolean): ChartTitle;
}

export class ChartTrendline {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartTrendline;
    deleteFromLegend(enable: boolean): ChartTrendline;
    displayEquation(enable: boolean): ChartTrendline;
    displayRSquared(enable: boolean): ChartTrendline;
    constructor();
    setBackwardPeriod(period: number): ChartTrendline;
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTrendline;
    setForwardPeriod(period: number): ChartTrendline;
    setIntercept(intercept: number): ChartTrendline;
    setLabelFont(font: ChartFont): ChartTrendline;
    setLabelFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTrendline;
    setName(name: string): ChartTrendline;
    setType(trend: ChartTrendlineType): ChartTrendline;
}

export class ConditionalFormat2ColorScale {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormat2ColorScale;
    constructor();
    setMaximumColor(color: Color | number | (string & {})): ConditionalFormat2ColorScale;
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat2ColorScale;
    setMinimumColor(color: Color | number | (string & {})): ConditionalFormat2ColorScale;
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat2ColorScale;
    setMultiRange(range: string): ConditionalFormat2ColorScale;
    setStopIfTrue(enable: boolean): ConditionalFormat2ColorScale;
}

export class ConditionalFormat3ColorScale {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormat3ColorScale;
    constructor();
    setMaximumColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    setMidpointColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    setMidpoint(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    setMinimumColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    setMultiRange(range: string): ConditionalFormat3ColorScale;
    setStopIfTrue(enable: boolean): ConditionalFormat3ColorScale;
}

export class ConditionalFormatAverage {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatAverage;
    constructor();
    setFormat(format: string | Format): ConditionalFormatAverage;
    setMultiRange(range: string): ConditionalFormatAverage;
    setRule(criteria: ConditionalFormatAverageRule): ConditionalFormatAverage;
    setStopIfTrue(enable: boolean): ConditionalFormatAverage;
}

export class ConditionalFormatBlank {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatBlank;
    invert(): ConditionalFormatBlank;
    constructor();
    setFormat(format: string | Format): ConditionalFormatBlank;
    setMultiRange(range: string): ConditionalFormatBlank;
    setStopIfTrue(enable: boolean): ConditionalFormatBlank;
}

export class ConditionalFormatCell {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatCell;
    constructor();
    setFormat(format: string | Format): ConditionalFormatCell;
    setMultiRange(range: string): ConditionalFormatCell;
    setRule(rule: ConditionalFormatCellRule): ConditionalFormatCell;
    setStopIfTrue(enable: boolean): ConditionalFormatCell;
}

export class ConditionalFormatCustomIcon {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatCustomIcon;
    constructor();
    setGreaterThan(enable: boolean): ConditionalFormatCustomIcon;
    setIconType(icon_type: ConditionalFormatIconType, index: number): ConditionalFormatCustomIcon;
    setNoIcon(enable: boolean): ConditionalFormatCustomIcon;
    setRule(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatCustomIcon;
}

export class ConditionalFormatDataBar {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDataBar;
    constructor();
    setAxisColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    setAxisPosition(position: ConditionalFormatDataBarAxisPosition): ConditionalFormatDataBar;
    setBarOnly(enable: boolean): ConditionalFormatDataBar;
    setBorderColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    setBorderOff(enable: boolean): ConditionalFormatDataBar;
    setDirection(direction: ConditionalFormatDataBarDirection): ConditionalFormatDataBar;
    setFillColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatDataBar;
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatDataBar;
    setMultiRange(range: string): ConditionalFormatDataBar;
    setNegativeBorderColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    setNegativeFillColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    setSolidFill(enable: boolean): ConditionalFormatDataBar;
    setStopIfTrue(enable: boolean): ConditionalFormatDataBar;
}

export class ConditionalFormatDate {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDate;
    constructor();
    setFormat(format: string | Format): ConditionalFormatDate;
    setMultiRange(range: string): ConditionalFormatDate;
    setRule(criteria: ConditionalFormatDateRule): ConditionalFormatDate;
    setStopIfTrue(enable: boolean): ConditionalFormatDate;
}

export class ConditionalFormatDuplicate {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDuplicate;
    invert(): ConditionalFormatDuplicate;
    constructor();
    setFormat(format: string | Format): ConditionalFormatDuplicate;
    setMultiRange(range: string): ConditionalFormatDuplicate;
    setStopIfTrue(enable: boolean): ConditionalFormatDuplicate;
}

export class ConditionalFormatError {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatError;
    invert(): ConditionalFormatError;
    constructor();
    setFormat(format: string | Format): ConditionalFormatError;
    setMultiRange(range: string): ConditionalFormatError;
    setStopIfTrue(enable: boolean): ConditionalFormatError;
}

export class ConditionalFormatFormula {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatFormula;
    constructor();
    setFormat(format: string | Format): ConditionalFormatFormula;
    setMultiRange(range: string): ConditionalFormatFormula;
    setRule(rule: string | Formula): ConditionalFormatFormula;
    setStopIfTrue(enable: boolean): ConditionalFormatFormula;
}

export class ConditionalFormatIconSet {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatIconSet;
    constructor();
    reverseIcons(enable: boolean): ConditionalFormatIconSet;
    setIconType(icon_type: ConditionalFormatIconType): ConditionalFormatIconSet;
    setIcons(icons: ConditionalFormatCustomIcon[]): ConditionalFormatIconSet;
    setMultiRange(range: string): ConditionalFormatIconSet;
    setStopIfTrue(enable: boolean): ConditionalFormatIconSet;
    showIconsOnly(enable: boolean): ConditionalFormatIconSet;
}

export class ConditionalFormatText {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatText;
    constructor();
    setFormat(format: string | Format): ConditionalFormatText;
    setMultiRange(range: string): ConditionalFormatText;
    setRule(rule: ConditionalFormatTextRule): ConditionalFormatText;
    setStopIfTrue(enable: boolean): ConditionalFormatText;
}

export class ConditionalFormatTop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatTop;
    constructor();
    setFormat(format: string | Format): ConditionalFormatTop;
    setMultiRange(range: string): ConditionalFormatTop;
    setRule(rule: ConditionalFormatTopRule): ConditionalFormatTop;
    setStopIfTrue(enable: boolean): ConditionalFormatTop;
}

export class DataValidation {
    free(): void;
    [Symbol.dispose](): void;
    allowAnyValue(): DataValidation;
    allowCustom(rule: string | Formula): DataValidation;
    allowDateFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    allowDate(rule: DataValidationRule<Date | ExcelDateTime>): DataValidation;
    allowDecimalNumberFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    allowDecimalNumber(rule: DataValidationRule<number>): DataValidation;
    allowListFormula(list: string | Formula): DataValidation;
    allowListStrings(list: string[]): DataValidation;
    allowTextLengthFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    allowTextLength(rule: DataValidationRule<number>): DataValidation;
    allowTimeFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    allowTime(rule: DataValidationRule<Date | ExcelDateTime>): DataValidation;
    allowWholeNumberFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    allowWholeNumber(rule: DataValidationRule<number>): DataValidation;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): DataValidation;
    ignoreBlank(enable: boolean): DataValidation;
    constructor();
    setErrorMessage(text: string): DataValidation;
    setErrorStyle(error_style: DataValidationErrorStyle): DataValidation;
    setErrorTitle(text: string): DataValidation;
    setInputMessage(text: string): DataValidation;
    setInputTitle(text: string): DataValidation;
    setMultiRange(range: string): DataValidation;
    showDropdown(enable: boolean): DataValidation;
    showErrorMessage(enable: boolean): DataValidation;
    showInputMessage(enable: boolean): DataValidation;
}

export class DocProperties {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): DocProperties;
    constructor();
    setAuthor(author: string): DocProperties;
    setCategory(category: string): DocProperties;
    setComment(comment: string): DocProperties;
    setCompany(company: string): DocProperties;
    setCreationDatetime(create_time: Date | ExcelDateTime): DocProperties;
    setCustomProperty(name: string, value: string | number | boolean | Date | ExcelDateTime): DocProperties;
    setHyperlinkBase(hyperlink_base: string): DocProperties;
    setKeywords(keywords: string): DocProperties;
    setManager(manager: string): DocProperties;
    setStatus(status: string): DocProperties;
    setSubject(subject: string): DocProperties;
    setTitle(title: string): DocProperties;
}

export class ExcelDateTime {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    andHmsMilli(hour: number, min: number, sec: number, milli: number): ExcelDateTime;
    andHms(hour: number, min: number, sec: number): ExcelDateTime;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ExcelDateTime;
    static fromHmsMilli(hour: number, min: number, sec: number, milli: number): ExcelDateTime;
    static fromHms(hour: number, min: number, sec: number): ExcelDateTime;
    static fromSerialDatetime(number: number): ExcelDateTime;
    static fromTimestamp(timestamp: number): ExcelDateTime;
    static fromYmd(year: number, month: number, day: number): ExcelDateTime;
    static parseFromStr(datetime: string): ExcelDateTime;
    toExcel(): number;
}

export class FilterCondition {
    free(): void;
    [Symbol.dispose](): void;
    addCustomBooleanOr(): FilterCondition;
    addCustomFilter(criteria: FilterCriteria, value: string | number): FilterCondition;
    addListBlanksFilter(): FilterCondition;
    addListFilter(value: string | number): FilterCondition;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): FilterCondition;
    constructor();
}

export class Format {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Format;
    merge(other: Format): Format;
    constructor();
    setAlign(align: FormatAlign): Format;
    setBackgroundColor(color: Color | number | (string & {})): Format;
    setBold(): Format;
    setBorderBottomColor(color: Color | number | (string & {})): Format;
    setBorderBottom(border: FormatBorder): Format;
    setBorderColor(color: Color | number | (string & {})): Format;
    setBorderDiagonalColor(color: Color | number | (string & {})): Format;
    setBorderDiagonalType(border_type: FormatDiagonalBorder): Format;
    setBorderDiagonal(border: FormatBorder): Format;
    setBorderLeftColor(color: Color | number | (string & {})): Format;
    setBorderLeft(border: FormatBorder): Format;
    setBorderRightColor(color: Color | number | (string & {})): Format;
    setBorderRight(border: FormatBorder): Format;
    setBorderTopColor(color: Color | number | (string & {})): Format;
    setBorderTop(border: FormatBorder): Format;
    setBorder(border: FormatBorder): Format;
    setCheckbox(): Format;
    setFontCharset(font_charset: number): Format;
    setFontColor(color: Color | number | (string & {})): Format;
    setFontFamily(font_family: number): Format;
    setFontName(font_name: string): Format;
    setFontScheme(scheme: FontScheme): Format;
    setFontScript(font_script: FormatScript): Format;
    setFontSize(font_size: number): Format;
    setFontStrikethrough(): Format;
    setForegroundColor(color: Color | number | (string & {})): Format;
    setHidden(): Format;
    setHyperlink(): Format;
    setIndent(indent: number): Format;
    setItalic(): Format;
    setLocked(): Format;
    setNumFormatIndex(num_format_index: number): Format;
    setNumFormat(num_format: string): Format;
    setPattern(pattern: FormatPattern): Format;
    setQuotePrefix(): Format;
    setReadingDirection(reading_direction: number): Format;
    setRotation(rotation: number): Format;
    setShrink(): Format;
    setTextWrap(): Format;
    setUnderline(underline: FormatUnderline): Format;
    setUnlocked(): Format;
    unsetBold(): Format;
    unsetCheckbox(): Format;
    unsetFontStrikethrough(): Format;
    unsetHidden(): Format;
    unsetHyperlinkStyle(): Format;
    unsetItalic(): Format;
    unsetQuotePrefix(): Format;
    unsetShrink(): Format;
    unsetTextWrap(): Format;
}

export class Formula {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Formula;
    constructor(formula: string);
    setResult(result: string): Formula;
}

export class Image {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Image;
    heightDpi(): number;
    height(): number;
    constructor(buffer: Uint8Array | number[]);
    setAltText(alt_text: string): Image;
    setDecorative(enable: boolean): Image;
    setHeight(height: number): Image;
    setObjectMovement(option: ObjectMovement): Image;
    setScaleHeight(scale: number): Image;
    setScaleToSize(width: number, height: number, keep_aspect_ratio: boolean): Image;
    setScaleWidth(scale: number): Image;
    setUrl(link: string | Url): Image;
    setWidth(width: number): Image;
    widthDpi(): number;
    width(): number;
}

export class Note {
    free(): void;
    [Symbol.dispose](): void;
    addAuthorPrefix(enable: boolean): Note;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Note;
    constructor(text: string);
    resetText(text: string): Note;
    setAltText(alt_text: string): Note;
    setAuthor(name: string): Note;
    setBackgroundColor(color: Color | number | (string & {})): Note;
    /**
     * @hidden
     */
    setFontFamily(font_family: number): Note;
    setFontName(font_name: string): Note;
    setFontSize(font_size: number): Note;
    /**
     * @hidden
     */
    setFormat(format: string | Format): Note;
    setHeight(height: number): Note;
    setObjectMovement(option: ObjectMovement): Note;
    setVisible(enable: boolean): Note;
    setWidth(width: number): Note;
}

export class PivotTable {
    free(): void;
    [Symbol.dispose](): void;
    addColumnField(name: string): PivotTable;
    addFilterField(name: string): PivotTable;
    addRowField(name: string): PivotTable;
    addValueField(value_field: PivotTableValueField): PivotTable;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): PivotTable;
    constructor();
    setColumnGrandTotals(enable: boolean): PivotTable;
    setDataSource(source: string | [string, number, number, number, number]): PivotTable;
    setFieldNames(field_names: string[]): PivotTable;
    setLayout(layout: PivotTableLayout): PivotTable;
    setRowGrandTotals(enable: boolean): PivotTable;
    setStyle(style: PivotTableStyle): PivotTable;
}

export class PivotTableValueField {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): PivotTableValueField;
    constructor(field: string);
    setCustomName(name: string): PivotTableValueField;
    setFunction(_function: PivotTableFunction): PivotTableValueField;
    setNumFormat(num_format: string): PivotTableValueField;
}

export class ProtectionOptions {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ProtectionOptions;
    constructor();
    contents: boolean;
    deleteColumns: boolean;
    deleteRows: boolean;
    editObjects: boolean;
    editScenarios: boolean;
    formatCells: boolean;
    formatColumns: boolean;
    formatRows: boolean;
    insertColumns: boolean;
    insertLinks: boolean;
    insertRows: boolean;
    selectLockedCells: boolean;
    selectUnlockedCells: boolean;
    sort: boolean;
    useAutofilter: boolean;
    usePivotTables: boolean;
}

/**
 * A rich string is a string that can have multiple formats.
 */
export class RichString {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Add a new part to the rich string.
     */
    append(format: Format, string: string): RichString;
    /**
     * Create a new RichString struct.
     */
    constructor();
}

export class Shape {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Shape;
    setAltText(alt_text: string): Shape;
    setFont(font: ShapeFont): Shape;
    setFormat(format: ShapeFormat | ShapeLine | ShapeSolidFill | ShapePatternFill | ShapeGradientFill): Shape;
    setHeight(height: number): Shape;
    setObjectMovement(option: ObjectMovement): Shape;
    setTextLink(cell: string | Formula): Shape;
    setTextOptions(text_options: ShapeText): Shape;
    setText(text: string): Shape;
    setUrl(link: string | Url): Shape;
    setWidth(width: number): Shape;
    static textbox(): Shape;
}

export class ShapeFont {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeFont;
    constructor();
    setBold(): ShapeFont;
    setCharacterSet(character_set: number): ShapeFont;
    setColor(color: Color | number | (string & {})): ShapeFont;
    setItalic(): ShapeFont;
    setName(font_name: string): ShapeFont;
    setPitchFamily(family: number): ShapeFont;
    setRightToLeft(enable: boolean): ShapeFont;
    setSize(font_size: number): ShapeFont;
    setStrikethrough(): ShapeFont;
    setUnderline(): ShapeFont;
    unsetBold(): ShapeFont;
}

export class ShapeFormat {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeFormat;
    constructor();
    setGradientFill(fill: ShapeGradientFill): ShapeFormat;
    setLine(line: ShapeLine): ShapeFormat;
    setNoFill(): ShapeFormat;
    setNoLine(): ShapeFormat;
    setPatternFill(fill: ShapePatternFill): ShapeFormat;
    setSolidFill(fill: ShapeSolidFill): ShapeFormat;
}

export class ShapeGradientFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeGradientFill;
    constructor();
    setAngle(angle: number): ShapeGradientFill;
    setGradientStops(gradient_stops: ShapeGradientStop[]): ShapeGradientFill;
    setType(gradient_type: ShapeGradientFillType): ShapeGradientFill;
}

export class ShapeGradientStop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeGradientStop;
    constructor(color: Color | number | (string & {}), position: number);
}

export class ShapeLine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeLine;
    constructor();
    setColor(color: Color | number | (string & {})): ShapeLine;
    setDashType(dash_type: ShapeLineDashType): ShapeLine;
    setHidden(enable: boolean): ShapeLine;
    setTransparency(transparency: number): ShapeLine;
    setWidth(width: number): ShapeLine;
}

export class ShapePatternFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapePatternFill;
    constructor();
    setBackgroundColor(color: Color | number | (string & {})): ShapePatternFill;
    setForegroundColor(color: Color | number | (string & {})): ShapePatternFill;
    setPattern(pattern: ShapePatternFillType): ShapePatternFill;
}

export class ShapeSolidFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeSolidFill;
    constructor();
    setColor(color: Color | number | (string & {})): ShapeSolidFill;
    setTransparency(transparency: number): ShapeSolidFill;
}

export class ShapeText {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeText;
    constructor();
    setDirection(direction: ShapeTextDirection): ShapeText;
    setHorizontalAlignment(alignment: ShapeTextHorizontalAlignment): ShapeText;
    setVerticalAlignment(alignment: ShapeTextVerticalAlignment): ShapeText;
}

export class Sparkline {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Sparkline;
    constructor();
    setColumnOrder(enable: boolean): Sparkline;
    setCustomMax(max: number): Sparkline;
    setCustomMin(min: number): Sparkline;
    setDateRange(range: ChartRangeLike): Sparkline;
    setFirstPointColor(color: Color | number | (string & {})): Sparkline;
    setGroupMax(enable: boolean): Sparkline;
    setGroupMin(enable: boolean): Sparkline;
    setHighPointColor(color: Color | number | (string & {})): Sparkline;
    setLastPointColor(color: Color | number | (string & {})): Sparkline;
    setLineWeight(weight: number): Sparkline;
    setLowPointColor(color: Color | number | (string & {})): Sparkline;
    setMarkersColor(color: Color | number | (string & {})): Sparkline;
    setNegativePointsColor(color: Color | number | (string & {})): Sparkline;
    setRange(range: ChartRangeLike): Sparkline;
    setRightToLeft(enable: boolean): Sparkline;
    setSparklineColor(color: Color | number | (string & {})): Sparkline;
    setStyle(style: number): Sparkline;
    setType(sparkline_type: SparklineType): Sparkline;
    showAxis(enable: boolean): Sparkline;
    showEmptyCellsAs(option: ChartEmptyCells): Sparkline;
    showFirstPoint(enable: boolean): Sparkline;
    showHiddenData(enable: boolean): Sparkline;
    showHighPoint(enable: boolean): Sparkline;
    showLastPoint(enable: boolean): Sparkline;
    showLowPoint(enable: boolean): Sparkline;
    showMarkers(enable: boolean): Sparkline;
    showNegativePoints(enable: boolean): Sparkline;
}

export class Table {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Table;
    constructor();
    setAltTextTitle(title: string): Table;
    setAltText(alt_text: string): Table;
    setAutofilter(enable: boolean): Table;
    setBandedColumns(enable: boolean): Table;
    setBandedRows(enable: boolean): Table;
    setColumns(columns: TableColumn[]): Table;
    setFirstColumn(enable: boolean): Table;
    setHeaderRow(enable: boolean): Table;
    setLastColumn(enable: boolean): Table;
    setName(name: string): Table;
    setStyle(style: TableStyle): Table;
    setTotalRow(enable: boolean): Table;
}

export class TableColumn {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): TableColumn;
    constructor();
    setFormat(format: string | Format): TableColumn;
    setFormula(formula: string | Formula): TableColumn;
    setHeaderFormat(format: string | Format): TableColumn;
    setHeader(caption: string): TableColumn;
    setTotalFunction(_function: TableFunction): TableColumn;
    setTotalLabel(label: string): TableColumn;
}

export class Url {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Url;
    constructor(link: string);
    setText(text: string): Url;
    setTip(tip: string): Url;
}

export class Workbook {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Add a new chartsheet to the workbook.
     *
     * A chartsheet is a worksheet that only contains a chart, added with
     * {@link Worksheet#insertChart}.
     */
    addChartsheet(): Worksheet;
    /**
     * Add a new worksheet to the workbook.
     *
     * The worksheet is named `Sheet1`, `Sheet2`, etc. in the order it was
     * added, unless a name is set with {@link Worksheet#setName}. Every
     * {@link Worksheet} object refers to the same sheet inside the workbook,
     * so several of them can be used at the same time.
     */
    addWorksheet(): Worksheet;
    defineName(name: string, formula: string): Workbook;
    constructor();
    readOnlyRecommended(): Workbook;
    /**
     * Save the workbook as an xlsx file and return its bytes.
     */
    saveToBufferSync(): Uint8Array;
    setCalculationMode(mode: CalculationMode): Workbook;
    setDefaultFormat(format: Format, row_height: number, col_width: number): Workbook;
    setProperties(properties: DocProperties): Workbook;
    setTabRatio(ratio: number): Workbook;
    setVbaName(name: string): Workbook;
    setZipCompressionLevel(level: number): Workbook;
    useExcel2023Theme(): Workbook;
    useZipLargeFile(enable: boolean): Workbook;
    /**
     * Get a worksheet by its index in the order the worksheets were added.
     */
    worksheetFromIndex(index: number): Worksheet;
    /**
     * Get a worksheet by its name.
     */
    worksheetFromName(name: string): Worksheet;
    /**
     * Get all worksheets, including chartsheets, in the order they were added.
     *
     * Changes to a worksheet are applied to the workbook, but changes to the
     * array itself are not.
     */
    worksheets(): Worksheet[];
}

export class Worksheet {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    addConditionalFormat(first_row: number, first_col: number, last_row: number, last_col: number, conditional_format: ConditionalFormat): Worksheet;
    addDataValidation(first_row: number, first_col: number, last_row: number, last_col: number, data_validation: DataValidation): Worksheet;
    addPivotTable(row: number, col: number, pivot_table: PivotTable): Worksheet;
    addSparklineGroup(first_row: number, first_col: number, last_row: number, last_col: number, sparkline: Sparkline): Worksheet;
    addSparkline(row: number, col: number, sparkline: Sparkline): Worksheet;
    addTable(first_row: number, first_col: number, last_row: number, last_col: number, table: Table): Worksheet;
    autofilter(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    autofit(): Worksheet;
    clearCellFormat(row: number, col: number): Worksheet;
    clearCell(row: number, col: number): Worksheet;
    embedImageWithFormat(row: number, col: number, image: Image, format: Format): Worksheet;
    embedImage(row: number, col: number, image: Image): Worksheet;
    filterAutomaticOff(): Worksheet;
    filterColumn(col: number, filter_condition: FilterCondition): Worksheet;
    groupColumnsCollapsed(first_col: number, last_col: number): Worksheet;
    groupColumns(first_col: number, last_col: number): Worksheet;
    groupRowsCollapsed(first_row: number, last_row: number): Worksheet;
    groupRows(first_row: number, last_row: number): Worksheet;
    groupSymbolsAbove(enable: boolean): Worksheet;
    groupSymbolsToLeft(enable: boolean): Worksheet;
    hideUnusedRows(enable: boolean): Worksheet;
    ignoreErrorRange(first_row: number, first_col: number, last_row: number, last_col: number, error_type: IgnoreError): Worksheet;
    ignoreError(row: number, col: number, error_type: IgnoreError): Worksheet;
    insertBackgroundImage(image: Image): Worksheet;
    insertButtonWithOffset(row: number, col: number, button: Button, x_offset: number, y_offset: number): Worksheet;
    insertButton(row: number, col: number, button: Button): Worksheet;
    insertChartWithOffset(row: number, col: number, chart: Chart, x_offset: number, y_offset: number): Worksheet;
    insertChart(row: number, col: number, chart: Chart): Worksheet;
    insertCheckboxWithFormat(row: number, col: number, boolean: boolean, format: Format): Worksheet;
    insertCheckbox(row: number, col: number, boolean: boolean): Worksheet;
    insertImageFitToCellCentered(row: number, col: number, image: Image): Worksheet;
    insertImageFitToCell(row: number, col: number, image: Image, keep_aspect_ratio: boolean): Worksheet;
    insertImageWithOffset(row: number, col: number, image: Image, x_offset: number, y_offset: number): Worksheet;
    insertImage(row: number, col: number, image: Image): Worksheet;
    insertNote(row: number, col: number, note: Note): Worksheet;
    insertShapeWithOffset(row: number, col: number, shape: Shape, x_offset: number, y_offset: number): Worksheet;
    insertShape(row: number, col: number, shape: Shape): Worksheet;
    mergeRange(first_row: number, first_col: number, last_row: number, last_col: number, string: string, format: Format): Worksheet;
    name(): string;
    protectWithOptions(options: ProtectionOptions): Worksheet;
    protectWithPassword(password: string): Worksheet;
    protect(): Worksheet;
    setActive(enable: boolean): Worksheet;
    setAutofitMaxRow(max_row: number): Worksheet;
    setAutofitMaxWidth(max_width: number): Worksheet;
    setCellFormat(row: number, col: number, format: Format): Worksheet;
    setColumnAutofitWidth(col: number, width: number): Worksheet;
    setColumnFormat(col: number, format: Format): Worksheet;
    setColumnHidden(col: number): Worksheet;
    setColumnRangeFormat(first_col: number, last_col: number, format: Format): Worksheet;
    setColumnRangeHidden(first_col: number, last_col: number): Worksheet;
    setColumnRangeWidthPixels(first_col: number, last_col: number, width: number): Worksheet;
    setColumnRangeWidth(first_col: number, last_col: number, width: number): Worksheet;
    setColumnWidthPixels(col: number, width: number): Worksheet;
    setColumnWidth(col: number, width: number): Worksheet;
    setDefaultFormat(format: Format, row_height: number, col_width: number): Worksheet;
    setDefaultNoteAuthor(name: string): Worksheet;
    setDefaultRowHeightPixels(height: number): Worksheet;
    setDefaultRowHeight(height: number): Worksheet;
    setFirstTab(enable: boolean): Worksheet;
    setFooterImage(image: Image, position: HeaderImagePosition): Worksheet;
    setFooter(footer: string): Worksheet;
    setFormulaResultDefault(result: string): Worksheet;
    setFormulaResult(row: number, col: number, result: string): Worksheet;
    setFreezePanesTopCell(row: number, col: number): Worksheet;
    setFreezePanes(row: number, col: number): Worksheet;
    setHeaderFooterAlignWithPage(enable: boolean): Worksheet;
    setHeaderFooterScaleWithDoc(enable: boolean): Worksheet;
    setHeaderImage(image: Image, position: HeaderImagePosition): Worksheet;
    setHeader(header: string): Worksheet;
    setHiddenZeroes(enable: boolean): Worksheet;
    setHidden(enable: boolean): Worksheet;
    setInfinityValue(value: string): Worksheet;
    setLandscape(): Worksheet;
    setMargins(left: number, right: number, top: number, bottom: number, header: number, footer: number): Worksheet;
    setName(name: string): Worksheet;
    setNanValue(value: string): Worksheet;
    setNegInfinityValue(value: string): Worksheet;
    setPageBreaks(breaks: number[]): Worksheet;
    setPageOrder(enable: boolean): Worksheet;
    setPaperSize(paper_size: number): Worksheet;
    setPortrait(): Worksheet;
    setPrintArea(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    setPrintBlackAndWhite(enable: boolean): Worksheet;
    setPrintCenterHorizontally(enable: boolean): Worksheet;
    setPrintCenterVertically(enable: boolean): Worksheet;
    setPrintDraft(enable: boolean): Worksheet;
    setPrintFirstPageNumber(page_number: number): Worksheet;
    setPrintFitToPages(width: number, height: number): Worksheet;
    setPrintGridlines(enable: boolean): Worksheet;
    setPrintHeadings(enable: boolean): Worksheet;
    setPrintScale(scale: number): Worksheet;
    setRangeFormatWithBorder(first_row: number, first_col: number, last_row: number, last_col: number, cell_format: Format, border_format: Format): Worksheet;
    setRangeFormat(first_row: number, first_col: number, last_row: number, last_col: number, format: Format): Worksheet;
    setRepeatColumns(first_col: number, last_col: number): Worksheet;
    setRepeatRows(first_row: number, last_row: number): Worksheet;
    setRightToLeft(enable: boolean): Worksheet;
    setRowFormat(row: number, format: Format): Worksheet;
    setRowHeightPixels(row: number, height: number): Worksheet;
    setRowHeight(row: number, height: number): Worksheet;
    setRowHidden(row: number): Worksheet;
    setRowUnhidden(row: number): Worksheet;
    setScreenGridlines(enable: boolean): Worksheet;
    setSelected(enable: boolean): Worksheet;
    setSelection(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    setTabColor(color: Color | number | (string & {})): Worksheet;
    setTopLeftCell(row: number, col: number): Worksheet;
    setVbaName(name: string): Worksheet;
    setVerticalPageBreaks(breaks: number[]): Worksheet;
    setVeryHidden(enable: boolean): Worksheet;
    setViewNormal(): Worksheet;
    setViewPageBreakPreview(): Worksheet;
    setViewPageLayout(): Worksheet;
    setZoomToFit(enable: boolean): Worksheet;
    setZoom(zoom: number): Worksheet;
    showAllNotes(enable: boolean): Worksheet;
    unprotectRangeWithOptions(first_row: number, first_col: number, last_row: number, last_col: number, name: string, password: string): Worksheet;
    unprotectRange(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    writeArrayFormulaWithFormat(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula, format: Format): Worksheet;
    writeArrayFormula(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula): Worksheet;
    writeBlank(row: number, col: number, format: Format): Worksheet;
    writeBooleanWithFormat(row: number, col: number, boolean: boolean, format: Format): Worksheet;
    writeBoolean(row: number, col: number, boolean: boolean): Worksheet;
    writeColumnMatrix(row: number, col: number, data: ExcelDataMatrix): Worksheet;
    writeColumnWithFormat(row: number, col: number, data: ExcelDataArray, format: Format): Worksheet;
    writeColumn(row: number, col: number, data: ExcelDataArray): Worksheet;
    /**
     * @hidden
     */
    writeDateWithFormat(row: number, col: number, date: Date | ExcelDateTime, format: Format): Worksheet;
    writeDatetimeWithFormat(row: number, col: number, datetime: Date | ExcelDateTime, format: Format): Worksheet;
    writeDatetime(row: number, col: number, datetime: Date | ExcelDateTime): Worksheet;
    writeDynamicArrayFormulaWithFormat(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula, format: Format): Worksheet;
    writeDynamicArrayFormula(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula): Worksheet;
    writeDynamicFormulaWithFormat(row: number, col: number, formula: string | Formula, format: Format): Worksheet;
    writeDynamicFormula(row: number, col: number, formula: string | Formula): Worksheet;
    writeFormulaWithFormat(row: number, col: number, formula: string | Formula, format: Format): Worksheet;
    writeFormula(row: number, col: number, formula: string | Formula): Worksheet;
    writeNumberWithFormat(row: number, col: number, number: number, format: Format): Worksheet;
    writeNumber(row: number, col: number, number: number): Worksheet;
    writeRichStringWithFormat(row: number, col: number, rich_string: RichString | [Format, string][], format: Format): Worksheet;
    writeRichString(row: number, col: number, rich_string: RichString | [Format, string][]): Worksheet;
    writeRowMatrix(row: number, col: number, data: ExcelDataMatrix): Worksheet;
    writeRowWithFormat(row: number, col: number, data: ExcelDataArray, format: Format): Worksheet;
    writeRow(row: number, col: number, data: ExcelDataArray): Worksheet;
    writeStringWithFormat(row: number, col: number, string: string, format: Format): Worksheet;
    writeString(row: number, col: number, string: string): Worksheet;
    writeUrlWithFormat(row: number, col: number, link: string | Url, format: Format): Worksheet;
    /**
     * @hidden
     */
    writeUrlWithOptions(row: number, col: number, link: string | Url, text: string, tip: string, format: Format | undefined): Worksheet;
    writeUrlWithText(row: number, col: number, link: string | Url, text: string): Worksheet;
    writeUrl(row: number, col: number, link: string | Url): Worksheet;
    writeWithFormat(row: number, col: number, data: ExcelData, format: Format): Worksheet;
    write(row: number, col: number, data: ExcelData): Worksheet;
}

export function cellAutofitWidth(string: string): number;

export function cellRange(first_row: number, first_col: number, last_row: number, last_col: number): string;

export function cellRangeAbsolute(first_row: number, first_col: number, last_row: number, last_col: number): string;

export function checkName(name: string): void;

export function checkSheetName(name: string): void;

export function columnNameToNumber(column: string): number;

export function columnNumberToName(col_num: number): string;

export function quoteSheetName(sheetname: string): string;

export function rowColToCell(row: number, col: number): string;

export function rowColToCellAbsolute(row: number, col: number): string;

export function start(): void;

export function worksheetRange(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): string;

export function worksheetRangeAbsolute(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): string;
