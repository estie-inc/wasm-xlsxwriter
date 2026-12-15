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


/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.CalculationMode.html).
 */
export type CalculationMode = "Automatic" | "Manual" | "Partial";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartAxisCrossing.html).
 */
export type ChartAxisCrossing = "Automatic" | "Min" | "Max" | { CategoryNumber: number } | { AxisValue: number };

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartAxisDateUnitType.html).
 */
export type ChartAxisDateUnitType = "Days" | "Months" | "Years";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartAxisDisplayUnitType.html).
 */
export type ChartAxisDisplayUnitType = "None" | "Hundreds" | "Thousands" | "TenThousands" | "HundredThousands" | "Millions" | "TenMillions" | "HundredMillions" | "Billions" | "Trillions";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartAxisLabelAlignment.html).
 */
export type ChartAxisLabelAlignment = "Center" | "Left" | "Right";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartAxisLabelPosition.html).
 */
export type ChartAxisLabelPosition = "NextTo" | "High" | "Low" | "None";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartAxisTickType.html).
 */
export type ChartAxisTickType = "None" | "Inside" | "Outside" | "Cross";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartDataLabelPosition.html).
 */
export type ChartDataLabelPosition = "Default" | "Center" | "Right" | "Left" | "Above" | "Below" | "InsideBase" | "InsideEnd" | "OutsideEnd" | "BestFit";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartEmptyCells.html).
 */
export type ChartEmptyCells = "Gaps" | "Zero" | "Connected";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartErrorBarsDirection.html).
 */
export type ChartErrorBarsDirection = "Both" | "Minus" | "Plus";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartGradientFillType.html).
 */
export type ChartGradientFillType = "Linear" | "Radial" | "Rectangular" | "Path";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartLegendPosition.html).
 */
export type ChartLegendPosition = "Right" | "Left" | "Top" | "Bottom" | "TopRight";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartLineDashType.html).
 */
export type ChartLineDashType = "Solid" | "RoundDot" | "SquareDot" | "Dash" | "DashDot" | "LongDash" | "LongDashDot" | "LongDashDotDot";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartMarkerType.html).
 */
export type ChartMarkerType = "Square" | "Diamond" | "Triangle" | "X" | "Star" | "ShortDash" | "LongDash" | "Circle" | "PlusSign";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartPatternFillType.html).
 */
export type ChartPatternFillType = "Dotted5Percent" | "Dotted10Percent" | "Dotted20Percent" | "Dotted25Percent" | "Dotted30Percent" | "Dotted40Percent" | "Dotted50Percent" | "Dotted60Percent" | "Dotted70Percent" | "Dotted75Percent" | "Dotted80Percent" | "Dotted90Percent" | "DiagonalStripesLightDownwards" | "DiagonalStripesLightUpwards" | "DiagonalStripesDarkDownwards" | "DiagonalStripesDarkUpwards" | "DiagonalStripesWideDownwards" | "DiagonalStripesWideUpwards" | "VerticalStripesLight" | "HorizontalStripesLight" | "VerticalStripesNarrow" | "HorizontalStripesNarrow" | "VerticalStripesDark" | "HorizontalStripesDark" | "StripesBackslashes" | "StripesForwardSlashes" | "HorizontalStripesAlternating" | "VerticalStripesAlternating" | "SmallConfetti" | "LargeConfetti" | "Zigzag" | "Wave" | "DiagonalBrick" | "HorizontalBrick" | "Weave" | "Plaid" | "Divot" | "DottedGrid" | "DottedDiamond" | "Shingle" | "Trellis" | "Sphere" | "SmallGrid" | "LargeGrid" | "SmallCheckerboard" | "LargeCheckerboard" | "OutlinedDiamondGrid" | "SolidDiamondGrid";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartTrendlineType.html).
 */
export type ChartTrendlineType = "None" | "Exponential" | "Linear" | "Logarithmic" | { Polynomial: number } | "Power" | { MovingAverage: number };

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ChartType.html).
 */
export type ChartType = "Area" | "AreaStacked" | "AreaPercentStacked" | "Bar" | "BarStacked" | "BarPercentStacked" | "Column" | "ColumnStacked" | "ColumnPercentStacked" | "Doughnut" | "Line" | "LineStacked" | "LinePercentStacked" | "Pie" | "Radar" | "RadarWithMarkers" | "RadarFilled" | "Scatter" | "ScatterStraight" | "ScatterStraightWithMarkers" | "ScatterSmooth" | "ScatterSmoothWithMarkers" | "Stock";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.Color.html).
 */
export type Color = { RGB: number } | { Theme: [number, number] } | "Default" | "Automatic" | "Black" | "Blue" | "Brown" | "Cyan" | "Gray" | "Green" | "Lime" | "Magenta" | "Navy" | "Orange" | "Pink" | "Purple" | "Red" | "Silver" | "White" | "Yellow";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatAverageRule.html).
 */
export type ConditionalFormatAverageRule = "AboveAverage" | "BelowAverage" | "EqualOrAboveAverage" | "EqualOrBelowAverage" | "OneStandardDeviationAbove" | "OneStandardDeviationBelow" | "TwoStandardDeviationsAbove" | "TwoStandardDeviationsBelow" | "ThreeStandardDeviationsAbove" | "ThreeStandardDeviationsBelow";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatDataBarAxisPosition.html).
 */
export type ConditionalFormatDataBarAxisPosition = "Automatic" | "Midpoint" | "None";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatDataBarDirection.html).
 */
export type ConditionalFormatDataBarDirection = "Context" | "LeftToRight" | "RightToLeft";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatDateRule.html).
 */
export type ConditionalFormatDateRule = "Yesterday" | "Today" | "Tomorrow" | "Last7Days" | "LastWeek" | "ThisWeek" | "NextWeek" | "LastMonth" | "ThisMonth" | "NextMonth";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatIconType.html).
 */
export type ConditionalFormatIconType = "ThreeArrows" | "ThreeArrowsGray" | "ThreeFlags" | "ThreeTrafficLights" | "ThreeTrafficLightsWithRim" | "ThreeSigns" | "ThreeSymbolsCircled" | "ThreeSymbols" | "ThreeStars" | "ThreeTriangles" | "FourArrows" | "FourArrowsGray" | "FourRedToBlack" | "FourHistograms" | "FourTrafficLights" | "FiveArrows" | "FiveArrowsGray" | "FiveHistograms" | "FiveQuadrants" | "FiveBoxes";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatTextRule.html).
 */
export type ConditionalFormatTextRule = { Contains: string } | { DoesNotContain: string } | { BeginsWith: string } | { EndsWith: string };

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatTopRule.html).
 */
export type ConditionalFormatTopRule = { Top: number } | { Bottom: number } | { TopPercent: number } | { BottomPercent: number };

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ConditionalFormatType.html).
 */
export type ConditionalFormatType = "Automatic" | "Lowest" | "Number" | "Percent" | "Formula" | "Percentile" | "Highest";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.DataValidationErrorStyle.html).
 */
export type DataValidationErrorStyle = "Stop" | "Warning" | "Information";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FilterCriteria.html).
 */
export type FilterCriteria = "EqualTo" | "NotEqualTo" | "GreaterThan" | "GreaterThanOrEqualTo" | "LessThan" | "LessThanOrEqualTo" | "BeginsWith" | "DoesNotBeginWith" | "EndsWith" | "DoesNotEndWith" | "Contains" | "DoesNotContain";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FontScheme.html).
 */
export type FontScheme = "Body" | "Headings" | "None";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FormatAlign.html).
 */
export type FormatAlign = "General" | "Left" | "Center" | "Right" | "Fill" | "Justify" | "CenterAcross" | "Distributed" | "Top" | "Bottom" | "VerticalCenter" | "VerticalJustify" | "VerticalDistributed";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FormatBorder.html).
 */
export type FormatBorder = "None" | "Thin" | "Medium" | "Dashed" | "Dotted" | "Thick" | "Double" | "Hair" | "MediumDashed" | "DashDot" | "MediumDashDot" | "DashDotDot" | "MediumDashDotDot" | "SlantDashDot";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FormatDiagonalBorder.html).
 */
export type FormatDiagonalBorder = "None" | "BorderUp" | "BorderDown" | "BorderUpDown";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FormatPattern.html).
 */
export type FormatPattern = "None" | "Solid" | "MediumGray" | "DarkGray" | "LightGray" | "DarkHorizontal" | "DarkVertical" | "DarkDown" | "DarkUp" | "DarkGrid" | "DarkTrellis" | "LightHorizontal" | "LightVertical" | "LightDown" | "LightUp" | "LightGrid" | "LightTrellis" | "Gray125" | "Gray0625";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FormatScript.html).
 */
export type FormatScript = "None" | "Superscript" | "Subscript";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.FormatUnderline.html).
 */
export type FormatUnderline = "None" | "Single" | "Double" | "SingleAccounting" | "DoubleAccounting";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.HeaderImagePosition.html).
 */
export type HeaderImagePosition = "Left" | "Center" | "Right";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.IgnoreError.html).
 */
export type IgnoreError = "NumberStoredAsText" | "FormulaError" | "FormulaDiffers" | "FormulaRefersToEmptyCells" | "FormulaOmitsCells" | "DataValidationError" | "TwoDigitTextYear" | "UnlockedCellsWithFormula" | "InconsistentColumnFormula";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ObjectMovement.html).
 */
export type ObjectMovement = "MoveAndSizeWithCells" | "MoveButDontSizeWithCells" | "DontMoveOrSizeWithCells" | "MoveAndSizeWithCellsAfter";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.PivotTableFunction.html).
 */
export type PivotTableFunction = "Sum" | "Count" | "Average" | "Max" | "Min" | "Product" | "CountNumbers" | "StdDev" | "StdDevP" | "Var" | "VarP";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.PivotTableLayout.html).
 */
export type PivotTableLayout = "Compact" | "Outline" | "Tabular";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.PivotTableStyle.html).
 */
export type PivotTableStyle = "None" | "Light1" | "Light2" | "Light3" | "Light4" | "Light5" | "Light6" | "Light7" | "Light8" | "Light9" | "Light10" | "Light11" | "Light12" | "Light13" | "Light14" | "Light15" | "Light16" | "Light17" | "Light18" | "Light19" | "Light20" | "Light21" | "Light22" | "Light23" | "Light24" | "Light25" | "Light26" | "Light27" | "Light28" | "Medium1" | "Medium2" | "Medium3" | "Medium4" | "Medium5" | "Medium6" | "Medium7" | "Medium8" | "Medium9" | "Medium10" | "Medium11" | "Medium12" | "Medium13" | "Medium14" | "Medium15" | "Medium16" | "Medium17" | "Medium18" | "Medium19" | "Medium20" | "Medium21" | "Medium22" | "Medium23" | "Medium24" | "Medium25" | "Medium26" | "Medium27" | "Medium28" | "Dark1" | "Dark2" | "Dark3" | "Dark4" | "Dark5" | "Dark6" | "Dark7" | "Dark8" | "Dark9" | "Dark10" | "Dark11" | "Dark12" | "Dark13" | "Dark14" | "Dark15" | "Dark16" | "Dark17" | "Dark18" | "Dark19" | "Dark20" | "Dark21" | "Dark22" | "Dark23" | "Dark24" | "Dark25" | "Dark26" | "Dark27" | "Dark28";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ShapeGradientFillType.html).
 */
export type ShapeGradientFillType = "Linear" | "Radial" | "Rectangular" | "Path";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ShapeLineDashType.html).
 */
export type ShapeLineDashType = "Solid" | "RoundDot" | "SquareDot" | "Dash" | "DashDot" | "LongDash" | "LongDashDot" | "LongDashDotDot";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ShapePatternFillType.html).
 */
export type ShapePatternFillType = "Dotted5Percent" | "Dotted10Percent" | "Dotted20Percent" | "Dotted25Percent" | "Dotted30Percent" | "Dotted40Percent" | "Dotted50Percent" | "Dotted60Percent" | "Dotted70Percent" | "Dotted75Percent" | "Dotted80Percent" | "Dotted90Percent" | "DiagonalStripesLightDownwards" | "DiagonalStripesLightUpwards" | "DiagonalStripesDarkDownwards" | "DiagonalStripesDarkUpwards" | "DiagonalStripesWideDownwards" | "DiagonalStripesWideUpwards" | "VerticalStripesLight" | "HorizontalStripesLight" | "VerticalStripesNarrow" | "HorizontalStripesNarrow" | "VerticalStripesDark" | "HorizontalStripesDark" | "StripesBackslashes" | "StripesForwardSlashes" | "HorizontalStripesAlternating" | "VerticalStripesAlternating" | "SmallConfetti" | "LargeConfetti" | "Zigzag" | "Wave" | "DiagonalBrick" | "HorizontalBrick" | "Weave" | "Plaid" | "Divot" | "DottedGrid" | "DottedDiamond" | "Shingle" | "Trellis" | "Sphere" | "SmallGrid" | "LargeGrid" | "SmallCheckerboard" | "LargeCheckerboard" | "OutlinedDiamondGrid" | "SolidDiamondGrid";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ShapeTextDirection.html).
 */
export type ShapeTextDirection = "Horizontal" | "Rotate270" | "Rotate90" | "Rotate90EastAsian" | "Stacked";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ShapeTextHorizontalAlignment.html).
 */
export type ShapeTextHorizontalAlignment = "Default" | "Left" | "Center" | "Right";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.ShapeTextVerticalAlignment.html).
 */
export type ShapeTextVerticalAlignment = "Top" | "Middle" | "Bottom" | "TopCentered" | "MiddleCentered" | "BottomCentered";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.SparklineType.html).
 */
export type SparklineType = "Line" | "Column" | "WinLose";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/enum.TableStyle.html).
 */
export type TableStyle = "None" | "Light1" | "Light2" | "Light3" | "Light4" | "Light5" | "Light6" | "Light7" | "Light8" | "Light9" | "Light10" | "Light11" | "Light12" | "Light13" | "Light14" | "Light15" | "Light16" | "Light17" | "Light18" | "Light19" | "Light20" | "Light21" | "Medium1" | "Medium2" | "Medium3" | "Medium4" | "Medium5" | "Medium6" | "Medium7" | "Medium8" | "Medium9" | "Medium10" | "Medium11" | "Medium12" | "Medium13" | "Medium14" | "Medium15" | "Medium16" | "Medium17" | "Medium18" | "Medium19" | "Medium20" | "Medium21" | "Medium22" | "Medium23" | "Medium24" | "Medium25" | "Medium26" | "Medium27" | "Medium28" | "Dark1" | "Dark2" | "Dark3" | "Dark4" | "Dark5" | "Dark6" | "Dark7" | "Dark8" | "Dark9" | "Dark10" | "Dark11";

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/type.ChartBorder.html).
 */
export type ChartBorder = ChartLine;



/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html).
 */
export class Button {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Button;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html#method.set_alt_text).
     */
    setAltText(alt_text: string): Button;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html#method.set_caption).
     */
    setCaption(caption: string): Button;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html#method.set_height).
     */
    setHeight(height: number): Button;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html#method.set_macro).
     */
    setMacro(name: string): Button;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html#method.set_object_movement).
     */
    setObjectMovement(option: ObjectMovement): Button;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Button.html#method.set_width).
     */
    setWidth(width: number): Button;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html).
 */
export class Chart {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.chart_area).
     */
    chartArea(): ChartArea;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.combine).
     */
    combine(chart: Chart): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.legend).
     */
    legend(): ChartLegend;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_area).
     */
    static newArea(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_bar).
     */
    static newBar(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_column).
     */
    static newColumn(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_doughnut).
     */
    static newDoughnut(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_line).
     */
    static newLine(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_pie).
     */
    static newPie(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_radar).
     */
    static newRadar(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_scatter).
     */
    static newScatter(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new_stock).
     */
    static newStock(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.new).
     */
    constructor(chart_type: ChartType);
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.plot_area).
     */
    plotArea(): ChartPlotArea;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.push_series).
     */
    pushSeries(series: ChartSeries): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_alt_text).
     */
    setAltText(alt_text: string): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_data_table).
     */
    setDataTable(table: ChartDataTable): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_decorative).
     */
    setDecorative(enable: boolean): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_down_bar_format).
     */
    setDownBarFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_drop_lines_format).
     */
    setDropLinesFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_drop_lines).
     */
    setDropLines(enable: boolean): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_height).
     */
    setHeight(height: number): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_high_low_lines_format).
     */
    setHighLowLinesFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_high_low_lines).
     */
    setHighLowLines(enable: boolean): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_hole_size).
     */
    setHoleSize(hole_size: number): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_name).
     */
    setName(name: string): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_object_movement).
     */
    setObjectMovement(option: ObjectMovement): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_rotation).
     */
    setRotation(rotation: number): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_scale_height).
     */
    setScaleHeight(scale: number): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_scale_width).
     */
    setScaleWidth(scale: number): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_style).
     */
    setStyle(style: number): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_up_bar_format).
     */
    setUpBarFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_up_down_bars).
     */
    setUpDownBars(enable: boolean): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.set_width).
     */
    setWidth(width: number): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.show_empty_cells_as).
     */
    showEmptyCellsAs(option: ChartEmptyCells): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.show_hidden_data).
     */
    showHiddenData(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.show_na_as_empty_cell).
     */
    showNaAsEmptyCell(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.title).
     */
    title(): ChartTitle;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.validate).
     */
    validate(): Chart;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.x2_axis).
     */
    x2Axis(): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.x_axis).
     */
    xAxis(): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.y2_axis).
     */
    y2Axis(): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Chart.html#method.y_axis).
     */
    yAxis(): ChartAxis;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartArea.html).
 */
export class ChartArea {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartArea.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartArea;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html).
 */
export class ChartAxis {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_automatic_axis).
     */
    setAutomaticAxis(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_crossing).
     */
    setCrossing(crossing: ChartAxisCrossing): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_date_axis).
     */
    setDateAxis(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_display_unit_type).
     */
    setDisplayUnitType(unit_type: ChartAxisDisplayUnitType): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_display_units_visible).
     */
    setDisplayUnitsVisible(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_font).
     */
    setFont(font: ChartFont): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_hidden).
     */
    setHidden(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_label_alignment).
     */
    setLabelAlignment(alignment: ChartAxisLabelAlignment): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_label_interval).
     */
    setLabelInterval(interval: number): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_label_layout).
     */
    setLabelLayout(layout: ChartLayout): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_label_position).
     */
    setLabelPosition(position: ChartAxisLabelPosition): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_log_base).
     */
    setLogBase(base: number): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_major_gridlines_line).
     */
    setMajorGridlinesLine(line: ChartLine): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_major_gridlines).
     */
    setMajorGridlines(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_major_tick_type).
     */
    setMajorTickType(tick_type: ChartAxisTickType): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_major_unit_date_type).
     */
    setMajorUnitDateType(unit_type: ChartAxisDateUnitType): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_major_unit).
     */
    setMajorUnit(value: number): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_max_date).
     */
    setMaxDate(datetime: Date | ExcelDateTime): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_max).
     */
    setMax(max: number): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_min_date).
     */
    setMinDate(datetime: Date | ExcelDateTime): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_min).
     */
    setMin(min: number): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_minor_gridlines_line).
     */
    setMinorGridlinesLine(line: ChartLine): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_minor_gridlines).
     */
    setMinorGridlines(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_minor_tick_type).
     */
    setMinorTickType(tick_type: ChartAxisTickType): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_minor_unit_date_type).
     */
    setMinorUnitDateType(unit_type: ChartAxisDateUnitType): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_minor_unit).
     */
    setMinorUnit(value: number): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_name_font).
     */
    setNameFont(font: ChartFont): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_name_format).
     */
    setNameFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_name).
     */
    setName(name: ChartRangeLike): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_num_format).
     */
    setNumFormat(num_format: string): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_position_between_ticks).
     */
    setPositionBetweenTicks(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_reverse).
     */
    setReverse(): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_text_axis).
     */
    setTextAxis(enable: boolean): ChartAxis;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartAxis.html#method.set_tick_interval).
     */
    setTickInterval(interval: number): ChartAxis;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html).
 */
export class ChartDataLabel {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.set_font).
     */
    setFont(font: ChartFont): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.set_hidden).
     */
    setHidden(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.set_num_format).
     */
    setNumFormat(num_format: string): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.set_position).
     */
    setPosition(position: ChartDataLabelPosition): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.set_separator).
     */
    setSeparator(separator: string): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.set_value).
     */
    setValue(value: ChartRangeLike): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_category_name).
     */
    showCategoryName(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_leader_lines).
     */
    showLeaderLines(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_legend_key).
     */
    showLegendKey(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_percentage).
     */
    showPercentage(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_series_name).
     */
    showSeriesName(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_value).
     */
    showValue(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_x_value).
     */
    showXValue(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.show_y_value).
     */
    showYValue(): ChartDataLabel;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataLabel.html#method.to_custom).
     */
    toCustom(): ChartDataLabel;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html).
 */
export class ChartDataTable {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartDataTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html#method.set_font).
     */
    setFont(font: ChartFont): ChartDataTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartDataTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html#method.show_horizontal_borders).
     */
    showHorizontalBorders(enable: boolean): ChartDataTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html#method.show_legend_keys).
     */
    showLegendKeys(enable: boolean): ChartDataTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html#method.show_outline_borders).
     */
    showOutlineBorders(enable: boolean): ChartDataTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartDataTable.html#method.show_vertical_borders).
     */
    showVerticalBorders(enable: boolean): ChartDataTable;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartErrorBars.html).
 */
export class ChartErrorBars {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartErrorBars;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartErrorBars.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartErrorBars.html#method.set_direction).
     */
    setDirection(direction: ChartErrorBarsDirection): ChartErrorBars;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartErrorBars.html#method.set_end_cap).
     */
    setEndCap(enable: boolean): ChartErrorBars;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartErrorBars.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartErrorBars;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartErrorBars.html#method.set_type).
     */
    setType(error_type: ChartErrorBarsType): ChartErrorBars;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html).
 */
export class ChartFont {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_bold).
     */
    setBold(): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_character_set).
     */
    setCharacterSet(character_set: number): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_color).
     */
    setColor(color: Color | number | (string & {})): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_italic).
     */
    setItalic(): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_name).
     */
    setName(font_name: string): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_pitch_family).
     */
    setPitchFamily(family: number): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_right_to_left).
     */
    setRightToLeft(enable: boolean): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_rotation).
     */
    setRotation(rotation: number): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_size).
     */
    setSize(font_size: number): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_strikethrough).
     */
    setStrikethrough(): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.set_underline).
     */
    setUnderline(): ChartFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFont.html#method.unset_bold).
     */
    unsetBold(): ChartFont;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html).
 */
export class ChartFormat {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_border).
     */
    setBorder(line: ChartLine): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_gradient_fill).
     */
    setGradientFill(fill: ChartGradientFill): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_line).
     */
    setLine(line: ChartLine): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_no_border).
     */
    setNoBorder(): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_no_fill).
     */
    setNoFill(): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_no_line).
     */
    setNoLine(): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_pattern_fill).
     */
    setPatternFill(fill: ChartPatternFill): ChartFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartFormat.html#method.set_solid_fill).
     */
    setSolidFill(fill: ChartSolidFill): ChartFormat;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartGradientFill.html).
 */
export class ChartGradientFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartGradientFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartGradientFill.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartGradientFill.html#method.set_angle).
     */
    setAngle(angle: number): ChartGradientFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartGradientFill.html#method.set_gradient_stops).
     */
    setGradientStops(gradient_stops: ChartGradientStop[]): ChartGradientFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartGradientFill.html#method.set_type).
     */
    setType(gradient_type: ChartGradientFillType): ChartGradientFill;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartGradientStop.html).
 */
export class ChartGradientStop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartGradientStop;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartGradientStop.html#method.new).
     */
    constructor(color: Color | number | (string & {}), position: number);
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLayout.html).
 */
export class ChartLayout {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartLayout;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLayout.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLayout.html#method.set_dimensions).
     */
    setDimensions(width: number, height: number): ChartLayout;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLayout.html#method.set_offset).
     */
    setOffset(x_offset: number, y_offset: number): ChartLayout;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html).
 */
export class ChartLegend {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html#method.delete_entries).
     */
    deleteEntries(entries: number[]): ChartLegend;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html#method.set_font).
     */
    setFont(font: ChartFont): ChartLegend;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartLegend;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html#method.set_hidden).
     */
    setHidden(): ChartLegend;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html#method.set_layout).
     */
    setLayout(layout: ChartLayout): ChartLegend;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html#method.set_overlay).
     */
    setOverlay(enable: boolean): ChartLegend;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLegend.html#method.set_position).
     */
    setPosition(position: ChartLegendPosition): ChartLegend;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLine.html).
 */
export class ChartLine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLine.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLine.html#method.set_color).
     */
    setColor(color: Color | number | (string & {})): ChartLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLine.html#method.set_dash_type).
     */
    setDashType(dash_type: ChartLineDashType): ChartLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLine.html#method.set_hidden).
     */
    setHidden(enable: boolean): ChartLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLine.html#method.set_transparency).
     */
    setTransparency(transparency: number): ChartLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartLine.html#method.set_width).
     */
    setWidth(width: number): ChartLine;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartMarker.html).
 */
export class ChartMarker {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartMarker;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartMarker.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartMarker.html#method.set_automatic).
     */
    setAutomatic(): ChartMarker;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartMarker.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartMarker;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartMarker.html#method.set_none).
     */
    setNone(): ChartMarker;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartMarker.html#method.set_size).
     */
    setSize(size: number): ChartMarker;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartMarker.html#method.set_type).
     */
    setType(marker_type: ChartMarkerType): ChartMarker;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPatternFill.html).
 */
export class ChartPatternFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartPatternFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPatternFill.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPatternFill.html#method.set_background_color).
     */
    setBackgroundColor(color: Color | number | (string & {})): ChartPatternFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPatternFill.html#method.set_foreground_color).
     */
    setForegroundColor(color: Color | number | (string & {})): ChartPatternFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPatternFill.html#method.set_pattern).
     */
    setPattern(pattern: ChartPatternFillType): ChartPatternFill;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPlotArea.html).
 */
export class ChartPlotArea {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPlotArea.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartPlotArea;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPlotArea.html#method.set_layout).
     */
    setLayout(layout: ChartLayout): ChartPlotArea;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPoint.html).
 */
export class ChartPoint {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartPoint;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPoint.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartPoint.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartPoint;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartRange.html).
 */
export class ChartRange {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartRange;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartRange.html#method.new_from_range).
     */
    static newFromRange(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): ChartRange;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartRange.html#method.new_from_string).
     */
    static newFromString(range_string: string): ChartRange;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html).
 */
export class ChartSeries {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.delete_from_legend).
     */
    deleteFromLegend(enable: boolean): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_categories).
     */
    setCategories(range: ChartRangeLike): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_custom_data_labels).
     */
    setCustomDataLabels(data_labels: ChartDataLabel[]): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_data_label).
     */
    setDataLabel(data_label: ChartDataLabel): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_gap).
     */
    setGap(gap: number): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_invert_if_negative_color).
     */
    setInvertIfNegativeColor(color: Color | number | (string & {})): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_invert_if_negative).
     */
    setInvertIfNegative(): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_marker).
     */
    setMarker(marker: ChartMarker): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_name).
     */
    setName(name: ChartRangeLike): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_overlap).
     */
    setOverlap(overlap: number): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_point_colors).
     */
    setPointColors(colors: (Color | number | (string & {}))[]): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_points).
     */
    setPoints(points: ChartPoint[]): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_secondary_axis).
     */
    setSecondaryAxis(enable: boolean): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_smooth).
     */
    setSmooth(enable: boolean): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_trendline).
     */
    setTrendline(trendline: ChartTrendline): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_values).
     */
    setValues(range: ChartRangeLike): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_x_error_bars).
     */
    setXErrorBars(error_bars: ChartErrorBars): ChartSeries;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSeries.html#method.set_y_error_bars).
     */
    setYErrorBars(error_bars: ChartErrorBars): ChartSeries;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSolidFill.html).
 */
export class ChartSolidFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartSolidFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSolidFill.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSolidFill.html#method.set_color).
     */
    setColor(color: Color | number | (string & {})): ChartSolidFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartSolidFill.html#method.set_transparency).
     */
    setTransparency(transparency: number): ChartSolidFill;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTitle.html).
 */
export class ChartTitle {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTitle.html#method.set_font).
     */
    setFont(font: ChartFont): ChartTitle;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTitle.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTitle;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTitle.html#method.set_hidden).
     */
    setHidden(): ChartTitle;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTitle.html#method.set_layout).
     */
    setLayout(layout: ChartLayout): ChartTitle;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTitle.html#method.set_name).
     */
    setName(name: ChartRangeLike): ChartTitle;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTitle.html#method.set_overlay).
     */
    setOverlay(enable: boolean): ChartTitle;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html).
 */
export class ChartTrendline {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.delete_from_legend).
     */
    deleteFromLegend(enable: boolean): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.display_equation).
     */
    displayEquation(enable: boolean): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.display_r_squared).
     */
    displayRSquared(enable: boolean): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_backward_period).
     */
    setBackwardPeriod(period: number): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_format).
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_forward_period).
     */
    setForwardPeriod(period: number): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_intercept).
     */
    setIntercept(intercept: number): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_label_font).
     */
    setLabelFont(font: ChartFont): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_label_format).
     */
    setLabelFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_name).
     */
    setName(name: string): ChartTrendline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ChartTrendline.html#method.set_type).
     */
    setType(trend: ChartTrendlineType): ChartTrendline;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html).
 */
export class ConditionalFormat2ColorScale {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormat2ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html#method.set_maximum_color).
     */
    setMaximumColor(color: Color | number | (string & {})): ConditionalFormat2ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html#method.set_maximum).
     */
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat2ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html#method.set_minimum_color).
     */
    setMinimumColor(color: Color | number | (string & {})): ConditionalFormat2ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html#method.set_minimum).
     */
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat2ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormat2ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat2ColorScale.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormat2ColorScale;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html).
 */
export class ConditionalFormat3ColorScale {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_maximum_color).
     */
    setMaximumColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_maximum).
     */
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_midpoint_color).
     */
    setMidpointColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_midpoint).
     */
    setMidpoint(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_minimum_color).
     */
    setMinimumColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_minimum).
     */
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormat3ColorScale;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormat3ColorScale.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormat3ColorScale;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatAverage.html).
 */
export class ConditionalFormatAverage {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatAverage;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatAverage.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatAverage.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatAverage;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatAverage.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatAverage;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatAverage.html#method.set_rule).
     */
    setRule(criteria: ConditionalFormatAverageRule): ConditionalFormatAverage;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatAverage.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatAverage;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatBlank.html).
 */
export class ConditionalFormatBlank {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatBlank;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatBlank.html#method.invert).
     */
    invert(): ConditionalFormatBlank;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatBlank.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatBlank.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatBlank;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatBlank.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatBlank;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatBlank.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatBlank;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCell.html).
 */
export class ConditionalFormatCell {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatCell;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCell.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCell.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatCell;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCell.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatCell;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCell.html#method.set_rule).
     */
    setRule(rule: ConditionalFormatCellRule): ConditionalFormatCell;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCell.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatCell;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCustomIcon.html).
 */
export class ConditionalFormatCustomIcon {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatCustomIcon;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCustomIcon.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCustomIcon.html#method.set_greater_than).
     */
    setGreaterThan(enable: boolean): ConditionalFormatCustomIcon;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCustomIcon.html#method.set_icon_type).
     */
    setIconType(icon_type: ConditionalFormatIconType, index: number): ConditionalFormatCustomIcon;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCustomIcon.html#method.set_no_icon).
     */
    setNoIcon(enable: boolean): ConditionalFormatCustomIcon;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatCustomIcon.html#method.set_rule).
     */
    setRule(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatCustomIcon;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html).
 */
export class ConditionalFormatDataBar {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_axis_color).
     */
    setAxisColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_axis_position).
     */
    setAxisPosition(position: ConditionalFormatDataBarAxisPosition): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_bar_only).
     */
    setBarOnly(enable: boolean): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_border_color).
     */
    setBorderColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_border_off).
     */
    setBorderOff(enable: boolean): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_direction).
     */
    setDirection(direction: ConditionalFormatDataBarDirection): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_fill_color).
     */
    setFillColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_maximum).
     */
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_minimum).
     */
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_negative_border_color).
     */
    setNegativeBorderColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_negative_fill_color).
     */
    setNegativeFillColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_solid_fill).
     */
    setSolidFill(enable: boolean): ConditionalFormatDataBar;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDataBar.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatDataBar;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDate.html).
 */
export class ConditionalFormatDate {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDate.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDate.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatDate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDate.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatDate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDate.html#method.set_rule).
     */
    setRule(criteria: ConditionalFormatDateRule): ConditionalFormatDate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDate.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatDate;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDuplicate.html).
 */
export class ConditionalFormatDuplicate {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDuplicate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDuplicate.html#method.invert).
     */
    invert(): ConditionalFormatDuplicate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDuplicate.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDuplicate.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatDuplicate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDuplicate.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatDuplicate;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatDuplicate.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatDuplicate;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatError.html).
 */
export class ConditionalFormatError {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatError;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatError.html#method.invert).
     */
    invert(): ConditionalFormatError;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatError.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatError.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatError;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatError.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatError;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatError.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatError;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatFormula.html).
 */
export class ConditionalFormatFormula {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatFormula;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatFormula.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatFormula.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatFormula;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatFormula.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatFormula;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatFormula.html#method.set_rule).
     */
    setRule(rule: string | Formula): ConditionalFormatFormula;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatFormula.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatFormula;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html).
 */
export class ConditionalFormatIconSet {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatIconSet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html#method.reverse_icons).
     */
    reverseIcons(enable: boolean): ConditionalFormatIconSet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html#method.set_icon_type).
     */
    setIconType(icon_type: ConditionalFormatIconType): ConditionalFormatIconSet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html#method.set_icons).
     */
    setIcons(icons: ConditionalFormatCustomIcon[]): ConditionalFormatIconSet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatIconSet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatIconSet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatIconSet.html#method.show_icons_only).
     */
    showIconsOnly(enable: boolean): ConditionalFormatIconSet;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatText.html).
 */
export class ConditionalFormatText {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatText;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatText.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatText.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatText;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatText.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatText;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatText.html#method.set_rule).
     */
    setRule(rule: ConditionalFormatTextRule): ConditionalFormatText;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatText.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatText;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatTop.html).
 */
export class ConditionalFormatTop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatTop;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatTop.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatTop.html#method.set_format).
     */
    setFormat(format: string | Format): ConditionalFormatTop;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatTop.html#method.set_multi_range).
     */
    setMultiRange(range: string): ConditionalFormatTop;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatTop.html#method.set_rule).
     */
    setRule(rule: ConditionalFormatTopRule): ConditionalFormatTop;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ConditionalFormatTop.html#method.set_stop_if_true).
     */
    setStopIfTrue(enable: boolean): ConditionalFormatTop;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html).
 */
export class DataValidation {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_any_value).
     */
    allowAnyValue(): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_custom).
     */
    allowCustom(rule: string | Formula): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_date_formula).
     */
    allowDateFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_date).
     */
    allowDate(rule: DataValidationRule<Date | ExcelDateTime>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_decimal_number_formula).
     */
    allowDecimalNumberFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_decimal_number).
     */
    allowDecimalNumber(rule: DataValidationRule<number>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_list_formula).
     */
    allowListFormula(list: string | Formula): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_list_strings).
     */
    allowListStrings(list: string[]): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_text_length_formula).
     */
    allowTextLengthFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_text_length).
     */
    allowTextLength(rule: DataValidationRule<number>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_time_formula).
     */
    allowTimeFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_time).
     */
    allowTime(rule: DataValidationRule<Date | ExcelDateTime>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_whole_number_formula).
     */
    allowWholeNumberFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.allow_whole_number).
     */
    allowWholeNumber(rule: DataValidationRule<number>): DataValidation;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.ignore_blank).
     */
    ignoreBlank(enable: boolean): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.set_error_message).
     */
    setErrorMessage(text: string): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.set_error_style).
     */
    setErrorStyle(error_style: DataValidationErrorStyle): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.set_error_title).
     */
    setErrorTitle(text: string): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.set_input_message).
     */
    setInputMessage(text: string): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.set_input_title).
     */
    setInputTitle(text: string): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.set_multi_range).
     */
    setMultiRange(range: string): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.show_dropdown).
     */
    showDropdown(enable: boolean): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.show_error_message).
     */
    showErrorMessage(enable: boolean): DataValidation;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DataValidation.html#method.show_input_message).
     */
    showInputMessage(enable: boolean): DataValidation;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html).
 */
export class DocProperties {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_author).
     */
    setAuthor(author: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_category).
     */
    setCategory(category: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_comment).
     */
    setComment(comment: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_company).
     */
    setCompany(company: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_creation_datetime).
     */
    setCreationDatetime(create_time: Date | ExcelDateTime): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_custom_property).
     */
    setCustomProperty(name: string, value: string | number | boolean | Date | ExcelDateTime): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_hyperlink_base).
     */
    setHyperlinkBase(hyperlink_base: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_keywords).
     */
    setKeywords(keywords: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_manager).
     */
    setManager(manager: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_status).
     */
    setStatus(status: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_subject).
     */
    setSubject(subject: string): DocProperties;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.DocProperties.html#method.set_title).
     */
    setTitle(title: string): DocProperties;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html).
 */
export class ExcelDateTime {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.and_hms_milli).
     */
    andHmsMilli(hour: number, min: number, sec: number, milli: number): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.and_hms).
     */
    andHms(hour: number, min: number, sec: number): ExcelDateTime;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.from_hms_milli).
     */
    static fromHmsMilli(hour: number, min: number, sec: number, milli: number): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.from_hms).
     */
    static fromHms(hour: number, min: number, sec: number): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.from_serial_datetime).
     */
    static fromSerialDatetime(number: number): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.from_timestamp).
     */
    static fromTimestamp(timestamp: number): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.from_ymd).
     */
    static fromYmd(year: number, month: number, day: number): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.parse_from_str).
     */
    static parseFromStr(datetime: string): ExcelDateTime;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ExcelDateTime.html#method.to_excel).
     */
    toExcel(): number;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.FilterCondition.html).
 */
export class FilterCondition {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.FilterCondition.html#method.add_custom_boolean_or).
     */
    addCustomBooleanOr(): FilterCondition;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.FilterCondition.html#method.add_custom_filter).
     */
    addCustomFilter(criteria: FilterCriteria, value: string | number): FilterCondition;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.FilterCondition.html#method.add_list_blanks_filter).
     */
    addListBlanksFilter(): FilterCondition;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.FilterCondition.html#method.add_list_filter).
     */
    addListFilter(value: string | number): FilterCondition;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): FilterCondition;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.FilterCondition.html#method.new).
     */
    constructor();
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html).
 */
export class Format {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.merge).
     */
    merge(other: Format): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_align).
     */
    setAlign(align: FormatAlign): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_background_color).
     */
    setBackgroundColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_bold).
     */
    setBold(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_bottom_color).
     */
    setBorderBottomColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_bottom).
     */
    setBorderBottom(border: FormatBorder): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_color).
     */
    setBorderColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_diagonal_color).
     */
    setBorderDiagonalColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_diagonal_type).
     */
    setBorderDiagonalType(border_type: FormatDiagonalBorder): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_diagonal).
     */
    setBorderDiagonal(border: FormatBorder): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_left_color).
     */
    setBorderLeftColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_left).
     */
    setBorderLeft(border: FormatBorder): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_right_color).
     */
    setBorderRightColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_right).
     */
    setBorderRight(border: FormatBorder): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_top_color).
     */
    setBorderTopColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border_top).
     */
    setBorderTop(border: FormatBorder): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_border).
     */
    setBorder(border: FormatBorder): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_checkbox).
     */
    setCheckbox(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_charset).
     */
    setFontCharset(font_charset: number): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_color).
     */
    setFontColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_family).
     */
    setFontFamily(font_family: number): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_name).
     */
    setFontName(font_name: string): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_scheme).
     */
    setFontScheme(scheme: FontScheme): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_script).
     */
    setFontScript(font_script: FormatScript): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_size).
     */
    setFontSize(font_size: number): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_font_strikethrough).
     */
    setFontStrikethrough(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_foreground_color).
     */
    setForegroundColor(color: Color | number | (string & {})): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_hidden).
     */
    setHidden(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_hyperlink).
     */
    setHyperlink(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_indent).
     */
    setIndent(indent: number): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_italic).
     */
    setItalic(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_locked).
     */
    setLocked(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_num_format_index).
     */
    setNumFormatIndex(num_format_index: number): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_num_format).
     */
    setNumFormat(num_format: string): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_pattern).
     */
    setPattern(pattern: FormatPattern): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_quote_prefix).
     */
    setQuotePrefix(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_reading_direction).
     */
    setReadingDirection(reading_direction: number): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_rotation).
     */
    setRotation(rotation: number): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_shrink).
     */
    setShrink(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_text_wrap).
     */
    setTextWrap(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_underline).
     */
    setUnderline(underline: FormatUnderline): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.set_unlocked).
     */
    setUnlocked(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_bold).
     */
    unsetBold(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_checkbox).
     */
    unsetCheckbox(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_font_strikethrough).
     */
    unsetFontStrikethrough(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_hidden).
     */
    unsetHidden(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_hyperlink_style).
     */
    unsetHyperlinkStyle(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_italic).
     */
    unsetItalic(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_quote_prefix).
     */
    unsetQuotePrefix(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_shrink).
     */
    unsetShrink(): Format;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#method.unset_text_wrap).
     */
    unsetTextWrap(): Format;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Formula.html).
 */
export class Formula {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Formula;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Formula.html#method.new).
     */
    constructor(formula: string);
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Formula.html#method.set_result).
     */
    setResult(result: string): Formula;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html).
 */
export class Image {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.height_dpi).
     */
    heightDpi(): number;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.height).
     */
    height(): number;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.new_from_buffer).
     */
    constructor(buffer: Uint8Array | number[]);
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_alt_text).
     */
    setAltText(alt_text: string): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_decorative).
     */
    setDecorative(enable: boolean): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_height).
     */
    setHeight(height: number): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_object_movement).
     */
    setObjectMovement(option: ObjectMovement): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_scale_height).
     */
    setScaleHeight(scale: number): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_scale_to_size).
     */
    setScaleToSize(width: number, height: number, keep_aspect_ratio: boolean): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_scale_width).
     */
    setScaleWidth(scale: number): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_url).
     */
    setUrl(link: string | Url): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.set_width).
     */
    setWidth(width: number): Image;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.width_dpi).
     */
    widthDpi(): number;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Image.html#method.width).
     */
    width(): number;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html).
 */
export class Note {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.add_author_prefix).
     */
    addAuthorPrefix(enable: boolean): Note;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.new).
     */
    constructor(text: string);
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.reset_text).
     */
    resetText(text: string): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_alt_text).
     */
    setAltText(alt_text: string): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_author).
     */
    setAuthor(name: string): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_background_color).
     */
    setBackgroundColor(color: Color | number | (string & {})): Note;
    /**
     * @hidden
     */
    setFontFamily(font_family: number): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_font_name).
     */
    setFontName(font_name: string): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_font_size).
     */
    setFontSize(font_size: number): Note;
    /**
     * @hidden
     */
    setFormat(format: string | Format): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_height).
     */
    setHeight(height: number): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_object_movement).
     */
    setObjectMovement(option: ObjectMovement): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_visible).
     */
    setVisible(enable: boolean): Note;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Note.html#method.set_width).
     */
    setWidth(width: number): Note;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html).
 */
export class PivotTable {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.add_column_field).
     */
    addColumnField(name: string): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.add_filter_field).
     */
    addFilterField(name: string): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.add_row_field).
     */
    addRowField(name: string): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.add_value_field).
     */
    addValueField(value_field: PivotTableValueField): PivotTable;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.set_column_grand_totals).
     */
    setColumnGrandTotals(enable: boolean): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.set_data_source).
     */
    setDataSource(source: string | [string, number, number, number, number]): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.set_field_names).
     */
    setFieldNames(field_names: string[]): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.set_layout).
     */
    setLayout(layout: PivotTableLayout): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.set_row_grand_totals).
     */
    setRowGrandTotals(enable: boolean): PivotTable;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTable.html#method.set_style).
     */
    setStyle(style: PivotTableStyle): PivotTable;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTableValueField.html).
 */
export class PivotTableValueField {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): PivotTableValueField;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTableValueField.html#method.new).
     */
    constructor(field: string);
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTableValueField.html#method.set_custom_name).
     */
    setCustomName(name: string): PivotTableValueField;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTableValueField.html#method.set_function).
     */
    setFunction(_function: PivotTableFunction): PivotTableValueField;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.PivotTableValueField.html#method.set_num_format).
     */
    setNumFormat(num_format: string): PivotTableValueField;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html).
 */
export class ProtectionOptions {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ProtectionOptions;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.contents).
     */
    contents: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.delete_columns).
     */
    deleteColumns: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.delete_rows).
     */
    deleteRows: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.edit_objects).
     */
    editObjects: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.edit_scenarios).
     */
    editScenarios: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.format_cells).
     */
    formatCells: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.format_columns).
     */
    formatColumns: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.format_rows).
     */
    formatRows: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.insert_columns).
     */
    insertColumns: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.insert_links).
     */
    insertLinks: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.insert_rows).
     */
    insertRows: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.select_locked_cells).
     */
    selectLockedCells: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.select_unlocked_cells).
     */
    selectUnlockedCells: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.sort).
     */
    sort: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.use_autofilter).
     */
    useAutofilter: boolean;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ProtectionOptions.html#structfield.use_pivot_tables).
     */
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

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html).
 */
export class Shape {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_alt_text).
     */
    setAltText(alt_text: string): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_font).
     */
    setFont(font: ShapeFont): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_format).
     */
    setFormat(format: ShapeFormat | ShapeLine | ShapeSolidFill | ShapePatternFill | ShapeGradientFill): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_height).
     */
    setHeight(height: number): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_object_movement).
     */
    setObjectMovement(option: ObjectMovement): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_text_link).
     */
    setTextLink(cell: string | Formula): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_text_options).
     */
    setTextOptions(text_options: ShapeText): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_text).
     */
    setText(text: string): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_url).
     */
    setUrl(link: string | Url): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.set_width).
     */
    setWidth(width: number): Shape;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Shape.html#method.textbox).
     */
    static textbox(): Shape;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html).
 */
export class ShapeFont {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_bold).
     */
    setBold(): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_character_set).
     */
    setCharacterSet(character_set: number): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_color).
     */
    setColor(color: Color | number | (string & {})): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_italic).
     */
    setItalic(): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_name).
     */
    setName(font_name: string): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_pitch_family).
     */
    setPitchFamily(family: number): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_right_to_left).
     */
    setRightToLeft(enable: boolean): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_size).
     */
    setSize(font_size: number): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_strikethrough).
     */
    setStrikethrough(): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.set_underline).
     */
    setUnderline(): ShapeFont;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFont.html#method.unset_bold).
     */
    unsetBold(): ShapeFont;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html).
 */
export class ShapeFormat {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html#method.set_gradient_fill).
     */
    setGradientFill(fill: ShapeGradientFill): ShapeFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html#method.set_line).
     */
    setLine(line: ShapeLine): ShapeFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html#method.set_no_fill).
     */
    setNoFill(): ShapeFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html#method.set_no_line).
     */
    setNoLine(): ShapeFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html#method.set_pattern_fill).
     */
    setPatternFill(fill: ShapePatternFill): ShapeFormat;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeFormat.html#method.set_solid_fill).
     */
    setSolidFill(fill: ShapeSolidFill): ShapeFormat;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeGradientFill.html).
 */
export class ShapeGradientFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeGradientFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeGradientFill.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeGradientFill.html#method.set_angle).
     */
    setAngle(angle: number): ShapeGradientFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeGradientFill.html#method.set_gradient_stops).
     */
    setGradientStops(gradient_stops: ShapeGradientStop[]): ShapeGradientFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeGradientFill.html#method.set_type).
     */
    setType(gradient_type: ShapeGradientFillType): ShapeGradientFill;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeGradientStop.html).
 */
export class ShapeGradientStop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeGradientStop;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeGradientStop.html#method.new).
     */
    constructor(color: Color | number | (string & {}), position: number);
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeLine.html).
 */
export class ShapeLine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeLine.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeLine.html#method.set_color).
     */
    setColor(color: Color | number | (string & {})): ShapeLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeLine.html#method.set_dash_type).
     */
    setDashType(dash_type: ShapeLineDashType): ShapeLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeLine.html#method.set_hidden).
     */
    setHidden(enable: boolean): ShapeLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeLine.html#method.set_transparency).
     */
    setTransparency(transparency: number): ShapeLine;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeLine.html#method.set_width).
     */
    setWidth(width: number): ShapeLine;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapePatternFill.html).
 */
export class ShapePatternFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapePatternFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapePatternFill.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapePatternFill.html#method.set_background_color).
     */
    setBackgroundColor(color: Color | number | (string & {})): ShapePatternFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapePatternFill.html#method.set_foreground_color).
     */
    setForegroundColor(color: Color | number | (string & {})): ShapePatternFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapePatternFill.html#method.set_pattern).
     */
    setPattern(pattern: ShapePatternFillType): ShapePatternFill;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeSolidFill.html).
 */
export class ShapeSolidFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeSolidFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeSolidFill.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeSolidFill.html#method.set_color).
     */
    setColor(color: Color | number | (string & {})): ShapeSolidFill;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeSolidFill.html#method.set_transparency).
     */
    setTransparency(transparency: number): ShapeSolidFill;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeText.html).
 */
export class ShapeText {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeText;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeText.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeText.html#method.set_direction).
     */
    setDirection(direction: ShapeTextDirection): ShapeText;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeText.html#method.set_horizontal_alignment).
     */
    setHorizontalAlignment(alignment: ShapeTextHorizontalAlignment): ShapeText;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.ShapeText.html#method.set_vertical_alignment).
     */
    setVerticalAlignment(alignment: ShapeTextVerticalAlignment): ShapeText;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html).
 */
export class Sparkline {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_column_order).
     */
    setColumnOrder(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_custom_max).
     */
    setCustomMax(max: number): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_custom_min).
     */
    setCustomMin(min: number): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_date_range).
     */
    setDateRange(range: ChartRangeLike): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_first_point_color).
     */
    setFirstPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_group_max).
     */
    setGroupMax(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_group_min).
     */
    setGroupMin(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_high_point_color).
     */
    setHighPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_last_point_color).
     */
    setLastPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_line_weight).
     */
    setLineWeight(weight: number): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_low_point_color).
     */
    setLowPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_markers_color).
     */
    setMarkersColor(color: Color | number | (string & {})): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_negative_points_color).
     */
    setNegativePointsColor(color: Color | number | (string & {})): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_range).
     */
    setRange(range: ChartRangeLike): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_right_to_left).
     */
    setRightToLeft(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_sparkline_color).
     */
    setSparklineColor(color: Color | number | (string & {})): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_style).
     */
    setStyle(style: number): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.set_type).
     */
    setType(sparkline_type: SparklineType): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_axis).
     */
    showAxis(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_empty_cells_as).
     */
    showEmptyCellsAs(option: ChartEmptyCells): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_first_point).
     */
    showFirstPoint(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_hidden_data).
     */
    showHiddenData(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_high_point).
     */
    showHighPoint(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_last_point).
     */
    showLastPoint(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_low_point).
     */
    showLowPoint(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_markers).
     */
    showMarkers(enable: boolean): Sparkline;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Sparkline.html#method.show_negative_points).
     */
    showNegativePoints(enable: boolean): Sparkline;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html).
 */
export class Table {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_alt_text_title).
     */
    setAltTextTitle(title: string): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_alt_text).
     */
    setAltText(alt_text: string): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_autofilter).
     */
    setAutofilter(enable: boolean): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_banded_columns).
     */
    setBandedColumns(enable: boolean): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_banded_rows).
     */
    setBandedRows(enable: boolean): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_columns).
     */
    setColumns(columns: TableColumn[]): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_first_column).
     */
    setFirstColumn(enable: boolean): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_header_row).
     */
    setHeaderRow(enable: boolean): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_last_column).
     */
    setLastColumn(enable: boolean): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_name).
     */
    setName(name: string): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_style).
     */
    setStyle(style: TableStyle): Table;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Table.html#method.set_total_row).
     */
    setTotalRow(enable: boolean): Table;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html).
 */
export class TableColumn {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): TableColumn;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html#method.set_format).
     */
    setFormat(format: string | Format): TableColumn;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html#method.set_formula).
     */
    setFormula(formula: string | Formula): TableColumn;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html#method.set_header_format).
     */
    setHeaderFormat(format: string | Format): TableColumn;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html#method.set_header).
     */
    setHeader(caption: string): TableColumn;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html#method.set_total_function).
     */
    setTotalFunction(_function: TableFunction): TableColumn;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.TableColumn.html#method.set_total_label).
     */
    setTotalLabel(label: string): TableColumn;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Url.html).
 */
export class Url {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Url;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Url.html#method.new).
     */
    constructor(link: string);
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Url.html#method.set_text).
     */
    setText(text: string): Url;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Url.html#method.set_tip).
     */
    setTip(tip: string): Url;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html).
 */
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
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.define_name).
     */
    defineName(name: string, formula: string): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.new).
     */
    constructor();
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.read_only_recommended).
     */
    readOnlyRecommended(): Workbook;
    /**
     * Save the workbook as an xlsx file and return its bytes.
     */
    saveToBufferSync(): Uint8Array;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.set_calculation_mode).
     */
    setCalculationMode(mode: CalculationMode): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.set_default_format).
     */
    setDefaultFormat(format: Format, row_height: number, col_width: number): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.set_properties).
     */
    setProperties(properties: DocProperties): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.set_tab_ratio).
     */
    setTabRatio(ratio: number): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.set_vba_name).
     */
    setVbaName(name: string): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.set_zip_compression_level).
     */
    setZipCompressionLevel(level: number): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.use_excel_2023_theme).
     */
    useExcel2023Theme(): Workbook;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Workbook.html#method.use_zip_large_file).
     */
    useZipLargeFile(enable: boolean): Workbook;
    /**
     * Get a worksheet by its index in the order the worksheets were added.
     */
    worksheetFromIndex(index: number): Worksheet;
    /**
     * Get a worksheet by its name.
     */
    worksheetFromName(name: string): Worksheet;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html).
 */
export class Worksheet {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.add_conditional_format).
     */
    addConditionalFormat(first_row: number, first_col: number, last_row: number, last_col: number, conditional_format: ConditionalFormat): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.add_data_validation).
     */
    addDataValidation(first_row: number, first_col: number, last_row: number, last_col: number, data_validation: DataValidation): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.add_pivot_table).
     */
    addPivotTable(row: number, col: number, pivot_table: PivotTable): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.add_sparkline_group).
     */
    addSparklineGroup(first_row: number, first_col: number, last_row: number, last_col: number, sparkline: Sparkline): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.add_sparkline).
     */
    addSparkline(row: number, col: number, sparkline: Sparkline): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.add_table).
     */
    addTable(first_row: number, first_col: number, last_row: number, last_col: number, table: Table): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.autofilter).
     */
    autofilter(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.autofit).
     */
    autofit(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.clear_cell_format).
     */
    clearCellFormat(row: number, col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.clear_cell).
     */
    clearCell(row: number, col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.embed_image_with_format).
     */
    embedImageWithFormat(row: number, col: number, image: Image, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.embed_image).
     */
    embedImage(row: number, col: number, image: Image): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.filter_automatic_off).
     */
    filterAutomaticOff(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.filter_column).
     */
    filterColumn(col: number, filter_condition: FilterCondition): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.group_columns_collapsed).
     */
    groupColumnsCollapsed(first_col: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.group_columns).
     */
    groupColumns(first_col: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.group_rows_collapsed).
     */
    groupRowsCollapsed(first_row: number, last_row: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.group_rows).
     */
    groupRows(first_row: number, last_row: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.group_symbols_above).
     */
    groupSymbolsAbove(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.group_symbols_to_left).
     */
    groupSymbolsToLeft(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.hide_unused_rows).
     */
    hideUnusedRows(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.ignore_error_range).
     */
    ignoreErrorRange(first_row: number, first_col: number, last_row: number, last_col: number, error_type: IgnoreError): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.ignore_error).
     */
    ignoreError(row: number, col: number, error_type: IgnoreError): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_background_image).
     */
    insertBackgroundImage(image: Image): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_button_with_offset).
     */
    insertButtonWithOffset(row: number, col: number, button: Button, x_offset: number, y_offset: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_button).
     */
    insertButton(row: number, col: number, button: Button): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_chart_with_offset).
     */
    insertChartWithOffset(row: number, col: number, chart: Chart, x_offset: number, y_offset: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_chart).
     */
    insertChart(row: number, col: number, chart: Chart): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_checkbox_with_format).
     */
    insertCheckboxWithFormat(row: number, col: number, boolean: boolean, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_checkbox).
     */
    insertCheckbox(row: number, col: number, boolean: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_image_fit_to_cell_centered).
     */
    insertImageFitToCellCentered(row: number, col: number, image: Image): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_image_fit_to_cell).
     */
    insertImageFitToCell(row: number, col: number, image: Image, keep_aspect_ratio: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_image_with_offset).
     */
    insertImageWithOffset(row: number, col: number, image: Image, x_offset: number, y_offset: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_image).
     */
    insertImage(row: number, col: number, image: Image): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_note).
     */
    insertNote(row: number, col: number, note: Note): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_shape_with_offset).
     */
    insertShapeWithOffset(row: number, col: number, shape: Shape, x_offset: number, y_offset: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_shape).
     */
    insertShape(row: number, col: number, shape: Shape): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.merge_range).
     */
    mergeRange(first_row: number, first_col: number, last_row: number, last_col: number, string: string, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.name).
     */
    name(): string;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.protect_with_options).
     */
    protectWithOptions(options: ProtectionOptions): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.protect_with_password).
     */
    protectWithPassword(password: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.protect).
     */
    protect(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_active).
     */
    setActive(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_autofit_max_row).
     */
    setAutofitMaxRow(max_row: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_autofit_max_width).
     */
    setAutofitMaxWidth(max_width: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_cell_format).
     */
    setCellFormat(row: number, col: number, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_autofit_width).
     */
    setColumnAutofitWidth(col: number, width: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_format).
     */
    setColumnFormat(col: number, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_hidden).
     */
    setColumnHidden(col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_range_format).
     */
    setColumnRangeFormat(first_col: number, last_col: number, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_range_hidden).
     */
    setColumnRangeHidden(first_col: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_range_width_pixels).
     */
    setColumnRangeWidthPixels(first_col: number, last_col: number, width: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_range_width).
     */
    setColumnRangeWidth(first_col: number, last_col: number, width: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_width_pixels).
     */
    setColumnWidthPixels(col: number, width: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_column_width).
     */
    setColumnWidth(col: number, width: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_default_format).
     */
    setDefaultFormat(format: Format, row_height: number, col_width: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_default_note_author).
     */
    setDefaultNoteAuthor(name: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_default_row_height_pixels).
     */
    setDefaultRowHeightPixels(height: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_default_row_height).
     */
    setDefaultRowHeight(height: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_first_tab).
     */
    setFirstTab(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_footer_image).
     */
    setFooterImage(image: Image, position: HeaderImagePosition): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_footer).
     */
    setFooter(footer: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_formula_result_default).
     */
    setFormulaResultDefault(result: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_formula_result).
     */
    setFormulaResult(row: number, col: number, result: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_freeze_panes_top_cell).
     */
    setFreezePanesTopCell(row: number, col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_freeze_panes).
     */
    setFreezePanes(row: number, col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_header_footer_align_with_page).
     */
    setHeaderFooterAlignWithPage(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_header_footer_scale_with_doc).
     */
    setHeaderFooterScaleWithDoc(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_header_image).
     */
    setHeaderImage(image: Image, position: HeaderImagePosition): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_header).
     */
    setHeader(header: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_hidden_zeroes).
     */
    setHiddenZeroes(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_hidden).
     */
    setHidden(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_infinity_value).
     */
    setInfinityValue(value: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_landscape).
     */
    setLandscape(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_margins).
     */
    setMargins(left: number, right: number, top: number, bottom: number, header: number, footer: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_name).
     */
    setName(name: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_nan_value).
     */
    setNanValue(value: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_neg_infinity_value).
     */
    setNegInfinityValue(value: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_page_breaks).
     */
    setPageBreaks(breaks: number[]): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_page_order).
     */
    setPageOrder(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_paper_size).
     */
    setPaperSize(paper_size: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_portrait).
     */
    setPortrait(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_area).
     */
    setPrintArea(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_black_and_white).
     */
    setPrintBlackAndWhite(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_center_horizontally).
     */
    setPrintCenterHorizontally(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_center_vertically).
     */
    setPrintCenterVertically(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_draft).
     */
    setPrintDraft(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_first_page_number).
     */
    setPrintFirstPageNumber(page_number: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_fit_to_pages).
     */
    setPrintFitToPages(width: number, height: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_gridlines).
     */
    setPrintGridlines(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_headings).
     */
    setPrintHeadings(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_print_scale).
     */
    setPrintScale(scale: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_range_format_with_border).
     */
    setRangeFormatWithBorder(first_row: number, first_col: number, last_row: number, last_col: number, cell_format: Format, border_format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_range_format).
     */
    setRangeFormat(first_row: number, first_col: number, last_row: number, last_col: number, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_repeat_columns).
     */
    setRepeatColumns(first_col: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_repeat_rows).
     */
    setRepeatRows(first_row: number, last_row: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_right_to_left).
     */
    setRightToLeft(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_row_format).
     */
    setRowFormat(row: number, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_row_height_pixels).
     */
    setRowHeightPixels(row: number, height: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_row_height).
     */
    setRowHeight(row: number, height: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_row_hidden).
     */
    setRowHidden(row: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_row_unhidden).
     */
    setRowUnhidden(row: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_screen_gridlines).
     */
    setScreenGridlines(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_selected).
     */
    setSelected(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_selection).
     */
    setSelection(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_tab_color).
     */
    setTabColor(color: Color | number | (string & {})): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_top_left_cell).
     */
    setTopLeftCell(row: number, col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_vba_name).
     */
    setVbaName(name: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_vertical_page_breaks).
     */
    setVerticalPageBreaks(breaks: number[]): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_very_hidden).
     */
    setVeryHidden(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_view_normal).
     */
    setViewNormal(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_view_page_break_preview).
     */
    setViewPageBreakPreview(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_view_page_layout).
     */
    setViewPageLayout(): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_zoom_to_fit).
     */
    setZoomToFit(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.set_zoom).
     */
    setZoom(zoom: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.show_all_notes).
     */
    showAllNotes(enable: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.unprotect_range_with_options).
     */
    unprotectRangeWithOptions(first_row: number, first_col: number, last_row: number, last_col: number, name: string, password: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.unprotect_range).
     */
    unprotectRange(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_array_formula_with_format).
     */
    writeArrayFormulaWithFormat(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_array_formula).
     */
    writeArrayFormula(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_blank).
     */
    writeBlank(row: number, col: number, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_boolean_with_format).
     */
    writeBooleanWithFormat(row: number, col: number, boolean: boolean, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_boolean).
     */
    writeBoolean(row: number, col: number, boolean: boolean): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_column_matrix).
     */
    writeColumnMatrix(row: number, col: number, data: ExcelDataMatrix): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_column_with_format).
     */
    writeColumnWithFormat(row: number, col: number, data: ExcelDataArray, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_column).
     */
    writeColumn(row: number, col: number, data: ExcelDataArray): Worksheet;
    /**
     * @hidden
     */
    writeDateWithFormat(row: number, col: number, date: Date | ExcelDateTime, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_datetime_with_format).
     */
    writeDatetimeWithFormat(row: number, col: number, datetime: Date | ExcelDateTime, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_datetime).
     */
    writeDatetime(row: number, col: number, datetime: Date | ExcelDateTime): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_dynamic_array_formula_with_format).
     */
    writeDynamicArrayFormulaWithFormat(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_dynamic_array_formula).
     */
    writeDynamicArrayFormula(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_dynamic_formula_with_format).
     */
    writeDynamicFormulaWithFormat(row: number, col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_dynamic_formula).
     */
    writeDynamicFormula(row: number, col: number, formula: string | Formula): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_formula_with_format).
     */
    writeFormulaWithFormat(row: number, col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_formula).
     */
    writeFormula(row: number, col: number, formula: string | Formula): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_number_with_format).
     */
    writeNumberWithFormat(row: number, col: number, number: number, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_number).
     */
    writeNumber(row: number, col: number, number: number): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_rich_string_with_format).
     */
    writeRichStringWithFormat(row: number, col: number, rich_string: RichString | [Format, string][], format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_rich_string).
     */
    writeRichString(row: number, col: number, rich_string: RichString | [Format, string][]): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_row_matrix).
     */
    writeRowMatrix(row: number, col: number, data: ExcelDataMatrix): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_row_with_format).
     */
    writeRowWithFormat(row: number, col: number, data: ExcelDataArray, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_row).
     */
    writeRow(row: number, col: number, data: ExcelDataArray): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_string_with_format).
     */
    writeStringWithFormat(row: number, col: number, string: string, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_string).
     */
    writeString(row: number, col: number, string: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_url_with_format).
     */
    writeUrlWithFormat(row: number, col: number, link: string | Url, format: Format): Worksheet;
    /**
     * @hidden
     */
    writeUrlWithOptions(row: number, col: number, link: string | Url, text: string, tip: string, format: Format | undefined): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_url_with_text).
     */
    writeUrlWithText(row: number, col: number, link: string | Url, text: string): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_url).
     */
    writeUrl(row: number, col: number, link: string | Url): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write_with_format).
     */
    writeWithFormat(row: number, col: number, data: ExcelData, format: Format): Worksheet;
    /**
     * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Worksheet.html#method.write).
     */
    write(row: number, col: number, data: ExcelData): Worksheet;
}

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.cell_autofit_width.html).
 */
export function cellAutofitWidth(string: string): number;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.cell_range.html).
 */
export function cellRange(first_row: number, first_col: number, last_row: number, last_col: number): string;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.cell_range_absolute.html).
 */
export function cellRangeAbsolute(first_row: number, first_col: number, last_row: number, last_col: number): string;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.check_name.html).
 */
export function checkName(name: string): void;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.check_sheet_name.html).
 */
export function checkSheetName(name: string): void;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.column_name_to_number.html).
 */
export function columnNameToNumber(column: string): number;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.column_number_to_name.html).
 */
export function columnNumberToName(col_num: number): string;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.quote_sheet_name.html).
 */
export function quoteSheetName(sheetname: string): string;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.row_col_to_cell.html).
 */
export function rowColToCell(row: number, col: number): string;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.row_col_to_cell_absolute.html).
 */
export function rowColToCellAbsolute(row: number, col: number): string;

export function start(): void;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.worksheet_range.html).
 */
export function worksheetRange(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): string;

/**
 * See the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/fn.worksheet_range_absolute.html).
 */
export function worksheetRangeAbsolute(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): string;
