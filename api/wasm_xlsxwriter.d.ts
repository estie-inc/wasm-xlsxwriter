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
 * A type to represent a Chart border. It can be used interchangeably with
 * {@link ChartLine}.
 *
 * Excel uses the chart element names "Line" and "Border" depending on the
 * context. For a Line chart the line is represented by a line property but for
 * a Column chart the line becomes the border. Both of these share the same
 * properties and are both represented in `wasm-xlsxwriter` by the
 * {@link ChartLine} class.
 *
 * The `ChartBorder` type is a type alias of {@link ChartLine} for use as a
 * syntactic shortcut where you would expect to write `ChartBorder` instead of
 * `ChartLine`.
 *
 * # Examples
 *
 * An example of formatting the border in a chart element.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setBorder(new ChartLine().setColor("#FF9900").setWidth(5.25).setDashType("SquareDot").setTransparency(70)).setNoFill()));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_border_formatting.png">
 */
export type ChartBorder = ChartLine;


/**
 * The `CalculationMode` enum defines the formula calculation modes for a
 * workbook.
 *
 * It is used with {@link Workbook#setCalculationMode}.
 */
export type CalculationMode = "Automatic" | "Manual" | "Partial";

/**
 * The `ChartAxisCrossing` enum defines the {@link ChartAxis} crossing point for
 * the opposite axis.
 *
 * By default Excel sets chart axes to cross at 0. If required you can use
 * {@link ChartAxis#setCrossing} and {@link ChartAxisCrossing} to define another
 * point where the opposite axis will cross the current axis.
 *
 * # Examples
 *
 * A chart example demonstrating setting the point where the axes will cross.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series using Excel formula syntax to describe the range.
 * chart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$5").setValues("Sheet1!$B$1:$B$5"));
 *
 * // Set the X-axis crossing at a category index.
 * chart.xAxis().setCrossing({ CategoryNumber: 3 });
 *
 * // Set the Y-axis crossing at a value.
 * chart.yAxis().setCrossing({ AxisValue: 20.0 });
 *
 * // Hide legend for clarity.
 * chart.legend().setHidden();
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_crossing1.png">
 *
 * For reference here is the default chart without default crossings:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_crossing2.png">
 */
export type ChartAxisCrossing = "Automatic" | "Min" | "Max" | { CategoryNumber: number } | { AxisValue: number };

/**
 * The `ChartAxisDateUnitType` enum defines the {@link Chart} axis date unit types.
 *
 * Define the unit type for the major or minor unit in a Chart Date axis.
 */
export type ChartAxisDateUnitType = "Days" | "Months" | "Years";

/**
 * The `ChartAxisDisplayUnitType` enum defines the {@link Chart} axis date display
 * unit types.
 *
 * Define the display unit type for chart axes such as "Thousands" or
 * "Millions".
 */
export type ChartAxisDisplayUnitType = "None" | "Hundreds" | "Thousands" | "TenThousands" | "HundredThousands" | "Millions" | "TenMillions" | "HundredMillions" | "Billions" | "Trillions";

/**
 * The `ChartAxisLabelAlignment` enum defines the {@link ChartAxis} crossing point for
 * the opposite axis.
 */
export type ChartAxisLabelAlignment = "Center" | "Left" | "Right";

/**
 * The `ChartAxisLabelPosition` enum defines the {@link Chart} axis label
 * positions.
 *
 * This property is used in conjunction with
 * {@link ChartAxis#setLabelPosition}.
 *
 * # Examples
 *
 * A chart example demonstrating setting the label position for an axis.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series using Excel formula syntax to describe the range.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
 *
 * // Set the axis label position to the bottom of the chart.
 * chart.xAxis().setLabelPosition("Low");
 *
 * // Hide legend for clarity.
 * chart.legend().setHidden();
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_axis_set_label_position.png">
 */
export type ChartAxisLabelPosition = "NextTo" | "High" | "Low" | "None";

/**
 * The `ChartAxisTickType` enum defines the {@link Chart} axis tick types.
 *
 * Excel supports 4 types of tick position:
 *
 * - None
 * - Inside only
 * - Outside only
 * - Cross - inside and outside
 *
 * Used in conjunction with {@link ChartAxis#setMajorTickType} and
 * {@link ChartAxis#setMinorTickType}.
 *
 * # Examples
 *
 * A chart example demonstrating setting the tick types for chart axes.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series using Excel formula syntax to describe the range.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
 *
 * // Set the tick types for chart axes.
 * chart.xAxis().setMajorTickType("None");
 * chart.yAxis().setMajorTickType("Outside").setMinorTickType("Cross");
 *
 * // Hide legend for clarity.
 * chart.legend().setHidden();
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_axis_set_major_tick_type.png">
 */
export type ChartAxisTickType = "None" | "Inside" | "Outside" | "Cross";

/**
 * The `ChartDataLabelPosition` enum defines the {@link Chart} data label positions.
 *
 * In Excel the available data label positions vary for different chart
 * types. The available, and default, positions are:
 *
 * | Position      | Line, Scatter | Bar, Column   | Pie, Doughnut | Area, Radar   |
 * | :------------ | :------------ | :------------ | :------------ | :------------ |
 * | `Center`      | Yes           | Yes           | Yes           | Yes (default) |
 * | `Right`       | Yes (default) |               |               |               |
 * | `Left`        | Yes           |               |               |               |
 * | `Above`       | Yes           |               |               |               |
 * | `Below`       | Yes           |               |               |               |
 * | `InsideBase`  |               | Yes           |               |               |
 * | `InsideEnd`   |               | Yes           | Yes           |               |
 * | `OutsideEnd`  |               | Yes (default) | Yes           |               |
 * | `BestFit`     |               |               | Yes (default) |               |
 */
export type ChartDataLabelPosition = "Default" | "Center" | "Right" | "Left" | "Above" | "Below" | "InsideBase" | "InsideEnd" | "OutsideEnd" | "BestFit";

/**
 * The `ChartEmptyCells` enum defines the {@link Chart} empty cell options.
 *
 * This enum defines the Excel chart options for handling empty cell in the
 * chart data ranges.
 *
 * These options can be set using the {@link Chart#showEmptyCellsAs} method.
 */
export type ChartEmptyCells = "Gaps" | "Zero" | "Connected";

/**
 * The `ChartErrorBarsDirection` enum defines the error bar direction for a
 * chart series {@link ChartErrorBars}.
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_error_bars_directions.png">
 */
export type ChartErrorBarsDirection = "Both" | "Minus" | "Plus";

/**
 * The `ChartGradientFillType` enum defines the gradient types of a
 * {@link ChartGradientFill}.
 *
 * The four gradient types supported by Excel are:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_fill_types.png">
 */
export type ChartGradientFillType = "Linear" | "Radial" | "Rectangular" | "Path";

/**
 * The `ChartLegendPosition` enum defines the {@link Chart} legend positions.
 *
 * Excel allows the following positions of the chart legend:
 *
 * <img src="https://rustxlsxwriter.github.io/images/legend_position.png">
 *
 * These positions can be set using the {@link ChartLegend#setPosition} method
 * and the `ChartLegendPosition` enum values.
 */
export type ChartLegendPosition = "Right" | "Left" | "Top" | "Bottom" | "TopRight";

/**
 * The `ChartLineDashType` enum defines the {@link Chart} line dash types.
 */
export type ChartLineDashType = "Solid" | "RoundDot" | "SquareDot" | "Dash" | "DashDot" | "LongDash" | "LongDashDot" | "LongDashDotDot";

/**
 * The `ChartMarkerType` enum defines the {@link Chart} marker types.
 */
export type ChartMarkerType = "Square" | "Diamond" | "Triangle" | "X" | "Star" | "ShortDash" | "LongDash" | "Circle" | "PlusSign";

/**
 * The `ChartPatternFillType` enum defines the {@link Chart} pattern fill types.
 */
export type ChartPatternFillType = "Dotted5Percent" | "Dotted10Percent" | "Dotted20Percent" | "Dotted25Percent" | "Dotted30Percent" | "Dotted40Percent" | "Dotted50Percent" | "Dotted60Percent" | "Dotted70Percent" | "Dotted75Percent" | "Dotted80Percent" | "Dotted90Percent" | "DiagonalStripesLightDownwards" | "DiagonalStripesLightUpwards" | "DiagonalStripesDarkDownwards" | "DiagonalStripesDarkUpwards" | "DiagonalStripesWideDownwards" | "DiagonalStripesWideUpwards" | "VerticalStripesLight" | "HorizontalStripesLight" | "VerticalStripesNarrow" | "HorizontalStripesNarrow" | "VerticalStripesDark" | "HorizontalStripesDark" | "StripesBackslashes" | "StripesForwardSlashes" | "HorizontalStripesAlternating" | "VerticalStripesAlternating" | "SmallConfetti" | "LargeConfetti" | "Zigzag" | "Wave" | "DiagonalBrick" | "HorizontalBrick" | "Weave" | "Plaid" | "Divot" | "DottedGrid" | "DottedDiamond" | "Shingle" | "Trellis" | "Sphere" | "SmallGrid" | "LargeGrid" | "SmallCheckerboard" | "LargeCheckerboard" | "OutlinedDiamondGrid" | "SolidDiamondGrid";

/**
 * The `ChartTrendlineType` enum defines the trendline types of a
 * {@link ChartSeries}.
 *
 * The following are the trendline types supported by Excel.
 *
 * <img src="https://rustxlsxwriter.github.io/images/trendline_types.png">
 *
 * The trendline type is used in conjunction with the
 * {@link ChartTrendline#setType} method and a {@link ChartSeries}.
 */
export type ChartTrendlineType = "None" | "Exponential" | "Linear" | "Logarithmic" | { Polynomial: number } | "Power" | { MovingAverage: number };

/**
 * The `ChartType` enum define the type of a {@link Chart} object.
 *
 * The main original chart types are supported, see below.
 *
 * Support for newer Excel chart types such as Treemap, Sunburst, Box and
 * Whisker, Statistical Histogram, Waterfall, Funnel and Maps is not currently
 * planned since the underlying structure is substantially different from the
 * implemented chart types.
 */
export type ChartType = "Area" | "AreaStacked" | "AreaPercentStacked" | "Bar" | "BarStacked" | "BarPercentStacked" | "Column" | "ColumnStacked" | "ColumnPercentStacked" | "Doughnut" | "Line" | "LineStacked" | "LinePercentStacked" | "Pie" | "Radar" | "RadarWithMarkers" | "RadarFilled" | "Scatter" | "ScatterStraight" | "ScatterStraightWithMarkers" | "ScatterSmooth" | "ScatterSmoothWithMarkers" | "Stock";

/**
 * The `Color` enum defines Excel colors that can be used throughout the
 * `wasm-xlsxwriter` APIs.
 *
 * There are 3 types of colors within the enum:
 *
 * 1. Predefined named colors like `Color::Green`.
 * 2. User defined RGB colors such as `Color::RGB(0x4F026A)` using a format
 *    similar to html colors like `#RRGGBB`, except as an integer.
 * 3. Theme colors from the standard palette of 60 colors like `Color::Theme(9,
 *    4)`. The theme colors are shown in the image below.
 *
 *    <img
 *    src="https://rustxlsxwriter.github.io/images/theme_color_palette.png">
 *
 *    The syntax for theme colors in `Color` is `Theme(color, shade)` where
 *    `color` is one of the 0-9 values on the top row and `shade` is the
 *    variant in the associated column from 0-5. For example "White, background
 *    1" in the top left is `Theme(0, 0)` and "Orange, Accent 6, Darker 50%" in
 *    the bottom right is `Theme(9, 5)`.
 *
 * Note, there are no plans to support anything other than the default Excel
 * "Office" theme.
 *
 * # Examples
 *
 * The following example demonstrates using different `Color` enum values to
 * set the color of some text in a worksheet.
 *
 * ```ts
 * const format1 = new Format().setFontColor("Red");
 * const format2 = new Format().setFontColor("Green");
 * const format3 = new Format().setFontColor({ RGB: 0x4F026A });
 * const format4 = new Format().setFontColor({ RGB: 0x73CC5F });
 * const format5 = new Format().setFontColor({ Theme: [4, 0] });
 * const format6 = new Format().setFontColor({ Theme: [9, 4] });
 *
 * worksheet.writeStringWithFormat(0, 0, "Red", format1);
 * worksheet.writeStringWithFormat(1, 0, "Green", format2);
 * worksheet.writeStringWithFormat(2, 0, "#4F026A", format3);
 * worksheet.writeStringWithFormat(3, 0, "#73CC5F", format4);
 * worksheet.writeStringWithFormat(4, 0, "Theme (4, 0)", format5);
 * worksheet.writeStringWithFormat(5, 0, "Theme (9, 4)", format6);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/enum_xlsxcolor.png">
 *
 * An example of the different types of color syntax that is supported by the
 * APIs that accept {@link Color} values and that support the `impl Into<Color>`
 * trait.
 *
 * ```ts
 * import { Format, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet.
 * const worksheet = workbook.addWorksheet();
 *
 * // Widen the column for clarity.
 * worksheet.setColumnWidthPixels(0, 80);
 *
 * // Some examples with named color enum values.
 * let colorFormat = new Format().setBackgroundColor("Green");
 * worksheet.writeString(0, 0, "Green");
 * worksheet.writeBlank(0, 1, colorFormat);
 *
 * colorFormat = new Format().setBackgroundColor("Red");
 * worksheet.writeString(1, 0, "Red");
 * worksheet.writeBlank(1, 1, colorFormat);
 *
 * // Write a RGB color using the Color::RGB() enum method.
 * colorFormat = new Format().setBackgroundColor({ RGB: 0xFF7F50 });
 * worksheet.writeString(2, 0, "#FF7F50");
 * worksheet.writeBlank(2, 1, colorFormat);
 *
 * // Write a RGB color with the shorter Html string variant.
 * colorFormat = new Format().setBackgroundColor("#6495ED");
 * worksheet.writeString(3, 0, "#6495ED");
 * worksheet.writeBlank(3, 1, colorFormat);
 *
 * // Write a RGB color with a Html string (but without the `#`).
 * colorFormat = new Format().setBackgroundColor("DCDCDC");
 * worksheet.writeString(4, 0, "#DCDCDC");
 * worksheet.writeBlank(4, 1, colorFormat);
 *
 * // Write a RGB color with the optional u32 variant.
 * colorFormat = new Format().setBackgroundColor(0xDAA520);
 * worksheet.writeString(5, 0, "#DAA520");
 * worksheet.writeBlank(5, 1, colorFormat);
 *
 * // Add a Theme color.
 * colorFormat = new Format().setBackgroundColor({ Theme: [4, 3] });
 * worksheet.writeString(6, 0, "Theme(4, 3)");
 * worksheet.writeBlank(6, 1, colorFormat);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/into_color.png">
 */
export type Color = { RGB: number } | { Theme: [number, number] } | "Default" | "Automatic" | "Black" | "Blue" | "Brown" | "Cyan" | "Gray" | "Green" | "Lime" | "Magenta" | "Navy" | "Orange" | "Pink" | "Purple" | "Red" | "Silver" | "White" | "Yellow";

/**
 * The `ConditionalFormatAverageRule` enum defines the conditional format
 * criteria for {@link ConditionalFormatCell}.
 */
export type ConditionalFormatAverageRule = "AboveAverage" | "BelowAverage" | "EqualOrAboveAverage" | "EqualOrBelowAverage" | "OneStandardDeviationAbove" | "OneStandardDeviationBelow" | "TwoStandardDeviationsAbove" | "TwoStandardDeviationsBelow" | "ThreeStandardDeviationsAbove" | "ThreeStandardDeviationsBelow";

/**
 * The `ConditionalFormatDataBarAxisPosition` enum defines the conditional
 * format axis positions for {@link ConditionalFormatDataBar}.
 *
 * # Examples
 *
 * Example of adding a data bar type conditional formatting to a worksheet
 * with different axis positions.
 *
 * ```ts
 * // Write a standard Excel data bar.
 * let conditionalFormat = new ConditionalFormatDataBar();
 *
 * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
 *
 * // Write a data bar with a midpoint axis.
 * conditionalFormat = new ConditionalFormatDataBar().setAxisPosition("Midpoint");
 *
 * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
 *
 * // Write a standard Excel data bar with negative data
 * conditionalFormat = new ConditionalFormatDataBar();
 *
 * worksheet.addConditionalFormat(2, 5, 11, 5, conditionalFormat);
 *
 * // Write a data bar without an axis.
 * conditionalFormat = new ConditionalFormatDataBar().setAxisPosition("None");
 *
 * worksheet.addConditionalFormat(2, 7, 11, 7, conditionalFormat);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_axis_position.png">
 */
export type ConditionalFormatDataBarAxisPosition = "Automatic" | "Midpoint" | "None";

/**
 * The `ConditionalFormatDataBarDirection` enum defines the conditional format
 * directions for {@link ConditionalFormatDataBar}. This is used to set the data
 * bar conditional format direction to "Right to left", "Left to right" or
 * "Context" (the default) in conjunction with
 * {@link ConditionalFormatDataBar#setDirection}.
 *
 * # Parameters
 *
 * - `direction`: A {@link ConditionalFormatDataBarDirection} enum value.
 *
 * # Examples
 *
 * Example of adding a data bar type conditional formatting to a worksheet
 * without a border
 *
 * ```ts
 * // Write a standard Excel data bar.
 * let conditionalFormat = new ConditionalFormatDataBar();
 *
 * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
 *
 * // Write a data bar without a border.
 * conditionalFormat = new ConditionalFormatDataBar().setDirection("RightToLeft");
 *
 * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_direction.png">
 */
export type ConditionalFormatDataBarDirection = "Context" | "LeftToRight" | "RightToLeft";

/**
 * The `ConditionalFormatDateRule` enum defines the conditional format
 * criteria for {@link ConditionalFormatDate}.
 */
export type ConditionalFormatDateRule = "Yesterday" | "Today" | "Tomorrow" | "Last7Days" | "LastWeek" | "ThisWeek" | "NextWeek" | "LastMonth" | "ThisMonth" | "NextMonth";

/**
 * The `ConditionalFormatIconTypes` enum defines the conditional
 * format icon types for {@link ConditionalFormatIconSet}.
 */
export type ConditionalFormatIconType = "ThreeArrows" | "ThreeArrowsGray" | "ThreeFlags" | "ThreeTrafficLights" | "ThreeTrafficLightsWithRim" | "ThreeSigns" | "ThreeSymbolsCircled" | "ThreeSymbols" | "ThreeStars" | "ThreeTriangles" | "FourArrows" | "FourArrowsGray" | "FourRedToBlack" | "FourHistograms" | "FourTrafficLights" | "FiveArrows" | "FiveArrowsGray" | "FiveHistograms" | "FiveQuadrants" | "FiveBoxes";

/**
 * The `ConditionalFormatTextRule` enum defines the conditional format
 * criteria for {@link ConditionalFormatText}.
 */
export type ConditionalFormatTextRule = { Contains: string } | { DoesNotContain: string } | { BeginsWith: string } | { EndsWith: string };

/**
 * The `ConditionalFormatTopRule` enum defines the conditional format rule for
 * {@link ConditionalFormatCell}.
 */
export type ConditionalFormatTopRule = { Top: number } | { Bottom: number } | { TopPercent: number } | { BottomPercent: number };

/**
 * The `ConditionalFormatType` enum defines the conditional format type
 * for {@link ConditionalFormat2ColorScale}, {@link ConditionalFormat3ColorScale} and
 * {@link ConditionalFormatDataBar}.
 *
 * # Examples
 *
 * Example of adding a 2 color scale type conditional formatting to a worksheet
 * with user defined minimum and maximum values.
 *
 * ```ts
 * // Write a 2 color scale formats with standard Excel colors. The conditional
 * // format is applied from the lowest to the highest value.
 * let conditionalFormat = new ConditionalFormat2ColorScale();
 *
 * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
 *
 * // Write a 2 color scale formats with standard Excel colors but a user
 * // defined range. Values <= 3 will be shown with the minimum color while
 * // values >= 7 will be shown with the maximum color.
 * conditionalFormat = new ConditionalFormat2ColorScale().setMinimum("Number", 3).setMaximum("Number", 7);
 *
 * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_2color_set_minimum.png">
 */
export type ConditionalFormatType = "Automatic" | "Lowest" | "Number" | "Percent" | "Formula" | "Percentile" | "Highest";

/**
 * The `DataValidationErrorStyle` enum defines the type of error dialog that is
 * shown when there is and error in a data validation.
 */
export type DataValidationErrorStyle = "Stop" | "Warning" | "Information";

/**
 * The `FilterCriteria` enum defines logical filter criteria used in an
 * autofilter.
 *
 * These filter criteria are used with the {@link FilterCondition}
 * {@link FilterCondition#addCustomFilter} method.
 *
 * Currently only Excel's string and number filter operations are supported.
 * The numeric style criteria such as `>=` can also be applied to strings (like
 * in Rust) but the string operations like `BeginsWith` are only applied to
 * strings in Excel.
 */
export type FilterCriteria = "EqualTo" | "NotEqualTo" | "GreaterThan" | "GreaterThanOrEqualTo" | "LessThan" | "LessThanOrEqualTo" | "BeginsWith" | "DoesNotBeginWith" | "EndsWith" | "DoesNotEndWith" | "Contains" | "DoesNotContain";

/**
 * The `FontScheme` enum defines the font scheme properties of a {@link Format}.
 * These relate to whether the font is part of the theme or is a custom font.
 */
export type FontScheme = "Body" | "Headings" | "None";

/**
 * The `FormatAlign` enum defines the vertical and horizontal alignment properties
 * of a {@link Format}.
 */
export type FormatAlign = "General" | "Left" | "Center" | "Right" | "Fill" | "Justify" | "CenterAcross" | "Distributed" | "Top" | "Bottom" | "VerticalCenter" | "VerticalJustify" | "VerticalDistributed";

/**
 * The `FormatBorder` enum defines the Excel border types that can be added to
 * a {@link Format} pattern.
 */
export type FormatBorder = "None" | "Thin" | "Medium" | "Dashed" | "Dotted" | "Thick" | "Double" | "Hair" | "MediumDashed" | "DashDot" | "MediumDashDot" | "DashDotDot" | "MediumDashDotDot" | "SlantDashDot";

/**
 * The `FormatDiagonalBorder` enum defines {@link Format} diagonal border types.
 *
 * This is used with the {@link Format#setBorderDiagonal} method.
 */
export type FormatDiagonalBorder = "None" | "BorderUp" | "BorderDown" | "BorderUpDown";

/**
 * The `FormatPattern` enum defines the Excel pattern types that can be added to
 * a {@link Format}.
 */
export type FormatPattern = "None" | "Solid" | "MediumGray" | "DarkGray" | "LightGray" | "DarkHorizontal" | "DarkVertical" | "DarkDown" | "DarkUp" | "DarkGrid" | "DarkTrellis" | "LightHorizontal" | "LightVertical" | "LightDown" | "LightUp" | "LightGrid" | "LightTrellis" | "Gray125" | "Gray0625";

/**
 * The `FormatScript` enum defines the {@link Format} font superscript and subscript
 * properties.
 */
export type FormatScript = "None" | "Superscript" | "Subscript";

/**
 * The `FormatUnderline` enum defines the font underline type in a {@link Format}.
 *
 * The difference between a normal underline and an "accounting" underline is
 * that a normal underline only underlines the text/number in a cell whereas an
 * accounting underline underlines the entire cell width.
 *
 * # Examples
 *
 * The following example demonstrates setting underline properties for a
 * format.
 *
 * ```ts
 * const format1 = new Format().setUnderline("None");
 * const format2 = new Format().setUnderline("Single");
 * const format3 = new Format().setUnderline("Double");
 * const format4 = new Format().setUnderline("SingleAccounting");
 * const format5 = new Format().setUnderline("DoubleAccounting");
 *
 * worksheet.writeWithFormat(0, 0, "None", format1);
 * worksheet.writeWithFormat(1, 0, "Single", format2);
 * worksheet.writeWithFormat(2, 0, "Double", format3);
 * worksheet.writeWithFormat(3, 0, "Single Accounting", format4);
 * worksheet.writeWithFormat(4, 0, "Double Accounting", format5);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_set_underline.png">
 */
export type FormatUnderline = "None" | "Single" | "Double" | "SingleAccounting" | "DoubleAccounting";

/**
 * The `HeaderImagePosition` enum defines the image position in a header or footer.
 *
 * Used with the
 * {@link Worksheet#setHeaderImage} and
 * {@link Worksheet#setFooterImage}
 * methods.
 */
export type HeaderImagePosition = "Left" | "Center" | "Right";

/**
 * The `IgnoreError` enum defines the Excel cell error types that can be
 * ignored.
 *
 * The equivalent options in Excel are:
 *
 * <img src="https://rustxlsxwriter.github.io/images/ignore_errors_dialog.png">
 *
 * Note, some of the items shown in the above dialog such as "Misleading Number
 * Formats" aren't saved in the output file by Excel and can't be turned off
 * permanently.
 *
 * The enum values are used with the {@link Worksheet#ignoreError} and
 * {@link Worksheet#ignoreErrorRange} methods.
 */
export type IgnoreError = "NumberStoredAsText" | "FormulaError" | "FormulaDiffers" | "FormulaRefersToEmptyCells" | "FormulaOmitsCells" | "DataValidationError" | "TwoDigitTextYear" | "UnlockedCellsWithFormula" | "InconsistentColumnFormula";

/**
 * The `ObjectMovement` enum defines the movement of worksheet objects such as
 * images and charts.
 *
 * This enum defines the way control a worksheet object such as [Image],
 * {@link Chart}, {@link Note}, {@link Shape} or
 * {@link Button} moves when the cells underneath it are moved,
 * resized or deleted. This equates to the following Excel options:
 *
 * <img src="https://rustxlsxwriter.github.io/images/object_movement.png">
 *
 * Used with {@link Image#setObjectMovement}.
 */
export type ObjectMovement = "MoveAndSizeWithCells" | "MoveButDontSizeWithCells" | "DontMoveOrSizeWithCells" | "MoveAndSizeWithCellsAfter";

/**
 * The `PivotTableFunction` enum defines the functions used to summarize
 * pivot table value fields.
 *
 * These are the functions in the Excel "Summarize value field by" list. They
 * are used by the {@link PivotTableValueField#setFunction} method. The
 * default function is `"Sum"`.
 *
 * `"Count"` also counts text values, so it can be used
 * with non-numeric fields.
 */
export type PivotTableFunction = "Sum" | "Count" | "Average" | "Max" | "Min" | "Product" | "CountNumbers" | "StdDev" | "StdDevP" | "Var" | "VarP";

/**
 * The `PivotTableLayout` enum defines the report layout of a pivot table.
 *
 * These are the layouts in the Excel "Report Layout" menu. They are used by the
 * {@link PivotTable#setLayout} method to define how the pivot table is
 * displayed.
 */
export type PivotTableLayout = "Compact" | "Outline" | "Tabular";

/**
 * The `PivotTableStyle` enum defines the built-in Excel pivot table styles.
 *
 * These are the styles in the Excel "Pivot Table Styles" gallery. They are
 * used by the {@link PivotTable#setStyle} method. The default style is
 * `"Light16"`. Use `"None"` to turn off the
 * style.
 *
 * <img src="https://rustxlsxwriter.github.io/images/pivot_table_set_style.png">
 */
export type PivotTableStyle = "None" | "Light1" | "Light2" | "Light3" | "Light4" | "Light5" | "Light6" | "Light7" | "Light8" | "Light9" | "Light10" | "Light11" | "Light12" | "Light13" | "Light14" | "Light15" | "Light16" | "Light17" | "Light18" | "Light19" | "Light20" | "Light21" | "Light22" | "Light23" | "Light24" | "Light25" | "Light26" | "Light27" | "Light28" | "Medium1" | "Medium2" | "Medium3" | "Medium4" | "Medium5" | "Medium6" | "Medium7" | "Medium8" | "Medium9" | "Medium10" | "Medium11" | "Medium12" | "Medium13" | "Medium14" | "Medium15" | "Medium16" | "Medium17" | "Medium18" | "Medium19" | "Medium20" | "Medium21" | "Medium22" | "Medium23" | "Medium24" | "Medium25" | "Medium26" | "Medium27" | "Medium28" | "Dark1" | "Dark2" | "Dark3" | "Dark4" | "Dark5" | "Dark6" | "Dark7" | "Dark8" | "Dark9" | "Dark10" | "Dark11" | "Dark12" | "Dark13" | "Dark14" | "Dark15" | "Dark16" | "Dark17" | "Dark18" | "Dark19" | "Dark20" | "Dark21" | "Dark22" | "Dark23" | "Dark24" | "Dark25" | "Dark26" | "Dark27" | "Dark28";

/**
 * The `ShapeGradientFillType` enum defines the gradient types of a
 * {@link ShapeGradientFill}.
 *
 * The four gradient types supported by Excel are:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_fill_types.png">
 */
export type ShapeGradientFillType = "Linear" | "Radial" | "Rectangular" | "Path";

/**
 * The `ShapeLineDashType` enum defines the {@link Shape} line dash types.
 */
export type ShapeLineDashType = "Solid" | "RoundDot" | "SquareDot" | "Dash" | "DashDot" | "LongDash" | "LongDashDot" | "LongDashDotDot";

/**
 * The `ShapePatternFillType` enum defines the {@link Shape} pattern fill types.
 */
export type ShapePatternFillType = "Dotted5Percent" | "Dotted10Percent" | "Dotted20Percent" | "Dotted25Percent" | "Dotted30Percent" | "Dotted40Percent" | "Dotted50Percent" | "Dotted60Percent" | "Dotted70Percent" | "Dotted75Percent" | "Dotted80Percent" | "Dotted90Percent" | "DiagonalStripesLightDownwards" | "DiagonalStripesLightUpwards" | "DiagonalStripesDarkDownwards" | "DiagonalStripesDarkUpwards" | "DiagonalStripesWideDownwards" | "DiagonalStripesWideUpwards" | "VerticalStripesLight" | "HorizontalStripesLight" | "VerticalStripesNarrow" | "HorizontalStripesNarrow" | "VerticalStripesDark" | "HorizontalStripesDark" | "StripesBackslashes" | "StripesForwardSlashes" | "HorizontalStripesAlternating" | "VerticalStripesAlternating" | "SmallConfetti" | "LargeConfetti" | "Zigzag" | "Wave" | "DiagonalBrick" | "HorizontalBrick" | "Weave" | "Plaid" | "Divot" | "DottedGrid" | "DottedDiamond" | "Shingle" | "Trellis" | "Sphere" | "SmallGrid" | "LargeGrid" | "SmallCheckerboard" | "LargeCheckerboard" | "OutlinedDiamondGrid" | "SolidDiamondGrid";

/**
 * The `ShapeTextDirection` enum defines the text direction for {@link Shape} text.
 *
 * See {@link ShapeText#setDirection}.
 */
export type ShapeTextDirection = "Horizontal" | "Rotate270" | "Rotate90" | "Rotate90EastAsian" | "Stacked";

/**
 * The `ShapeTextHorizontalAlignment` enum defines the horizontal alignment for
 * {@link Shape} text.
 *
 * See {@link ShapeText#setHorizontalAlignment}.
 */
export type ShapeTextHorizontalAlignment = "Default" | "Left" | "Center" | "Right";

/**
 * The `ShapeTextVerticalAlignment` enum defines the vertical alignment for
 * {@link Shape} text.
 *
 * See {@link ShapeText#setHorizontalAlignment}.
 */
export type ShapeTextVerticalAlignment = "Top" | "Middle" | "Bottom" | "TopCentered" | "MiddleCentered" | "BottomCentered";

/**
 * The `SparklineType` enum defines {@link Sparkline} types.
 *
 * This is used with the {@link Sparkline#setType}
 * method.
 */
export type SparklineType = "Line" | "Column" | "WinLose";

/**
 * The `TableStyle` enum defines the worksheet table styles.
 *
 * Excel supports 61 different styles for tables divided into Light, Medium and
 * Dark categories. You can set one of these styles using a `TableStyle` enum
 * value.
 *
 * <img src="https://rustxlsxwriter.github.io/images/table_styles.png">
 *
 * The style is set via the {@link Table#setStyle} method. The default table
 * style in Excel is equivalent to `"Medium9"`.
 *
 * # Examples
 *
 * Example of setting the style of a worksheet table.
 *
 * ```ts
 * // Create a new table and set the style.
 * const table = new Table().setStyle("Medium10");
 *
 * // Add the table to the worksheet.
 * worksheet.addTable(2, 1, 6, 5, table);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/table_set_style.png">
 */
export type TableStyle = "None" | "Light1" | "Light2" | "Light3" | "Light4" | "Light5" | "Light6" | "Light7" | "Light8" | "Light9" | "Light10" | "Light11" | "Light12" | "Light13" | "Light14" | "Light15" | "Light16" | "Light17" | "Light18" | "Light19" | "Light20" | "Light21" | "Medium1" | "Medium2" | "Medium3" | "Medium4" | "Medium5" | "Medium6" | "Medium7" | "Medium8" | "Medium9" | "Medium10" | "Medium11" | "Medium12" | "Medium13" | "Medium14" | "Medium15" | "Medium16" | "Medium17" | "Medium18" | "Medium19" | "Medium20" | "Medium21" | "Medium22" | "Medium23" | "Medium24" | "Medium25" | "Medium26" | "Medium27" | "Medium28" | "Dark1" | "Dark2" | "Dark3" | "Dark4" | "Dark5" | "Dark6" | "Dark7" | "Dark8" | "Dark9" | "Dark10" | "Dark11";


/**
 * The `Button` class represents a worksheet button object.
 *
 * The `Button` class is used to create an Excel "Form Control" button object
 * to represent a button on a worksheet.
 *
 * <img src="https://rustxlsxwriter.github.io/images/doc_button_intro.png">
 *
 * The worksheet button object is mainly provided as a way to trigger a VBA
 * macro. See [Working with VBA macros](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/macros/index.html) for more details. It is
 * used in conjunction with the
 * {@link Worksheet#insertButton} method.
 *
 * Note, Button is the only VBA Control supported by `wasm-xlsxwriter`. It is
 * unlikely that any other Excel form elements will be added in the future due
 * to the implementation effort required.
 *
 * Here is a complete example with a button that has a macro attached to it.
 *
 * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Button.html).
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/app_macros.png">
 */
export class Button {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Button;
    /**
     * Create a new Button object to represent an Excel Form Control button.
     */
    constructor();
    /**
     * Set the alt text for the button to help accessibility.
     *
     * The alt text is used with screen readers to help people with visual
     * disabilities.
     *
     * See the following Microsoft documentation on [Everything you need to
     * know to write effective alt
     * text](https://support.microsoft.com/en-us/office/everything-you-need-to-know-to-write-effective-alt-text-df98f884-ca3d-456c-807b-1a1fa82f5dc2).
     *
     * # Parameters
     *
     * - `alt_text`: The alt text string to add to the button.
     */
    setAltText(alt_text: string): Button;
    /**
     * Set the button caption.
     *
     * The default button caption in Excel is "Button 1", "Button 2" etc. This
     * method can be used to change that caption to some other text.
     *
     * # Parameters
     *
     * `caption` - The text to display on the button. It must be less than or
     * equal to 255 characters.
     *
     * # Examples
     *
     * An example of adding an Excel Form Control button to a worksheet. This
     * example demonstrates setting the button caption.
     *
     * ```ts
     * // Add a button with a default caption.
     * let button = new Button();
     * worksheet.insertButton(2, 1, button);
     *
     * // Add a button with a user-defined caption.
     * button = new Button().setCaption("Press Me");
     * worksheet.insertButton(4, 1, button);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/button_set_caption.png">
     */
    setCaption(caption: string): Button;
    /**
     * Set the height of the button in pixels.
     *
     * # Parameters
     *
     * - `height`: The button height in pixels.
     */
    setHeight(height: number): Button;
    /**
     * Set the macro associated with the button.
     *
     * The `setMacro()` method can be used to associate an existing VBA macro
     * with a button object. See [Working with VBA macros](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/macros/index.html) for
     * more details on macros in `wasm-xlsxwriter`.
     *
     * # Parameters
     *
     * `name` - The macro name. It should be the same as it appears in the
     * Excel macros dialog.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/button_macro_dialog.png">
     *
     * # Examples
     *
     * An example of adding an Excel Form Control button to a worksheet. This
     * example demonstrates setting the button macro.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Button.html#method.set_macro).
     */
    setMacro(name: string): Button;
    /**
     * Set the object movement options for a worksheet button.
     *
     * Set the option to define how a button will behave in Excel if the cells
     * under the button are moved, deleted, or have their size changed. In
     * Excel the options are:
     *
     * 1. Move and size with cells.
     * 2. Move but don't size with cells.
     * 3. Don't move or size with cells.
     *
     * <img src="https://rustxlsxwriter.github.io/images/object_movement.png">
     *
     * These values are defined in the {@link ObjectMovement} enum.
     *
     * The {@link ObjectMovement} enum also provides an additional option to "Move
     * and size with cells - after the button is inserted" to allow buttons to
     * be hidden in rows or columns. In Excel this equates to option 1 above
     * but the internal button position calculations are handled differently.
     *
     * # Parameters
     *
     * - `option`: A button/object positioning behavior defined by the
     *   {@link ObjectMovement} enum.
     */
    setObjectMovement(option: ObjectMovement): Button;
    /**
     * Set the width of the button in pixels.
     *
     * # Parameters
     *
     * - `width`: The button width in pixels.
     */
    setWidth(width: number): Button;
}

/**
 * The `Chart` class is used to create an object to represent an chart that
 * can be inserted into a worksheet.
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_intro.png">
 *
 * The `Chart` class exposes other chart related structs that allow you to
 * configure the chart such as {@link ChartSeries}, {@link ChartAxis} and
 * {@link ChartTitle}.
 *
 * Charts are added to the worksheets using the
 * {@link Worksheet#insertChart} or
 * {@link Worksheet#insertChartWithOffset}
 * methods.
 *
 * See also [Working with Charts](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html) for a general introduction to
 * working with charts in `wasm-xlsxwriter`.
 *
 * Code to generate the above file:
 *
 * ```ts
 * import { Chart, ChartSeries, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * // Add some test data for the charts.
 * worksheet.write(0, 0, 10);
 * worksheet.write(1, 0, 60);
 * worksheet.write(2, 0, 30);
 * worksheet.write(3, 0, 10);
 * worksheet.write(4, 0, 50);
 *
 * // Create a new chart.
 * const chart = new Chart("Column");
 *
 * // Add a data series using Excel formula syntax to describe the range.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 *
 * // Save the file.
 * workbook.saveToBufferSync();
 * ```
 */
export class Chart {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Get the chart area object in order to set its properties.
     *
     * Get a reference to the chart's {@link ChartArea} object in order to set its
     * properties. The `ChartArea` is a representation of the background area
     * object of an Excel chart.
     *
     * # Examples
     *
     * An example of getting a reference to and formatting the chart area of a
     * chart. In Excel the chart area is the background area behind the chart.
     *
     * ```ts
     * chart.chartArea().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFFFB3")));
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_chart_area_format.png">
     */
    chartArea(): ChartArea;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Chart;
    /**
     * Create a combined chart from two different chart types.
     *
     * In Excel is also possible to combine two different chart types, for
     * example a column and line chart to create a Pareto chart. In
     * `wasm-xlsxwriter` you can replicate this by creating a new chart
     * instance as the primary chart and then create a secondary chart of a
     * different type and combine it with the primary chart using the
     * {@link Chart#combine} method.
     *
     * The combined secondary chart can share the same Y axis as the primary
     * chart or it can use a secondary Y2 axis. An example of each is shown
     * below.
     *
     * See [Combined Charts](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html#combined-charts) for additional
     * information on combined charts and also some limitations.
     *
     * # Parameters
     *
     * - `chart`: The {@link Chart} to insert into the cell.
     *
     * # Examples
     *
     * An example of creating a combined Column and Line chart. In this example
     * they share the same primary Y axis.
     *
     * ```ts
     * // Create a new Column chart. This will be the primary chart.
     * const columnChart = new Chart("Column");
     *
     * // Configure the data series for the primary chart.
     * columnChart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$6").setValues("Sheet1!$B$1:$B$6"));
     *
     * // Create a new line chart. This will use this as the secondary chart.
     * const lineChart = new Chart("Line");
     *
     * // Configure the data series for the secondary chart.
     * lineChart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$6").setValues("Sheet1!$C$1:$C$6"));
     *
     * // Combine the charts.
     * columnChart.combine(lineChart);
     *
     * // Add some axis labels. Note, this is done via the primary chart.
     * columnChart.xAxis().setName("X axis");
     * columnChart.yAxis().setName("Y axis");
     *
     * // Add the primary chart to the worksheet.
     * worksheet.insertChartWithOffset(0, 3, columnChart, 5, 5);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_combine1.png">
     *
     * An example of creating a combined Column and Line chart. In this example
     * the Column values are on the primary Y axis and the Line chart values
     * are on the secondary Y2 axis.
     *
     * ```ts
     * const columnChart = new Chart("Column");
     *
     * // Configure the data series for the primary chart.
     * columnChart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$6").setValues("Sheet1!$B$1:$B$6"));
     *
     * // Create a new line chart. This will use this as the secondary chart.
     * const lineChart = new Chart("Line");
     *
     * // Configure the data series for the secondary chart. This series is also
     * // assigned to the secondary Y2 axis.
     * lineChart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$6").setValues("Sheet1!$C$1:$C$6").setSecondaryAxis(true));
     *
     * // Combine the charts.
     * columnChart.combine(lineChart);
     *
     * // Add some axis labels. Note, this is done via the primary chart.
     * columnChart.xAxis().setName("X axis");
     * columnChart.yAxis().setName("Y axis");
     *
     * // The y2 axis properties are set also via the primary chart.
     * columnChart.y2Axis().setName("Y2 axis");
     *
     * // Add the primary chart to the worksheet.
     * worksheet.insertChartWithOffset(0, 3, columnChart, 5, 5);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_combine2.png">
     */
    combine(chart: Chart): Chart;
    /**
     * Get the chart legend object in order to set its properties.
     *
     * Get a reference to the chart's {@link ChartLegend} object in order to set
     * its properties.
     *
     * # Examples
     *
     * An example of getting the chart legend object and setting some of its
     * properties.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$3"));
     *
     * // Turn on the chart legend and place it at the bottom of the chart.
     * chart.legend().setPosition("Bottom");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 3, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_legend.png">
     */
    legend(): ChartLegend;
    /**
     * Create a new Area `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Area)` to
     * create a default Area chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newArea(): Chart;
    /**
     * Create a new Bar `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Bar)` to
     * create a default Bar chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newBar(): Chart;
    /**
     * Create a new Column `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Column)` to
     * create a default Column chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newColumn(): Chart;
    /**
     * Create a new Doughnut `Chart`.
     *
     * This is a syntactic shortcut for {@link Chart.newDoughnut} to
     * create a default Doughnut chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newDoughnut(): Chart;
    /**
     * Create a new Line `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Line)` to
     * create a default Line chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newLine(): Chart;
    /**
     * Create a new Pie `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Pie)` to
     * create a default Pie chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newPie(): Chart;
    /**
     * Create a new Radar `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Radar)` to
     * create a default Radar chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newRadar(): Chart;
    /**
     * Create a new Scatter `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Scatter)` to
     * create a default Scatter chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newScatter(): Chart;
    /**
     * Create a new Stock `Chart`.
     *
     * This is a syntactic shortcut for `Chart::new(ChartType::Stock)` to
     * create a default Stock chart.
     *
     * See {@link Chart | `new Chart()`} for further details.
     */
    static newStock(): Chart;
    /**
     * Create a new `Chart` class.
     *
     * Create a new {@link Chart} object that can be configured and inserted into a
     * worksheet using the
     * {@link Worksheet#insertChart}.
     *
     * Once you have created a chart you will need to add at least one data
     * series via `Chart.addSeries()` and set a value range for that series
     * using {@link ChartSeries#setValues}. See the example below.
     *
     * There are some shortcut versions of `new()` such as {@link Chart.newPie}
     * that are more useful/succinct for charts that don't have subtypes.
     *
     * # Parameters
     *
     * `chart_type` - The chart type defined by {@link ChartType}.
     *
     * # Examples
     *
     * A simple chart example using the `wasm-xlsxwriter` library.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_simple.png">
     */
    constructor(chart_type: ChartType);
    /**
     * Get the chart plot area object in order to set its properties.
     *
     * Get a reference to the chart's {@link ChartPlotArea} object in order to set
     * its properties. The `ChartPlotArea` class is a representation of the
     * plotting area an Excel chart.
     *
     * # Examples
     *
     * An example of getting a reference to and formatting the chart plot area
     * of a chart.
     *
     * ```ts
     * chart.plotArea().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFFFB3")));
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_plot_area_format.png">
     */
    plotArea(): ChartPlotArea;
    /**
     * Add a chart series to a chart.
     *
     * Add a standalone chart series to a chart. The chart series represents
     * the category and value ranges as well as formatting and display options.
     * A chart in Excel must contain at least one data series. A series is
     * represented by a {@link ChartSeries} class.
     *
     * A chart series is usually created via the
     * `Chart.addSeries()` method, see above. However, if
     * required you can create a standalone `ChartSeries` object and add it to
     * a chart via this `chart.push_series()` method.
     *
     * # Parameters
     *
     * `series` - a {@link ChartSeries} instance.
     *
     * # Examples
     *
     * An example of creating a chart series as a standalone object and then
     * adding it to a chart via the `chart.push_series()` method.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Create a chart series and set the range for the values.
     * const series = new ChartSeries();
     * series.setValues("Sheet1!$A$1:$A$3");
     *
     * // Add the data series to the chart.
     * chart.pushSeries(series);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file for both examples:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_simple.png">
     */
    pushSeries(series: ChartSeries): Chart;
    /**
     * Set the alt text for the chart.
     *
     * Set the alt text for the chart to help accessibility. The alt text is
     * used with screen readers to help people with visual disabilities.
     *
     * See the following Microsoft documentation on [Everything you need to
     * know to write effective alt
     * text](https://support.microsoft.com/en-us/office/everything-you-need-to-know-to-write-effective-alt-text-df98f884-ca3d-456c-807b-1a1fa82f5dc2).
     *
     * # Parameters
     *
     * - `alt_text`: The alt text string to add to the chart.
     */
    setAltText(alt_text: string): Chart;
    /**
     * Set a data table for a chart.
     *
     * A chart data table in Excel is an additional table below a chart that
     * shows the plotted data in tabular form.
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_data_table.png">
     *
     * The chart data table has the following default properties which can be
     * set via the {@link ChartDataTable} class.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_data_table_options.png">
     *
     * # Parameters
     *
     * - `table`: A {@link ChartDataTable} reference.
     *
     * # Examples
     *
     * An example of adding a data table to a chart.
     *
     * ```ts
     * const chart = Chart.newColumn();
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$5"));
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$C$1:$C$5"));
     *
     * // Add a default data table to the chart.
     * const table = new ChartDataTable();
     * chart.setDataTable(table);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_data_table.png">
     */
    setDataTable(table: ChartDataTable): Chart;
    /**
     * Mark a chart as decorative.
     *
     * Charts don't always need an alt text description. Some charts may contain
     * little or no useful visual information. Such charts can be marked as
     * "decorative" so that screen readers can inform the users that they don't
     * contain important information.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setDecorative(enable: boolean): Chart;
    /**
     * Set the formatting properties for Line chart down bars.
     *
     * Set the formatting for negative "Down" bars on an "Up-Down" chart
     * element. See the documentation for {@link Chart#setUpBarFormat}.
     * # Parameters
     *
     * - `format`: A {@link ChartFormat} class reference or a sub object that will
     *   convert into a `ChartFormat` instance. See the docs for
     *   `IntoChartFormat` for details.
     */
    setDownBarFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * Set the formatting properties for a chart drop lines.
     *
     * Set the formatting properties for a chart drop lines via a
     * {@link ChartFormat} object or a sub object that implements
     * `IntoChartFormat`. In general you will only need to use a
     * {@link ChartLine} to define the line format properties.
     *
     * # Parameters
     *
     * - `format`: A {@link ChartFormat} class reference or a sub object that will
     *   convert into a `ChartFormat` instance. See the docs for
     *   `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of setting drop lines for a chart, with formatting.
     *
     * ```ts
     * const chart = new Chart("Line");
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 1, 4, 1]));
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 2, 4, 2]));
     *
     * // Set the drop lines.
     * chart.setDropLines(true).setDropLinesFormat(new ChartLine().setColor("#FF0000"));
     *
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_drop_lines_format.png">
     */
    setDropLinesFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * Set drop lines for a chart.
     *
     * Set drop lines for a chart between the maximum value and the associated
     * category value. In Excel these can only be added to Line, Area and Stock
     * charts.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     * # Examples
     *
     * An example of setting drop lines for a chart.
     *
     * ```ts
     * const chart = new Chart("Line");
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 1, 4, 1]));
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 2, 4, 2]));
     *
     * // Set the drop lines.
     * chart.setDropLines(true);
     *
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_drop_lines.png">
     */
    setDropLines(enable: boolean): Chart;
    /**
     * Set the height of the chart.
     *
     * The default height of an Excel chart is 480 pixels. The `setHeight()`
     * method allows you to set it to some other non-zero size. See the example
     * above.
     *
     * # Parameters
     *
     * - `height`: The chart height in pixels.
     */
    setHeight(height: number): Chart;
    /**
     * Set the formatting properties for Line chart High-Low lines.
     *
     * Set the formatting properties for line chart high-low lines via a
     * {@link ChartFormat} object or a sub object that implements
     * `IntoChartFormat`. In general you will only need to use a
     * {@link ChartLine} to define the line format properties.
     *
     * # Parameters
     *
     * - `format`: A {@link ChartFormat} class reference or a sub object that will
     *   convert into a `ChartFormat` instance. See the docs for
     *   `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of setting high-low lines for a chart, with formatting.
     *
     * ```ts
     * const chart = new Chart("Line");
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 1, 4, 1]));
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 2, 4, 2]));
     *
     * // Set the high_low lines.
     * chart.setHighLowLines(true).setHighLowLinesFormat(new ChartLine().setColor("#FF0000"));
     *
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_high_low_lines_format.png">
     */
    setHighLowLinesFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * Set High-Low lines for a Line chart.
     *
     * Set High-Low lines for a Line chart to indicate the high and low values
     * between two or more series. In Excel these can only be added to Line and
     * Stock charts.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * An example of setting high-low lines for a chart.
     *
     * ```ts
     * const chart = new Chart("Line");
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 1, 4, 1]));
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 2, 4, 2]));
     *
     * // Set the high_low lines.
     * chart.setHighLowLines(true);
     *
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_high_low_lines.png">
     */
    setHighLowLines(enable: boolean): Chart;
    /**
     * Set the hole size for a Doughnut chart.
     *
     * Set the center hole size for a Doughnut chart.
     *
     * # Parameters
     *
     * - `hole_size`: The hole size for a Doughnut chart. The range is 0 <=
     *   `hole_size` <= 90 and the default is 50.
     *
     * # Examples
     *
     * An example of formatting the chart hole size for doughnut charts.
     *
     * ```ts
     * const chart = Chart.newDoughnut();
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Set the home size of the chart.
     * chart.setHoleSize(80);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_hole_size.png">
     */
    setHoleSize(hole_size: number): Chart;
    /**
     * Set a user defined name for a chart.
     *
     * By default Excel names charts as "Chart 1", "Chart 2", etc. This name
     * shows up in the formula bar and can be used to find or reference a
     * chart.
     *
     * The {@link Chart#setName} method allows you to give the chart a user
     * defined name.
     *
     * # Parameters
     *
     * - `name`: A user defined name for the chart.
     */
    setName(name: string): Chart;
    /**
     * Set the object movement options for a chart.
     *
     * Set the option to define how an chart will behave in Excel if the cells
     * under the chart are moved, deleted, or have their size changed. In Excel
     * the options are:
     *
     * 1. Move and size with cells. Default for charts.
     * 2. Move but don't size with cells.
     * 3. Don't move or size with cells.
     *
     * <img src="https://rustxlsxwriter.github.io/images/object_movement.png">
     *
     * These values are defined in the {@link ObjectMovement} enum.
     *
     * # Parameters
     *
     * `option` - A {@link ObjectMovement} enum value.
     */
    setObjectMovement(option: ObjectMovement): Chart;
    /**
     * Set the Pie/Doughnut chart rotation.
     *
     * The `setRotation()` method is used to set the rotation of the first
     * segment of a Pie/Doughnut chart. This has the effect of rotating the
     * entire chart.
     *
     * # Parameters
     *
     * - `rotation`: The rotation of the first segment of a Pie/Doughnut chart.
     *   The range is 0 <= rotation <= 360 and the default is 0.
     *
     * # Examples
     *
     * An example of formatting the chart rotation for pie and doughnut charts.
     *
     * ```ts
     * const chart = Chart.newPie();
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Set the rotation of the chart.
     * chart.setRotation(270);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_rotation.png">
     */
    setRotation(rotation: number): Chart;
    /**
     * Set the height scale for the chart.
     *
     * Set the height scale for the chart relative to 1.0 (i.e. 100%). This is
     * a syntactic alternative to {@link Chart#setHeight}.
     *
     * # Parameters
     *
     * - `scale`: The scale ratio.
     */
    setScaleHeight(scale: number): Chart;
    /**
     * Set the width scale for the chart.
     *
     * Set the width scale for the chart relative to 1.0 (i.e. 100%). This is a
     * syntactic alternative to {@link Chart#setWidth}.
     *
     * # Parameters
     *
     * - `scale`: The scale ratio.
     */
    setScaleWidth(scale: number): Chart;
    /**
     * Set the chart style type.
     *
     * The `setStyle()` method is used to set the style of the chart to one of
     * 48 built-in styles.
     *
     * These styles were available in the original Excel 2007 interface. In
     * later versions they have been replaced with "layouts" on the "Chart
     * Design" tab. These layouts are not defined in the file format. They are
     * a collection of modifications to the base chart type. They can be
     * replicated using the Chart APIs but they cannot be defined by the
     * `setStyle()` method.
     *
     * # Parameters
     *
     * - `style`: A integer value in the range 1-48.
     *
     * # Examples
     *
     * An example showing all 48 default chart styles available in Excel 2007
     * using `wasm-xlsxwriter`.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Chart.html#method.set_style).
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_styles.png">
     */
    setStyle(style: number): Chart;
    /**
     * Set the formatting properties for Line chart up bars.
     *
     * Set the formatting properties for Line chart positive "Up" bars via a
     * {@link ChartFormat} object or a sub object that implements
     * `IntoChartFormat`.
     *
     * See {@link ChartFormat} for the format properties that can be set.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of setting up-down bars for a chart, with formatting.
     *
     * ```ts
     * const chart = new Chart("Line");
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 1, 4, 1]));
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 2, 4, 2]));
     *
     * // Set the up-down bars.
     * chart.setUpDownBars(true).setUpBarFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#00B050"))).setDownBarFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FF0000")));
     *
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_up_down_bars_format.png">
     */
    setUpBarFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): Chart;
    /**
     * Set Up-Down bar indicators for a Line chart.
     *
     * Set Up-Down bar indicator to indicate change between two or more series.
     * In Excel these can only be added to Line and Stock charts.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * An example of setting up-down bars for a chart.
     *
     * ```ts
     * const chart = new Chart("Line");
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 1, 4, 1]));
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 2, 4, 2]));
     *
     * // Set the up-down bars.
     * chart.setUpDownBars(true);
     *
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_up_down_bars.png">
     */
    setUpDownBars(enable: boolean): Chart;
    /**
     * Set the width of the chart.
     *
     * The default width of an Excel chart is 480 pixels. The `setWidth()`
     * method allows you to set it to some other non-zero size.
     *
     * # Parameters
     *
     * - `width`: The chart width in pixels.
     *
     * # Examples
     *
     * A simple chart example using the `wasm-xlsxwriter` library.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Hide the legend, for clarity.
     * chart.legend().setHidden();
     *
     * // Resize the chart.
     * chart.setHeight(200).setWidth(240);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_set_width.png">
     */
    setWidth(width: number): Chart;
    /**
     * Set the option for displaying empty cells in a chart.
     *
     * The options are:
     *
     * - `"Gaps"`: Show empty cells in the chart as gaps. The
     *   default.
     * - `"Zero"`: Show empty cells in the chart as zeroes.
     * - `"Connected"`: Show empty cells in the chart
     *   connected by a line to the previous point.
     *
     * # Parameters
     *
     * `option` - A {@link ChartEmptyCells} enum value.
     */
    showEmptyCellsAs(option: ChartEmptyCells): Chart;
    /**
     * Display data on charts from hidden rows or columns.
     */
    showHiddenData(): Chart;
    /**
     * Display #N/A on charts as blank/empty cells.
     */
    showNaAsEmptyCell(): Chart;
    /**
     * Get the chart title object in order to set its properties.
     *
     * Get a reference to the chart's X-Axis {@link ChartTitle} object in order to
     * set its properties.
     *
     * # Examples
     *
     * A chart example demonstrating setting properties of the chart title.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Set the chart title.
     * chart.title().setName("This is the chart title");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_title_set_name.png">
     */
    title(): ChartTitle;
    /**
     * Check a chart instance for configuration errors.
     *
     * Charts are validated using this methods when they are added to a
     * worksheet using the
     * {@link Worksheet#insertChart} or
     * {@link Worksheet#insertChartWithOffset}
     * methods. However, you can also call {@link Chart#validate} directly if you
     * wish to do your own error handling.
     *
     * # Errors
     *
     * - `"ChartError"` - A general error that is raised when a
     *   chart parameter is incorrect or a chart is configured incorrectly.
     * - `"SheetnameCannotBeBlank"` - Worksheet name in chart range
     *   cannot be blank.
     * - `"SheetnameLengthExceeded"` - Worksheet name in chart range
     *   exceeds Excel's limit of 31 characters.
     * - `"SheetnameContainsInvalidCharacter"` - Worksheet name in
     *   chart range cannot contain invalid characters: `[ ] : * ? / \`
     * - `"SheetnameStartsOrEndsWithApostrophe"` - Worksheet name in
     *   chart range cannot start or end with an apostrophe.
     */
    validate(): Chart;
    /**
     * Get the chart X2-Axis object in order to set its properties.
     *
     * Get a reference to the chart's X2-Axis {@link ChartAxis} object in order to
     * set its properties.
     *
     * See the {@link Chart#xAxis} method above.
     */
    x2Axis(): ChartAxis;
    /**
     * Get the chart X-Axis object in order to set its properties.
     *
     * Get a reference to the chart's X-Axis {@link ChartAxis} object in order to
     * set its properties.
     *
     * # Examples
     *
     * A chart example demonstrating setting properties of the axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Set the chart axis titles.
     * chart.xAxis().setName("Test number");
     * chart.yAxis().setName("Sample length (mm)");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_name.png">
     */
    xAxis(): ChartAxis;
    /**
     * Get the chart Y2-Axis object in order to set its properties.
     *
     * Get a reference to the chart's Y2-Axis {@link ChartAxis} object in order to
     * set its properties.
     *
     * See the {@link Chart#xAxis} method above.
     */
    y2Axis(): ChartAxis;
    /**
     * Get the chart Y-Axis object in order to set its properties.
     *
     * Get a reference to the chart's Y-Axis {@link ChartAxis} object in order to
     * set its properties.
     *
     * See the {@link Chart#xAxis} method above.
     */
    yAxis(): ChartAxis;
}

/**
 * The `ChartArea` class is a representation of the background area object of
 * an Excel chart.
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_area_dialog.png">
 *
 * The `ChartArea` class can be used to configure properties of the chart area
 * such as the formatting and is usually obtained via the
 * {@link Chart#chartArea} method.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of formatting the chart area of a chart.
 *
 * ```ts
 * chart.chartArea().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFFFB3")));
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_set_chart_area_format.png">
 */
export class ChartArea {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Set the formatting properties for the chart area.
     *
     * Set the formatting properties for a chart area via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`. In Excel the
     * chart area is the background area behind the chart.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of formatting the chart "area" of a chart. In Excel the chart
     * area is the background area behind the chart.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * chart.chartArea().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFFFB3")));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_chart_area_format.png">
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartArea;
}

/**
 * The `ChartAxis` class represents a chart axis.
 *
 * Used in conjunction with the {@link Chart#xAxis} and {@link Chart#yAxis}.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * A chart example demonstrating setting properties of the axes.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series using Excel formula syntax to describe the range.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
 *
 * // Set the chart axis titles.
 * chart.xAxis().setName("Test number");
 * chart.yAxis().setName("Sample length (mm)");
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_name.png">
 */
export class ChartAxis {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Set the category axis as an automatic axis - generally the default.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setAutomaticAxis(enable: boolean): ChartAxis;
    /**
     * Set the crossing point for the opposite axis.
     *
     * By default Excel sets chart axes to cross at 0. If required you can use
     * {@link ChartAxis#setCrossing} and {@link ChartAxisCrossing} to define
     * another point where the opposite axis will cross the current axis.
     *
     * The {@link ChartAxisCrossing} enum defines values like `max` and `min` but
     * also allows you to define a category value for X-axes (except for
     * Scatter and Date axes) and an actual value for Y-axes and Scatter and
     * Date axes.
     *
     * # Parameters
     *
     * - `crossing`: A {@link ChartAxisCrossing} enum value.
     *
     * # Examples
     *
     * A chart example demonstrating setting the point where the axes will
     * cross.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$5").setValues("Sheet1!$B$1:$B$5"));
     *
     * // Set the X-axis crossing at a category index.
     * chart.xAxis().setCrossing({ CategoryNumber: 3 });
     *
     * // Set the Y-axis crossing at a value.
     * chart.yAxis().setCrossing({ AxisValue: 20.0 });
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_crossing1.png">
     *
     * For reference here is the default chart without default crossings:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_crossing2.png">
     */
    setCrossing(crossing: ChartAxisCrossing): ChartAxis;
    /**
     * Set the category axis as a date axis.
     *
     * In general the "Category" axis (usually the X-axis) in Excel charts is
     * made up of evenly spaced categories. This type of axis doesn't support
     * features such as maximum and minimum even if the categories are numbers.
     * The two exceptions to this are the "Value" axes used in Scatter charts
     * and "Date" axes. Date axes are a combination of "Category" and "Value"
     * axes and they support features of both types of axes.
     *
     * In order to have a date axes in your chart you need to have a range of
     * Date/Time values in a worksheet that the
     * {@link ChartSeries#setCategories} refer to. You can then use the
     * `setDateAxis()` method turns on the "date axis" property for a chart
     * axis.
     *
     * See [Chart Value and Category Axes] for an explanation of the
     * difference between Value and Category axes in Excel.
     *
     * [Chart Value and Category Axes]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html#chart-value-and-category-axes
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * A chart example demonstrating setting a date axis for a chart.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 4, 0]).setValues(["Sheet1", 0, 1, 4, 1]));
     *
     * // Set the axis as a date axis.
     * chart.xAxis().setDateAxis(true);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 3, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_date_axis.png">
     */
    setDateAxis(enable: boolean): ChartAxis;
    /**
     * Set the display unit type such as Thousands, Millions, or other units.
     *
     * If the Value axis in your chart has very large numbers you can set the
     * unit type to one of the following Excel values:
     *
     * - Hundreds
     * - Thousands
     * - Ten Thousands
     * - Hundred Thousands
     * - Millions
     * - Ten Millions
     * - Hundred Millions
     * - Billions
     * - Trillions
     *
     * # Parameters
     *
     * - `unit`: A {@link ChartAxisDateUnitType} enum value.
     *
     * # Examples
     *
     * A chart example demonstrating setting the units of the Value/Y-axis.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Set the units for the axis.
     * chart.yAxis().setDisplayUnitType("Millions");
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_display_unit_type.png">
     */
    setDisplayUnitType(unit_type: ChartAxisDisplayUnitType): ChartAxis;
    /**
     * Make the display units visible (if they have been set).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off.
     */
    setDisplayUnitsVisible(enable: boolean): ChartAxis;
    /**
     * Set the font properties of a chart axis.
     *
     * Set the font properties of a chart axis using a {@link ChartFont} reference.
     * Example font properties that can be set are:
     *
     * - {@link ChartFont#setBold}
     * - {@link ChartFont#setItalic}
     * - {@link ChartFont#setName}
     * - {@link ChartFont#setSize}
     * - {@link ChartFont#setRotation}
     *
     * See {@link ChartFont} for full details.
     *
     * The font property for an axis represents the font for the category or
     * value names or numbers. To set the font for the axis name/title use the
     * {@link ChartAxis#setNameFont} method.
     *
     * # Parameters
     *
     * `font`: A {@link ChartFont} class reference to represent the font
     * properties.
     *
     * # Examples
     *
     * An example of setting the font for a chart axis.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font for an axis.
     * chart.xAxis().setFont(new ChartFont().setBold().setItalic().setName("Consolas").setColor("#FF0000"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_font.png">
     */
    setFont(font: ChartFont): ChartAxis;
    /**
     * Set the formatting properties for a chart axis.
     *
     * Set the formatting properties for a chart axis via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartAxis;
    /**
     * Hide the chart axis.
     *
     * Hide the number or label section of the chart axis.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off.
     *
     * # Examples
     *
     * A chart example demonstrating hiding the chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Hide both axes.
     * chart.xAxis().setHidden(true);
     * chart.yAxis().setHidden(true);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_hidden.png">
     */
    setHidden(enable: boolean): ChartAxis;
    /**
     * Set the alignment of the axis labels relative to the tick mark.
     *
     * # Parameters
     *
     * - `unit`: A {@link ChartAxisDateUnitType} enum value.
     */
    setLabelAlignment(alignment: ChartAxisLabelAlignment): ChartAxis;
    /**
     * Set the interval of the axis labels.
     *
     * Set the interval of the axis labels for Category axes. This value is 1
     * by default, i.e., there is one label shown per category. If needed it
     * can be set to another value.
     *
     * Note, this property is only applicable to Category axes, see [Chart
     * Value and Category Axes] for an explanation of the difference between
     * Value and Category axes in Excel.
     *
     * # Parameters
     *
     * - `interval`: The interval for the category labels. The default is 1.
     *
     * # Examples
     *
     * A chart example demonstrating setting the label interval for an axis.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Set the interval for the axis labels.
     * chart.xAxis().setLabelInterval(2);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_label_interval.png">
     */
    setLabelInterval(interval: number): ChartAxis;
    /**
     * Set the manual position of the chart axis label.
     *
     * This method is used to simulate manual positioning of a chart axis
     * label. See {@link ChartLayout} for more details.
     *
     * # Parameters
     *
     * - `layout`: A {@link ChartLayout} class reference.
     */
    setLabelLayout(layout: ChartLayout): ChartAxis;
    /**
     * Set the label position for the axis.
     *
     * The label position defines where the values/categories for the axis are
     * displayed. The position is controlled via {@link ChartAxisLabelPosition} enum.
     *
     * # Parameters
     *
     * - `position`: A {@link ChartAxisLabelPosition} enum value.
     *
     * # Examples
     *
     * A chart example demonstrating setting the label position for an axis.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Set the axis label position to the bottom of the chart.
     * chart.xAxis().setLabelPosition("Low");
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_label_position.png">
     */
    setLabelPosition(position: ChartAxisLabelPosition): ChartAxis;
    /**
     * Set the log base of the axis range.
     *
     * This property is only applicable to value axes, see [Chart Value and
     * Category Axes] for an explanation of the difference between Value and
     * Category axes in Excel.
     *
     * [Chart Value and Category Axes]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html#chart-value-and-category-axes
     *
     * # Parameters
     *
     * - `base`: The logarithm base. Should be >= 2.
     *
     * # Examples
     *
     * A chart example demonstrating setting the logarithm base for chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Change the default logarithm base for the Y-axis.
     * chart.yAxis().setLogBase(10);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_log_base.png">
     */
    setLogBase(base: number): ChartAxis;
    /**
     * Set the line formatting for a chart axis major gridlines.
     *
     * See the {@link ChartLine} class for details on the line properties that can
     * be set.
     *
     * # Parameters
     *
     * - `line`: A {@link ChartLine} class reference.
     *
     * # Examples
     *
     * A chart example demonstrating formatting the major gridlines for chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Format the major gridlines.
     * chart.yAxis().setMajorGridlinesLine(new ChartLine().setColor("#FF0000"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_major_gridlines_line.png">
     */
    setMajorGridlinesLine(line: ChartLine): ChartAxis;
    /**
     * Turn on/off major gridlines for a chart axis.
     *
     * Major gridlines are on by default for Y/Value axes but off for
     * X/Category axes.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default for X axes.
     *
     * # Examples
     *
     * A chart example demonstrating turning off the major gridlines for chart
     * axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Turn off the major gridlines, they are on by default.
     * chart.yAxis().setMajorGridlines(false);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_major_gridlines.png">
     */
    setMajorGridlines(enable: boolean): ChartAxis;
    /**
     * Set the type of major tick for the axis.
     *
     * Excel supports 4 types of tick position:
     *
     * - None
     * - Inside only
     * - Outside only
     * - Cross - inside and outside
     *
     * # Parameters
     *
     * - `tick_type`: a {@link ChartAxisTickType} enum value.
     *
     * # Examples
     *
     * A chart example demonstrating setting the tick types for chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Set the tick types for chart axes.
     * chart.xAxis().setMajorTickType("None");
     * chart.yAxis().setMajorTickType("Outside").setMinorTickType("Cross");
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_major_tick_type.png">
     */
    setMajorTickType(tick_type: ChartAxisTickType): ChartAxis;
    /**
     * Set the major unit type as days, months or years.
     *
     * # Parameters
     *
     * - `unit`: A {@link ChartAxisDateUnitType} enum value.
     */
    setMajorUnitDateType(unit_type: ChartAxisDateUnitType): ChartAxis;
    /**
     * Set the increment of the major units in the axis range.
     *
     * Note, Excel only supports major/minor units for "Value" axes. In general
     * you cannot set major/minor units for a X/Category axis even if the
     * category values are numbers. See [Chart Value and Category Axes] for an
     * explanation of the difference between Value and Category axes in Excel.
     *
     * [Chart Value and Category Axes]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html#chart-value-and-category-axes
     *
     * # Parameters
     *
     * `value` - The major unit for the axes.
     *
     * # Examples
     *
     * A chart example demonstrating setting the units for chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Turn on the minor gridlines.
     * chart.yAxis().setMinorGridlines(true);
     *
     * // Set the value axes major and minor units.
     * chart.yAxis().setMajorUnit(20);
     * chart.yAxis().setMinorUnit(5);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_major_unit.png">
     */
    setMajorUnit(value: number): ChartAxis;
    /**
     * Set the maximum date value for a date axis.
     *
     * Set the maximum date/time bound to be displayed for a date axis. This is
     * just a syntactic helper around {@link ChartAxis#setMax} to allow dates
     * that support the `IntoExcelDateTime` trait to be passed to the API.
     *
     * # Parameters
     *
     * `datetime` - A date/time instance that implements `IntoExcelDateTime`.
     *
     * # Examples
     *
     * A chart example demonstrating setting the maximum and minimum values for a
     * date axis.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 0, 6, 0]).setValues(["Sheet1", 0, 1, 6, 1]));
     *
     * // Set the axis as a date axis.
     * chart.xAxis().setDateAxis(true);
     *
     * // Set the min and max date values for the chart.
     * const minDate = ExcelDateTime.parseFromStr("2024-01-02");
     * const maxDate = ExcelDateTime.parseFromStr("2024-01-06");
     *
     * chart.xAxis().setMinDate(minDate);
     * chart.xAxis().setMaxDate(maxDate);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 3, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_max_date.png">
     */
    setMaxDate(datetime: Date | ExcelDateTime): ChartAxis;
    /**
     * Set the maximum value for an axis.
     *
     * Set the maximum bound to be displayed for an axis.
     *
     * Maximum and minimum chart axis values can only be set for chart "Value"
     * axes and "Category Date" axes in Excel. You cannot set a maximum or
     * minimum value for "Category" axes even if the category values are
     * numbers. See [Chart Value and Category Axes] for an explanation of the
     * difference between Value and Category axes in Excel.
     *
     * See also {@link ChartAxis#setMaxDate} below.
     *
     * [Chart Value and Category Axes]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html#chart-value-and-category-axes
     *
     * # Parameters
     *
     * `max` - The maximum bound for the axes.
     *
     * # Examples
     *
     * A chart example demonstrating setting the axes bounds for chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Set the value axes bounds.
     * chart.yAxis().setMin(-60);
     * chart.yAxis().setMax(60);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_max.png">
     */
    setMax(max: number): ChartAxis;
    /**
     * Set the minimum date value for a date axis.
     *
     * Set the minimum date/time bound to be displayed for a date axis. This is
     * just a syntactic helper around {@link ChartAxis#setMin} to allow dates
     * that support the `IntoExcelDateTime` trait to be passed to the API.
     *
     * # Parameters
     *
     * `datetime` - A date/time instance that implements `IntoExcelDateTime`.
     */
    setMinDate(datetime: Date | ExcelDateTime): ChartAxis;
    /**
     * Set the minimum value for an axis.
     *
     * Set the minimum bound to be displayed for an axis.
     *
     * See {@link ChartAxis#setMax} above for a full explanation and example.
     *
     * # Parameters
     *
     * `min` - The minimum bound for the axes.
     */
    setMin(min: number): ChartAxis;
    /**
     * Set the line formatting for a chart axis minor gridlines.
     *
     * See the {@link ChartLine} class for details on the line properties that can
     * be set.
     *
     * # Parameters
     *
     * - `line`: A {@link ChartLine} class reference.
     *
     * # Examples
     *
     * A chart example demonstrating formatting the minor gridlines for chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Format the minor gridlines.
     * chart.yAxis().setMinorGridlinesLine(new ChartLine().setColor("#FF0000"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_minor_gridlines_line.png">
     */
    setMinorGridlinesLine(line: ChartLine): ChartAxis;
    /**
     * Turn on/off minor gridlines for a chart axis.
     *
     * Minor gridlines are off by default.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * A chart example demonstrating turning on the minor gridlines for chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Turn on the minor gridlines. The Y-axis major gridlines are on by
     * // default.
     * chart.yAxis().setMinorGridlines(true);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_minor_gridlines.png">
     */
    setMinorGridlines(enable: boolean): ChartAxis;
    /**
     * Set the type of minor tick for the axis.
     *
     * See {@link ChartAxis#setMajorTickType} above for an explanation and
     * example.
     *
     * # Parameters
     *
     * - `tick_type`: a {@link ChartAxisTickType} enum value.
     */
    setMinorTickType(tick_type: ChartAxisTickType): ChartAxis;
    /**
     * Set the minor unit type as days, months or years.
     *
     * # Parameters
     *
     * - `unit`: A {@link ChartAxisDateUnitType} enum value.
     */
    setMinorUnitDateType(unit_type: ChartAxisDateUnitType): ChartAxis;
    /**
     * Set the increment of the minor units in the axis range.
     *
     * See {@link ChartAxis#setMajorUnit} above for a full explanation and
     * example.
     *
     * # Parameters
     *
     * `value` - The major unit for the axes.
     */
    setMinorUnit(value: number): ChartAxis;
    /**
     * Set the font properties of a chart axis title.
     *
     * Set the font properties of a chart axis name/title using a {@link ChartFont}
     * reference. Example font properties that can be set are:
     *
     * - {@link ChartFont#setBold}
     * - {@link ChartFont#setItalic}
     * - {@link ChartFont#setName}
     * - {@link ChartFont#setSize}
     * - {@link ChartFont#setRotation}
     *
     * See {@link ChartFont} for full details.
     *
     * The name font property for an axis represents the font for the axis
     * title. To set the font for the category or value numbers use the
     * {@link ChartAxis#setFont} method.
     *
     * # Parameters
     *
     * `font`: A {@link ChartFont} class reference to represent the font
     * properties.
     *
     * # Examples
     *
     * An example of setting the font for a chart axis title.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font.
     * chart.xAxis().setName("X-Axis").setNameFont(new ChartFont().setBold().setColor("#FF0000"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_name_font.png">
     */
    setNameFont(font: ChartFont): ChartAxis;
    /**
     * Set the formatting properties for a chart axis title.
     *
     * Set the formatting properties for a chart axis name/title via a
     * {@link ChartFormat} object or a sub object that implements
     * `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     *
     * # Examples
     *
     * A chart example demonstrating setting the formatting of the title of chart
     * axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Set the chart axis titles.
     * chart.xAxis().setName("Formatted axis title").setNameFormat(new ChartFormat().setBorder(new ChartLine().setColor("#FF0000")).setSolidFill(new ChartSolidFill().setColor("#FFFF00")));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_name_format.png">
     */
    setNameFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartAxis;
    /**
     * Add a title for a chart axis.
     *
     * Set the name (title) for the chart axis.
     *
     * The name can be a simple string, a formula such as `Sheet1!$A$1` or a
     * tuple with a sheet name, row and column such as `('Sheet1', 0, 0)`.
     *
     * # Parameters
     *
     * - `range`: The range property which can be one of the following generic
     *   types:
     *    - A simple string title.
     *    - A string with an Excel like range formula such as `"Sheet1!$A$1"`.
     *    - A tuple that can be used to create the range programmatically using
     *      a sheet name and zero indexed row and column values like:
     *      `("Sheet1", 0, 0)` (this gives the same range as the previous
     *      string value).
     *
     * # Examples
     *
     * A chart example demonstrating setting the title of chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Set the chart axis titles.
     * chart.xAxis().setName("Test number");
     * chart.yAxis().setName("Sample length (mm)");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_name.png">
     */
    setName(name: ChartRangeLike): ChartAxis;
    /**
     * Set the number format for a chart axis.
     *
     * Excel plots/displays data in charts with the same number formatting that
     * it has in the worksheet. The `setNumFormat()` method allows you to
     * override this and controls whether a number is displayed as an integer,
     * a floating point number, a date, a currency value or some other user
     * defined format.
     *
     * See also [Number Format Categories] and [Number Formats in different
     * locales] in the documentation for {@link Format}.
     *
     * [Number Format Categories]: https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Format.html#number-format-categories
     * [Number Formats in different locales]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Format.html#number-formats-in-different-locales
     *
     * # Parameters
     *
     * - `num_format`: The number format property.
     *
     * # Examples
     *
     * A chart example demonstrating setting the number format a chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the chart axis number format.
     * chart.yAxis().setNumFormat("0.00%");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_num_format.png">
     */
    setNumFormat(num_format: string): ChartAxis;
    /**
     * Set the axis position on or between the tick marks.
     *
     * In Excel there are two "Axis position" options for Category axes: "On
     * tick marks" and "Between tick marks". This property has different
     * default value for different chart types and isn't available for some
     * chart types like Scatter. The `setPositionBetweenTicks()` method can
     * be used to change the default value.
     *
     * Note, this property is only applicable to Category axes, see [Chart
     * Value and Category Axes] for an explanation of the difference between
     * Value and Category axes in Excel.
     *
     * [Chart Value and Category Axes]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html#chart-value-and-category-axes
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. Its default value depends on the
     *   chart type.
     *
     * # Examples
     *
     * A chart example demonstrating setting the axes data position relative to
     * the tick marks. Notice that by setting the data columns "on" the tick
     * the first and last columns are cut off by the plot area.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Set the axes data position relative to the tick marks.
     * chart.xAxis().setPositionBetweenTicks(false);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_position_between_ticks.png">
     */
    setPositionBetweenTicks(enable: boolean): ChartAxis;
    /**
     * Reverse the direction of the axis categories or values.
     *
     * Reverse the direction that the axis data is plotted in from left to
     * right or top to bottom.
     *
     * # Examples
     *
     * A chart example demonstrating reversing the plotting direction of the
     * chart axes.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Reverse the axis.
     * chart.xAxis().setReverse();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_axis_set_reverse.png">
     */
    setReverse(): ChartAxis;
    /**
     * Set the category axis as a text axis.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setTextAxis(enable: boolean): ChartAxis;
    /**
     * Set the interval of the axis ticks.
     *
     * Set the interval of the axis ticks for Category axes. This value is 1
     * by default, i.e., there is one tick shown per category. If needed it
     * can be set to another value.
     *
     * Note, this property is only applicable to Category axes, see [Chart
     * Value and Category Axes] for an explanation of the difference between
     * Value and Category axes in Excel.
     *
     * # Parameters
     *
     * - `interval`: The interval for the category ticks. The default is 1.
     *
     * # Examples
     *
     * A chart example demonstrating setting the tick interval for an axis.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
     *
     * // Set the interval for the axis ticks.
     * chart.xAxis().setTickInterval(2);
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_axis_set_tick_interval.png">
     */
    setTickInterval(interval: number): ChartAxis;
}

/**
 * The `ChartDataLabel` class represents a chart data label.
 *
 * The {@link ChartDataLabel} class represents the properties of the data labels
 * for a chart series. In Excel a data label can be added to a chart series to
 * indicate the values of the plotted data points. It can also be used to
 * indicate other properties such as the category or, for Pie charts, the
 * percentage.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_data_labels_dialog.png">
 *
 * # Examples
 *
 * An example of adding data labels to a chart series.
 *
 * ```ts
 * import { Chart, ChartDataLabel, ChartSeries, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * // Add some data for the chart.
 * worksheet.write(0, 0, 10);
 * worksheet.write(1, 0, 40);
 * worksheet.write(2, 0, 50);
 * worksheet.write(3, 0, 20);
 * worksheet.write(4, 0, 10);
 * worksheet.write(5, 0, 50);
 *
 * // Create a new chart.
 * const chart = new Chart("Column");
 *
 * // Add a data series.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue()));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 *
 * // Save the file.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_data_labels.png">
 */
export class ChartDataLabel {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartDataLabel;
    /**
     * Create a new `ChartDataLabel` object to represent a Chart data label.
     */
    constructor();
    /**
     * Set the font properties of a chart data label.
     *
     * Set the font properties of a chart data labels using a {@link ChartFont}
     * reference. Example font properties that can be set are:
     *
     * - {@link ChartFont#setBold}
     * - {@link ChartFont#setItalic}
     * - {@link ChartFont#setName}
     * - {@link ChartFont#setSize}
     * - {@link ChartFont#setRotation}
     *
     * See {@link ChartFont} for full details. ///
     * # Parameters
     *
     * `font`: A {@link ChartFont} class reference to represent the font
     * properties.
     *
     * # Examples
     *
     * An example of adding data labels to a chart series with font formatting.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue().setFont(new ChartFont().setBold().setColor("#FF0000"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_data_labels_set_font.png">
     */
    setFont(font: ChartFont): ChartDataLabel;
    /**
     * Set the formatting properties for a chart data label.
     *
     * Set the formatting properties for a chart data label via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     * - `set_no_border`: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of adding data labels to a chart series with formatting.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue().setFormat(new ChartFormat().setBorder(new ChartLine().setColor("#FF0000")).setSolidFill(new ChartSolidFill().setColor("#FFFF00")))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_data_labels_set_format.png">
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartDataLabel;
    /**
     * Set a custom data label as hidden.
     *
     * This method hides a custom data label used with the
     * {@link ChartSeries#setCustomDataLabels} method. It is ignored if used
     * with a series {@link ChartDataLabel}.
     *
     * # Examples
     *
     * An example of adding custom data labels to a chart series.
     *
     * This example shows how to add default/non-custom data labels along with
     * custom data labels. This is done in two ways: with an explicit
     * `default()` data label and with an implicit default for points that
     * aren't covered at the end of the list.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel(), new ChartDataLabel(), new ChartDataLabel().setValue("Alice").toCustom(), new ChartDataLabel().setValue("Bob").toCustom()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels3.png">
     */
    setHidden(): ChartDataLabel;
    /**
     * Set the number format for a chart data label.
     *
     * Excel plots/displays data in charts with the same number formatting that
     * it has in the worksheet. The `setNumFormat()` method allows you to
     * override this and controls whether a number is displayed as an integer,
     * a floating point number, a date, a currency value or some other user
     * defined format.
     *
     * See also [Number Format Categories] and [Number Formats in different
     * locales] in the documentation for {@link Format}.
     *
     * [Number Format Categories]: https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Format.html#number-format-categories
     * [Number Formats in different locales]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Format.html#number-formats-in-different-locales
     *
     * # Parameters
     *
     * - `num_format`: The number format property.
     *
     * # Examples
     *
     * An example of adding data labels to a chart series with number formatting.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue().setNumFormat("0.00%")));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_data_labels_set_num_format.png">
     */
    setNumFormat(num_format: string): ChartDataLabel;
    /**
     * Set the default position of the data label.
     *
     * In Excel the available data label positions vary for different chart
     * types. The available, and default, positions are shown below with their
     * {@link ChartDataLabel} value:
     *
     * | Position     | Line, Scatter | Bar, Column   | Pie, Doughnut | Area, Radar   |
     * | :----------- | :------------ | :------------ | :------------ | :------------ |
     * | `Center`     | Yes           | Yes           | Yes           | Yes (default) |
     * | `Right`      | Yes (default) |               |               |               |
     * | `Left`       | Yes           |               |               |               |
     * | `Above`      | Yes           |               |               |               |
     * | `Below`      | Yes           |               |               |               |
     * | `InsideBase` |               | Yes           |               |               |
     * | `InsideEnd`  |               | Yes           | Yes           |               |
     * | `OutsideEnd` |               | Yes (default) | Yes           |               |
     * | `BestFit`    |               |               | Yes (default) |               |
     *
     * # Parameters
     *
     * `position`: The label position as defined by the {@link ChartDataLabel} values.
     *
     * # Examples
     *
     * An example of adding data labels to a chart series and changing their
     * default position.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue().setPosition("InsideEnd")));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_data_labels_set_position.png">
     */
    setPosition(position: ChartDataLabelPosition): ChartDataLabel;
    /**
     * Set the separator for the displayed values of the data label.
     *
     * The allowable separators are `','` (comma), `';'` (semicolon), `'.'`
     * (full stop), `'\n'` (new line) and `' '` (space).
     *
     * # Parameters
     *
     * `separator` - The label separator character.
     */
    setSeparator(separator: string): ChartDataLabel;
    /**
     * Set the value for a custom data label.
     *
     * This method sets the value of a custom data label used with the
     * {@link ChartSeries#setCustomDataLabels} method. It is ignored if used
     * with a series {@link ChartDataLabel}.
     *
     * # Parameters
     *
     * - `value`: A `IntoChartRange` property which can be one of the
     *   following generic types:
     *    - A simple string title.
     *    - A string with an Excel like range formula such as `"Sheet1!$A$1"`.
     *    - A tuple that can be used to create the range programmatically using
     *      a sheet name and zero indexed row and column values like:
     *      `("Sheet1", 0, 0)` (this gives the same range as the previous
     *      string value).
     *
     * # Examples
     *
     * An example of adding custom data labels to a chart series. This is
     * useful when you want to label the points of a data series with
     * information that isn't contained in the value or category names.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel().setValue("Alice").toCustom(), new ChartDataLabel().setValue("Bob").toCustom(), new ChartDataLabel().setValue("Carol").toCustom(), new ChartDataLabel().setValue("Dave").toCustom(), new ChartDataLabel().setValue("Eve").toCustom(), new ChartDataLabel().setValue("Frank").toCustom()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels1.png">
     *
     * This example shows how to get the data from cells. In Excel this is a
     * single command called "Value from Cells" but in `wasm-xlsxwriter` it
     * needs to be broken down into a cell reference for each data label.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel().setValue("=Sheet1!$B$1").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$2").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$3").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$4").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$5").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$6").toCustom()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels2.png">
     */
    setValue(value: ChartRangeLike): ChartDataLabel;
    /**
     * Display the point category name on the data label.
     *
     * This method turns on the option to display the category name of the data
     * point.
     *
     * # Examples
     *
     * An example of adding data labels to a chart series with value and category
     * details.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue().showCategoryName()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_data_labels_show_category_name.png">
     */
    showCategoryName(): ChartDataLabel;
    /**
     * Display leader lines from/to the data label.
     *
     * **Note**: Even when leader lines are turned on they are not
     * automatically visible in a chart. In Excel a leader line only appears if
     * the data label is moved manually or if the data labels are very close
     * and need to be adjusted automatically.
     */
    showLeaderLines(): ChartDataLabel;
    /**
     * Show the legend key/symbol on the data label.
     */
    showLegendKey(): ChartDataLabel;
    /**
     * Display the chart value as a percentage.
     *
     * This method is used to turn on the display of data labels as a
     * percentage for a series. It is mainly used for pie charts.
     *
     * # Examples
     *
     * An example of setting the percentage for the data labels of a chart
     * series. Usually this only applies to a Pie or Doughnut chart.
     *
     * ```ts
     * const chart = Chart.newPie();
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3").setDataLabel(new ChartDataLabel().showPercentage()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_data_labels_show_percentage.png">
     */
    showPercentage(): ChartDataLabel;
    /**
     * Display the series name on the data label.
     */
    showSeriesName(): ChartDataLabel;
    /**
     * Display the point value on the data label.
     *
     * This method turns on the option to display the value of the data point.
     *
     * If no other display options is set, such as `showCategory()`, then this
     * value will default to on, like in Excel.
     *
     * # Examples
     *
     * An example of adding data labels to a chart series.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_data_labels.png">
     */
    showValue(): ChartDataLabel;
    /**
     * Display the point X value on the data label.
     *
     * This is the same as {@link ChartDataLabel#showCategoryName} except it
     * is named differently in Excel for Scatter charts. The methods are
     * equivalent and either one can be used for any chart type.
     */
    showXValue(): ChartDataLabel;
    /**
     * Display the point Y value on the data label.
     *
     * This is the same as {@link ChartDataLabel#showValue} except it is named
     * differently in Excel for Scatter charts. The methods are equivalent and
     * either one can be used for any chart type.
     */
    showYValue(): ChartDataLabel;
    /**
     * Turn a data label reference into a custom data label.
     *
     * Converts a `&ChartDataLabel` reference into a {@link ChartDataLabel} so that
     * it can be used as a custom data label with the
     * {@link ChartSeries#setCustomDataLabels} method.
     *
     * This is a syntactic shortcut for a simple `clone()`.
     */
    toCustom(): ChartDataLabel;
}

/**
 * The `ChartDataTable` class represents an optional data table displayed
 * below the chart.
 *
 * A chart data table in Excel is an additional table below a chart that shows
 * the plotted data in tabular form.
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_data_table.png">
 *
 * The chart data table has the following default properties which can be set
 * with the methods outlined below.
 *
 * The `ChartDataTable` class is used in conjunction with the
 * {@link Chart#setDataTable} method.
 *
 *  <img src="https://rustxlsxwriter.github.io/images/chart_data_table_options.png">
 *
 * # Examples
 *
 * An example of adding a data table to a chart.
 *
 * ```ts
 * const chart = Chart.newColumn();
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5"));
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$5"));
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$C$1:$C$5"));
 *
 * // Add a default data table to the chart.
 * const table = new ChartDataTable();
 * chart.setDataTable(table);
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 4, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_set_data_table.png">
 */
export class ChartDataTable {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartDataTable;
    /**
     * Create a new `ChartDataTable` object to represent a Chart Data Table.
     */
    constructor();
    /**
     * Set the font properties of a chart data table.
     *
     * Set the font properties of a chart data table using a {@link ChartFont}
     * reference. Example font properties that can be set are:
     *
     * - {@link ChartFont#setBold}
     * - {@link ChartFont#setItalic}
     * - {@link ChartFont#setColor}
     * - {@link ChartFont#setName}
     * - {@link ChartFont#setSize}
     * - {@link ChartFont#setRotation}
     * - {@link ChartFont#setUnderline}
     * - {@link ChartFont#setStrikethrough}
     * - {@link ChartFont#setRightToLeft}
     *
     * See {@link ChartFont} for full details.
     *
     * # Parameters
     *
     * `font`: A {@link ChartFont} class reference to represent the font
     * properties.
     */
    setFont(font: ChartFont): ChartDataTable;
    /**
     * Set the formatting properties for a chart data table.
     *
     * Set the formatting properties for a chart data table via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartDataTable;
    /**
     * Turn on/off the horizontal border lines for a chart data table.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    showHorizontalBorders(enable: boolean): ChartDataTable;
    /**
     * Turn on/off the legend keys for a chart data table.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showLegendKeys(enable: boolean): ChartDataTable;
    /**
     * Turn on/off the outline border lines for a chart data table.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    showOutlineBorders(enable: boolean): ChartDataTable;
    /**
     * Turn on/off the vertical border lines for a chart data table.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    showVerticalBorders(enable: boolean): ChartDataTable;
}

/**
 * The `ChartErrorBars` class represents the error bars for a chart series.
 *
 * Error bars on Excel charts allow you to show margins of error for a series
 * based on measures such as Standard Deviation, Standard Error, Fixed values,
 * Percentages or even custom defined ranges.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_error_bars_options.png">
 *
 * The `ChartErrorBars` class can be added to a series via the
 * {@link ChartSeries#setYErrorBars} and {@link ChartSeries#setXErrorBars}
 * methods.
 *
 * # Examples
 *
 * An example of adding error bars to a chart data series.
 *
 * ```ts
 * const chart = new Chart("Line");
 *
 * // Add a data series with error bars.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setYErrorBars(new ChartErrorBars().setType("StandardError").setFormat(new ChartLine().setColor("#FF0000"))));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_error_bars_intro.png">
 */
export class ChartErrorBars {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartErrorBars;
    /**
     * Create a new `ChartErrorBars` object to represent Chart series error bars.
     */
    constructor();
    /**
     * Set the direction of a Chart series error bars.
     *
     * The {@link ChartErrorBarsDirection} enum defines the error bar direction for a
     * chart series.
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_error_bars_directions.png">
     *
     * # Parameters
     *
     * - `direction`: A {@link ChartErrorBarsDirection} enum reference.
     */
    setDirection(direction: ChartErrorBarsDirection): ChartErrorBars;
    /**
     * Set the end cap on/off for a Chart series error bars.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    setEndCap(enable: boolean): ChartErrorBars;
    /**
     * Set the formatting properties for a chart series error bars.
     *
     * Set the formatting properties for a chart series via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * For error bars the only formatting supported by Excel is
     * {@link ChartFormat#setLine}.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartErrorBars;
    /**
     * Set the type of the Chart series error bars.
     *
     * Set the error bar type to one of the Excel allowable amounts represented
     * by the {@link ChartErrorBarsType} enum.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_error_bars_types.png">
     *
     * # Parameters
     *
     * - `error_type`: A {@link ChartErrorBarsType} enum reference.
     */
    setType(error_type: ChartErrorBarsType): ChartErrorBars;
}

/**
 * The `ChartFont` class represents the font format for various chart objects.
 *
 * Excel uses a standard font dialog for text elements of a chart such as the
 * chart title or axes data labels. It looks like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_font_dialog.png">
 *
 * The {@link ChartFont} class represents many of these font options such as font
 * type, size, color and properties such as bold and italic. It is generally
 * used in conjunction with a `setFont()` method for a chart element.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of setting the font for a chart element.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
 *
 * // Set the font for an axis.
 * chart.xAxis().setFont(new ChartFont().setBold().setItalic().setName("Consolas").setColor("#FF0000"));
 *
 * // Hide legend for clarity.
 * chart.legend().setHidden();
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_font.png">
 */
export class ChartFont {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartFont;
    /**
     * Create a new `ChartFont` object to represent a Chart font.
     */
    constructor();
    /**
     * Set the bold property for the font of a chart element.
     *
     * # Examples
     *
     * An example of setting the bold property for the font in a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font for an axis.
     * chart.xAxis().setFont(new ChartFont().setBold());
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_font_set_bold.png">
     */
    setBold(): ChartFont;
    /**
     * Set the character set property for the font of a chart element.
     *
     * Set the font character set. This function is implemented for
     * completeness but is rarely required in practice.
     *
     * # Parameters
     *
     * - `character_set`: The font character set property.
     */
    setCharacterSet(character_set: number): ChartFont;
    /**
     * Set the color property for the font of a chart element.
     *
     * # Parameters
     *
     * - `color`: The font color property defined by a {@link Color} enum
     *   value.
     *
     * # Examples
     *
     * An example of setting the color property for the font in a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font for an axis.
     * chart.xAxis().setFont(new ChartFont().setColor("#FF0000"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_font_set_color.png">
     */
    setColor(color: Color | number | (string & {})): ChartFont;
    /**
     * Set the italic property for the font of a chart element.
     *
     * # Examples
     *
     * An example of setting the italic property for the font in a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font for an axis.
     * chart.xAxis().setFont(new ChartFont().setItalic());
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_font_set_italic.png">
     */
    setItalic(): ChartFont;
    /**
     * Set the chart font name property.
     *
     * Set the name/type of a font for a chart element.
     *
     * # Parameters
     *
     * - `font_name`: The font name property.
     *
     * # Examples
     *
     * An example of setting the font name property for the font in a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font for an axis.
     * chart.xAxis().setFont(new ChartFont().setName("American Typewriter"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_font_set_name.png">
     */
    setName(font_name: string): ChartFont;
    /**
     * Set the pitch family property for the font of a chart element.
     *
     * This function is implemented for completeness but is rarely used in
     * practice.
     *
     * # Parameters
     *
     * - `family`: The font family property.
     */
    setPitchFamily(family: number): ChartFont;
    /**
     * Display the chart font from right to left for some language support.
     *
     * See
     * {@link Worksheet#setRightToLeft}
     * for details.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setRightToLeft(enable: boolean): ChartFont;
    /**
     * Set the text rotation property for the font of a chart element.
     *
     * Set the rotation angle of the text in a cell. The rotation can be any
     * angle in the range -90 to 90 degrees, or 270-271 to indicate text where
     * the letters run from top to bottom, see below.
     *
     * # Parameters
     *
     * - `rotation`: The rotation angle in the range `-90 <= rotation <= 90`.
     *   Two special case values are supported:
     *   - `270`: Stacked text, where the text runs from top to bottom.
     *   - `271`: A special variant of stacked text for East Asian fonts.
     *
     * # Examples
     *
     * An example of setting the font text rotation for the font in a chart
     * element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font for an axis.
     * chart.xAxis().setFont(new ChartFont().setRotation(45));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_font_set_rotation.png">
     */
    setRotation(rotation: number): ChartFont;
    /**
     * Set the size property for the font of a chart element.
     *
     * # Parameters
     *
     * - `font_size`: The font size property.
     *
     * # Examples
     *
     * An example of setting the font size property for the font in a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font for an axis.
     * chart.xAxis().setFont(new ChartFont().setSize(20));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_font_set_size.png">
     */
    setSize(font_size: number): ChartFont;
    /**
     * Set the strikethrough property for the font of a chart element.
     */
    setStrikethrough(): ChartFont;
    /**
     * Set the underline property for the font of a chart element.
     *
     * The default underline type is the only type supported.
     */
    setUnderline(): ChartFont;
    /**
     * Unset the bold property for a font.
     *
     * Some chart elements such as titles have a default bold property in
     * Excel. This method can be used to turn it off.
     */
    unsetBold(): ChartFont;
}

/**
 * The `ChartFormat` class represents formatting for various chart objects.
 *
 * Excel uses a standard formatting dialog for the elements of a chart such as
 * data series, the plot area, the chart area, the legend or individual points.
 * It looks like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_format_dialog.png">
 *
 * The {@link ChartFormat} class represents many of these format options and just
 * like Excel it offers a similar formatting interface for a number of the
 * chart sub-elements supported by `wasm-xlsxwriter`.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * The {@link ChartFormat} class is generally passed to the `setFormat()` method
 * of a chart element. It supports several chart formatting elements such as:
 *
 * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
 * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill}
 *   properties.
 * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill}
 *   properties.
 * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
 * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
 * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties. A
 *   synonym for {@link ChartLine} depending on context.
 * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
 * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart
 *   object.
 *
 * # Examples
 *
 * An example of accessing the {@link ChartFormat} for data series in a chart and
 * using them to apply formatting.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Configure the first data series and add fill patterns.
 * chart.pushSeries(new ChartSeries().setName("Sheet1!$A$1").setValues("Sheet1!$A$2:$A$5").setGap(70).setFormat(new ChartFormat().setPatternFill(new ChartPatternFill().setPattern("Shingle").setForegroundColor("#804000").setBackgroundColor("#C68C53")).setBorder(new ChartLine().setColor("#804000"))));
 *
 * chart.pushSeries(new ChartSeries().setName("Sheet1!$B$1").setValues("Sheet1!$B$2:$B$5").setFormat(new ChartFormat().setPatternFill(new ChartPatternFill().setPattern("HorizontalBrick").setForegroundColor("#B30000").setBackgroundColor("#FF6666")).setBorder(new ChartLine().setColor("#B30000"))));
 *
 * // Add a chart title and some axis labels.
 * chart.title().setName("Cladding types");
 * chart.xAxis().setName("Region");
 * chart.yAxis().setName("Number of houses");
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(1, 3, chart);
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/app_chart_pattern.png">
 */
export class ChartFormat {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartFormat;
    /**
     * Create a new `ChartFormat` instance to set formatting for a chart element.
     */
    constructor();
    /**
     * Set the border formatting for a chart element.
     *
     * See the {@link ChartLine} class for details on the border properties that
     * can be set. As a syntactic shortcut you can use the type alias
     * {@link ChartBorder} instead
     * of `ChartLine`.
     *
     * # Parameters
     *
     * - `line`: A {@link ChartLine} class reference.
     *
     * # Examples
     *
     * An example of formatting the border in a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setBorder(new ChartLine().setColor("#FF9900").setWidth(5.25).setDashType("SquareDot").setTransparency(70)).setNoFill()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_border_formatting.png">
     */
    setBorder(line: ChartLine): ChartFormat;
    /**
     * Set the gradient fill formatting for a chart element.
     *
     * See the {@link ChartGradientFill} class for details on the gradient fill
     * properties that can be set.
     *
     * # Parameters
     *
     * - `fill`: A {@link ChartGradientFill} class reference.
     *
     * # Examples
     *
     * An example of setting a gradient fill for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setGradientFill(new ChartGradientFill().setGradientStops([new ChartGradientStop("#963735", 0), new ChartGradientStop("#F1DCDB", 100)]))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_fill.png">
     */
    setGradientFill(fill: ChartGradientFill): ChartFormat;
    /**
     * Set the line formatting for a chart element.
     *
     * See the {@link ChartLine} class for details on the line properties that can
     * be set.
     *
     * # Parameters
     *
     * - `line`: A {@link ChartLine} class reference.
     */
    setLine(line: ChartLine): ChartFormat;
    /**
     * Turn off the border property for a chart element.
     *
     * The border property for a chart element can be turned off if you wish to
     * hide it.
     *
     * # Examples
     *
     * An example of turning off the border of a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setNoBorder()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_format_set_no_border.png">
     */
    setNoBorder(): ChartFormat;
    /**
     * Turn off the fill property for a chart element.
     *
     * The fill property for a chart element can be turned off if you wish to
     * hide it and display only the border (if set).
     *
     * # Examples
     *
     * An example of turning off the fill of a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setBorder(new ChartLine().setColor("Black")).setNoFill()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_format_set_no_fill.png">
     */
    setNoFill(): ChartFormat;
    /**
     * Turn off the line property for a chart element.
     *
     * The line property for a chart element can be turned off if you wish to
     * hide it.
     *
     * # Examples
     *
     * An example of turning off a default line in a chart format.
     *
     * ```ts
     * const chart = new Chart("ScatterStraightWithMarkers");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$6").setValues("Sheet1!$B$1:$B$6").setFormat(new ChartFormat().setNoLine()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_format_set_no_line.png">
     */
    setNoLine(): ChartFormat;
    /**
     * Set the pattern fill formatting for a chart element.
     *
     * See the {@link ChartPatternFill} class for details on the pattern fill
     * properties that can be set.
     *
     * # Parameters
     *
     * - `fill`: A {@link ChartPatternFill} class reference.
     *
     * # Examples
     *
     * An example of setting a pattern fill for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setPatternFill(new ChartPatternFill().setPattern("Dotted20Percent").setBackgroundColor("Yellow").setForegroundColor("Red"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_pattern_fill.png">
     */
    setPatternFill(fill: ChartPatternFill): ChartFormat;
    /**
     * Set the solid fill formatting for a chart element.
     *
     * See the {@link ChartSolidFill} class for details on the solid fill
     * properties that can be set.
     *
     * # Parameters
     *
     * - `fill`: A {@link ChartSolidFill} class reference.
     *
     * # Examples
     *
     * An example of setting a solid fill for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FF9900").setTransparency(60))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_solid_fill.png">
     */
    setSolidFill(fill: ChartSolidFill): ChartFormat;
}

/**
 * The `ChartGradientFill` class represents a gradient fill for a chart
 * element.
 *
 * The {@link ChartGradientFill} class represents the formatting properties for
 * the gradient fill of a Chart element. In Excel a gradient fill is comprised
 * of two or more colors that are blended gradually along a gradient.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/gradient_fill_options.png">
 *
 * `ChartGradientFill` is a sub property of the {@link ChartFormat} class and is
 * used with the {@link ChartFormat#setGradientFill} method.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of setting a gradient fill for a chart element.
 *
 * ```ts
 * import { Chart, ChartGradientFill, ChartGradientStop, ChartSeries, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * // Add some data for the chart.
 * worksheet.write(0, 0, 10);
 * worksheet.write(1, 0, 40);
 * worksheet.write(2, 0, 50);
 * worksheet.write(3, 0, 20);
 * worksheet.write(4, 0, 10);
 * worksheet.write(5, 0, 50);
 *
 * // Create a new chart.
 * const chart = new Chart("Column");
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartGradientFill().setGradientStops([new ChartGradientStop("#963735", 0), new ChartGradientStop("#F1DCDB", 100)])));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 *
 * // Save the file.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_fill.png">
 */
export class ChartGradientFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartGradientFill;
    /**
     * Create a new `ChartGradientFill` object to represent a Chart gradient fill.
     */
    constructor();
    /**
     * Set the angle of the linear gradient fill type.
     *
     * # Parameters
     *
     * - `angle`: The angle of the linear gradient fill in the range `0 <=
     *   angle < 360`. The default angle is 90 degrees.
     */
    setAngle(angle: number): ChartGradientFill;
    /**
     * Set the gradient stops (data points) for a chart gradient fill.
     *
     * A gradient stop, encapsulated by the {@link ChartGradientStop} class,
     * represents the properties of a data point that is used to generate a
     * gradient fill.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/gradient_fill_options.png">
     *
     * Excel supports between 2 and 10 gradient stops which define the a color
     * and its position in the gradient as a percentage. These colors and
     * positions are used to interpolate a gradient fill.
     *
     * # Parameters
     *
     * `gradient_stops`: A slice ref of {@link ChartGradientStop} values. As in
     * Excel there must be between 2 and 10 valid gradient stops.
     *
     * # Examples
     *
     * An example of setting a gradient fill for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Set the properties of the gradient stops.
     * const gradientStops = [new ChartGradientStop("#156B13", 0), new ChartGradientStop("#9CB86E", 50), new ChartGradientStop("#DDEBCF", 100)];
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartGradientFill().setGradientStops(gradientStops)));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_gradient_stops.png">
     *
     * Note, it can be clearer to add the gradient stops directly to the format
     * as follows. This gives the same output as above.
     */
    setGradientStops(gradient_stops: ChartGradientStop[]): ChartGradientFill;
    /**
     * Set the type of the gradient fill.
     *
     * Change the default type of the gradient fill to one of the styles
     * supported by Excel.
     *
     * The four gradient types supported by Excel are:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_fill_types.png">
     *
     * # Parameters
     *
     * `gradient_type`: a {@link ChartGradientFillType} enum value.
     *
     * # Examples
     *
     * An example of setting a gradient fill for a chart element with a non-default
     * gradient type.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartGradientFill().setType("Rectangular").setGradientStops([new ChartGradientStop("#963735", 0), new ChartGradientStop("#F1DCDB", 100)])));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_fill_set_type.png">
     */
    setType(gradient_type: ChartGradientFillType): ChartGradientFill;
}

/**
 * The `ChartGradientStop` class represents a gradient fill data point.
 *
 * The {@link ChartGradientStop} class represents the properties of a data point
 * (a stop) that is used to generate a gradient fill.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/gradient_fill_options.png">
 *
 * Excel supports between 2 and 10 gradient stops which define the a color and
 * its position in the gradient as a percentage. These colors and positions
 * are used to interpolate a gradient fill.
 *
 * Gradient formats are generally used with the
 * {@link ChartGradientFill#setGradientStops} method and
 * {@link ChartGradientFill}.
 *
 * # Examples
 *
 * An example of setting a gradient fill for a chart element.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Set the properties of the gradient stops.
 * const gradientStops = [new ChartGradientStop("#156B13", 0), new ChartGradientStop("#9CB86E", 50), new ChartGradientStop("#DDEBCF", 100)];
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartGradientFill().setGradientStops(gradientStops)));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_stops.png">
 */
export class ChartGradientStop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartGradientStop;
    /**
     * Create a new `ChartGradientStop` object to represent a Chart gradient fill stop.
     *
     * # Parameters
     *
     * - `color`: The gradient stop color property defined by a {@link Color} enum
     *   value.
     * - `position`: The gradient stop position in the range 0-100.
     *
     * # Examples
     *
     * An example of creating gradient stops for a gradient fill for a chart element.
     *
     * ```ts
     * const gradientStops = [new ChartGradientStop("#156B13", 0), new ChartGradientStop("#9CB86E", 50), new ChartGradientStop("#DDEBCF", 100)];
     * ```
     */
    constructor(color: Color | number | (string & {}), position: number);
}

/**
 * The `ChartLayout` class represents the dimensions required to position some
 * chart objects.
 *
 * Excel allows the user to positions chart objects like axis labels or the
 * legend is two ways.
 *
 * The first method is via standard positions such as top, bottom, left and
 * right. The `wasm-xlsxwriter` library replicates this via enums such as
 * {@link ChartAxisLabelPosition} and {@link ChartLegendPosition} and the associated
 * methods that use them.
 *
 * The second method Excel supports is manual positioning of elements such as
 * the chart axis labels, the chart legend, the chart plot area and the chart
 * title. The `wasm-xlsxwriter` library replicates this type of positioning via
 * the `ChartLayout` class.
 *
 * The layout units used by Excel are relative units expressed as a percentage
 * of the chart dimensions and are `number` values in the range `0.0 < x <= 1.0`.
 * Excel calculates these dimensions as shown below:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_layout.png">
 *
 * With reference to the above figure the layout units are calculated as
 * follows:
 *
 * ```text
 *     x = a / W
 *     y = b / H
 * ```
 *
 * These units are cumbersome and can vary depending on other elements in the
 * chart such as text lengths. However, these are the units that are required
 * by Excel to allow relative positioning. Some trial and error is generally
 * required.
 *
 * For {@link ChartPlotArea} and {@link ChartLegend} you can also set the width and
 * height based on the following calculation:
 *
 * ```text
 *     width  = w / W
 *     height = h / H
 * ```
 *
 * For other text based objects the width and height are changed by the font
 * dimensions.
 *
 * The {@link Chart} objects and methods that support `ChartLayout` are:
 *
 * - {@link ChartTitle#setLayout}
 * - {@link ChartLegend#setLayout}
 * - {@link ChartPlotArea#setLayout}
 * - {@link ChartAxis#setLabelLayout}
 *
 * # Examples
 *
 * An example of setting the layout of a chart element, in this case the chart
 * plot area.
 *
 * ```ts
 * const chart = new Chart("Column");
 * chart.pushSeries(new ChartSeries().setValues(["Sheet1", 0, 0, 5, 0]));
 *
 * // Set a chart title and turn off legend for clarity.
 * chart.title().setName("Standard layout");
 * chart.legend().setHidden();
 *
 * // Add the stand chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 *
 * // Create a new layout.
 * const layout = new ChartLayout().setOffset(0.20, 0.30).setDimensions(0.70, 0.50);
 *
 * // Apply the layout to the chart plot area.
 * chart.plotArea().setLayout(layout);
 *
 * // Set a chart title and turn off legend for clarity.
 * chart.title().setName("Modified layout");
 * chart.legend().setHidden();
 *
 * // Add the modified chart to the worksheet.
 * worksheet.insertChart(16, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_plot_area_set_layout.png">
 */
export class ChartLayout {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartLayout;
    /**
     * Create a new `ChartLayout` object to represent the layout dimensions for
     * a chart object.
     */
    constructor();
    /**
     * Set the dimensions for a layout.
     *
     * With reference to the figure above the dimension units are calculated as
     * follows:
     *
     * ```text
     *     width  = w / W
     *     height = h / H
     * ```
     *
     * The dimensions are only used for {@link ChartPlotArea} and {@link ChartLegend}.
     * For other text based objects the width and height are changed by the
     * font dimensions.
     *
     * See {@link ChartLayout} above for an explanation of chart layouts and the
     * units used.
     *
     * # Parameters
     *
     * - `width`: A `number` value in the range `0.0 < width <= 1.0`.
     * - `height`: A `number` value in the range `0.0 < height <= 1.0`.
     */
    setDimensions(width: number, height: number): ChartLayout;
    /**
     * Set the offset for a layout.
     *
     * With reference to the figure below the layout units are calculated as
     * follows:
     *
     * ```text
     *     x = a / W
     *     y = b / H
     * ```
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_layout.png">
     *
     * See {@link ChartLayout} above for an explanation of chart layouts and the
     * units used.
     *
     * # Parameters
     *
     * - `x_offset`: A `number` value in the range `0.0 < x <= 1.0`.
     * - `y_offset`: A `number` value in the range `0.0 < y <= 1.0`.
     */
    setOffset(x_offset: number, y_offset: number): ChartLayout;
}

/**
 * The `ChartLegend` class represents a chart legend.
 *
 * The `ChartLegend` class is a representation of a legend on an Excel chart.
 * The legend is a rectangular box that identifies the name and color of each
 * of the series in the chart.
 *
 * `ChartLegend` can be used to configure properties of the chart legend and is
 * usually obtained via the {@link Chart#legend} method.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of getting the chart legend object and setting some of its
 * properties.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series using Excel formula syntax to describe the range.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$3"));
 *
 * // Turn on the chart legend and place it at the bottom of the chart.
 * chart.legend().setPosition("Bottom");
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 3, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_legend.png">
 */
export class ChartLegend {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Delete/hide series names from the chart legend.
     *
     * The `deleteEntries()` method deletes/hides one or more series names
     * from the chart legend. This is sometimes required if there are a lot of
     * secondary series and their names are cluttering the chart legend.
     *
     * The same effect can be accomplished using the
     * {@link ChartSeries#deleteFromLegend} and
     * {@link ChartTrendline#deleteFromLegend} methods. However, this method
     * can be used for some edge cases such as Pie/Doughnut charts which
     * display legend entries for each point in the series.
     *
     * Note, to hide all the names in the chart legend you should use the
     * {@link ChartLegend#setHidden} method instead.
     *
     * # Parameters
     *
     * - `entries`: A slice ref of `number` zero-indexed indices of the
     *   series names to be hidden.
     *
     * # Examples
     *
     * A chart example demonstrating deleting/hiding a series name from the
     * chart legend.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add some data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$3"));
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$C$1:$C$3"));
     *
     * // Delete the name of the second series (counted from zero) from the chart
     * // legend.
     * chart.legend().deleteEntries([1]);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 3, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_delete_from_legend.png">
     *
     * The default display without deleting the names from the legend would
     * look like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_delete_from_legend2.png">
     */
    deleteEntries(entries: number[]): ChartLegend;
    /**
     * Set the font properties of a chart legend.
     *
     * Set the font properties of a chart legend using a {@link ChartFont}
     * reference. Example font properties that can be set are:
     *
     * - {@link ChartFont#setBold}
     * - {@link ChartFont#setItalic}
     * - {@link ChartFont#setName}
     * - {@link ChartFont#setSize}
     * - {@link ChartFont#setRotation}
     *
     * See {@link ChartFont} for full details.
     *
     * # Parameters
     *
     * `font` - A {@link ChartFont} class reference to represent the font
     * properties.
     *
     * # Examples
     *
     * An example of setting the font for a chart legend.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font.
     * chart.legend().setFont(new ChartFont().setBold().setColor("#FF0000"));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_legend_set_font.png">
     */
    setFont(font: ChartFont): ChartLegend;
    /**
     * Set the formatting properties for a chart legend.
     *
     * Set the formatting properties for a chart legend via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     * - `set_no_border`: Turn off the border for the chart object.
     * - `set_no_border`: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartLegend;
    /**
     * Hide the legend for a Chart.
     *
     * The legend if usually on by default for an Excel chart. The
     * `setHidden()` method can be used to turn it off.
     *
     * # Examples
     *
     * An example of hiding a default chart legend.
     *
     * ```ts
     * // Create a new chart.
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Hide the chart legend.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_legend_set_hidden.png">
     */
    setHidden(): ChartLegend;
    /**
     * Set the manual position of the chart axis legend.
     *
     * This method is used to simulate manual positioning of a chart legend.
     * See {@link ChartLayout} for more details.
     *
     * Note, to position the title over the plot area of the chart you will
     * also need to set the {@link ChartLegend#setOverlay} property.
     *
     * # Parameters
     *
     * - `layout`: A {@link ChartLayout} class reference.
     */
    setLayout(layout: ChartLayout): ChartLegend;
    /**
     * Set the chart legend as overlaid on the chart.
     *
     * In the Excel "Format Legend" dialog there is a default option of "Show
     * the legend without overlapping the chart":
     *
     * <img src="https://rustxlsxwriter.github.io/images/legend_position.png">
     *
     * This can be turned off using the `setOverlay()` method.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * An example of overlaying the chart legend on the plot area.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.ChartLegend.html#method.set_overlay).
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_legend_set_overlay.png">
     */
    setOverlay(enable: boolean): ChartLegend;
    /**
     * Set the chart legend position.
     *
     * Set the position of the legend on the chart. The available positions in
     * Excel are:
     *
     * <img src="https://rustxlsxwriter.github.io/images/legend_position.png">
     *
     * The equivalent positions in `wasm-xlsxwriter` charts are defined by
     * {@link ChartLegendPosition}. The default chart position in Excel is to have
     * the legend at the right.
     *
     * # Parameters
     *
     * `position` - the {@link ChartLegendPosition} position value.
     *
     * # Examples
     *
     * An example of setting the position of the chart legend.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$3"));
     *
     * // Turn on the chart legend and place it at the bottom of the chart.
     * chart.legend().setPosition("Bottom");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 3, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_legend.png">
     */
    setPosition(position: ChartLegendPosition): ChartLegend;
}

/**
 * The `ChartLine` class represents a chart line/border.
 *
 * The {@link ChartLine} class represents the formatting properties for a line or
 * border for a Chart element. It is a sub property of the {@link ChartFormat}
 * object and is used with the {@link ChartFormat#setLine} or
 * {@link ChartFormat#setBorder} methods.
 *
 * Excel uses the element names "Line" and "Border" depending on the context.
 * For a Line chart the line is represented by a line property but for a Column
 * chart the line becomes the border. Both of these share the same properties
 * and are both represented in `wasm-xlsxwriter` by the {@link ChartLine} class.
 *
 * As a syntactic shortcut you can use the type alias {@link ChartBorder} instead
 * of `ChartLine`.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of formatting a line/border in a chart element.
 *
 * ```ts
 * const chart = new Chart("Line");
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setLine(new ChartLine().setColor("#FF9900").setWidth(5.25).setDashType("SquareDot").setTransparency(70))));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_line_formatting.png">
 */
export class ChartLine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartLine;
    /**
     * Create a new `ChartLine` object to represent a Chart line/border.
     */
    constructor();
    /**
     * Set the color of a line/border.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * An example of formatting the line color in a chart element.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setLine(new ChartLine().setColor("#FF9900"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_line_set_color.png">
     */
    setColor(color: Color | number | (string & {})): ChartLine;
    /**
     * Set the dash type of the line or border.
     *
     * # Parameters
     *
     * - `dash_type`: A {@link ChartLineDashType} enum value.
     *
     * # Examples
     *
     * An example of formatting the line dash type in a chart element.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setLine(new ChartLine().setDashType("DashDot"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_line_set_dash_type.png">
     */
    setDashType(dash_type: ChartLineDashType): ChartLine;
    /**
     * Set the chart line as hidden.
     *
     * The method is sometimes required to turn off a default line type in
     * order to highlight some other element such as the line markers.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off (not hidden) by
     *   default.
     */
    setHidden(enable: boolean): ChartLine;
    /**
     * Set the transparency of a line/border.
     *
     * Set the transparency of a line/border for a Chart element. You must also
     * specify a line color in order for the transparency to be applied.
     *
     * # Parameters
     *
     * - `transparency`: The color transparency in the range 0 <= transparency
     *   <= 100. The default value is 0.
     *
     * # Examples
     *
     * An example of formatting the line transparency in a chart element. Note, you
     * must set also set a color in order to set the transparency.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setLine(new ChartLine().setColor("#FF9900").setTransparency(50))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_line_set_transparency.png">
     */
    setTransparency(transparency: number): ChartLine;
    /**
     * Set the width of the line or border.
     *
     * # Parameters
     *
     * - `width`: The width should be specified in increments of 0.25 of a
     *   point as in Excel. The width can be an number type that convert
     *   `Into` `number`.
     *
     * # Examples
     *
     * An example of formatting the line width in a chart element.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setLine(new ChartLine().setWidth(10.0))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_line_set_width.png">
     */
    setWidth(width: number): ChartLine;
}

/**
 * The `ChartMarker` class represents a chart marker.
 *
 * The {@link ChartMarker} class represents the properties of a marker on a Line,
 * Scatter or Radar chart. In Excel a marker is a shape that represents a data
 * point in a chart series.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of adding markers to a Line chart.
 *
 * ```ts
 * const chart = new Chart("Line");
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setMarker(new ChartMarker().setType("Square").setSize(10).setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FF0000")))));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_marker.png">
 */
export class ChartMarker {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartMarker;
    /**
     * Create a new `ChartMarker` object to represent a Chart marker.
     */
    constructor();
    /**
     * Set the automatic/default marker type.
     *
     * Allow the marker type to be set automatically by Excel.
     *
     * # Examples
     *
     * An example of adding automatic markers to a Line chart.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setMarker(new ChartMarker().setAutomatic()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_marker_set_automatic.png">
     */
    setAutomatic(): ChartMarker;
    /**
     * Set the formatting properties for a chart marker.
     *
     * Set the formatting properties for a chart marker via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     * - `set_no_border`: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartMarker;
    /**
     * Turn off/hide a chart marker.
     *
     * This method can be use to turn off markers for an individual data series
     * in a chart that has default markers for all series.
     */
    setNone(): ChartMarker;
    /**
     * Set the size of the marker.
     *
     * Change the default size of the marker.
     *
     * # Parameters
     *
     * `size` - The size of the marker.
     */
    setSize(size: number): ChartMarker;
    /**
     * Set the type of the marker.
     *
     * Change the default type of the marker to one of the shapes supported by
     * Excel.
     *
     * # Parameters
     *
     * `marker_type`: a {@link ChartMarkerType} enum value.
     *
     * # Examples
     *
     * An example of adding markers to a Line chart with user defined marker
     * types.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setMarker(new ChartMarker().setType("Circle")));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_marker_set_type.png">
     */
    setType(marker_type: ChartMarkerType): ChartMarker;
}

/**
 * The `ChartPatternFill` class represents a the pattern fill for a chart
 * element.
 *
 * The {@link ChartPatternFill} class represents the formatting properties for the
 * pattern fill of a Chart element. In Excel a pattern fill is comprised of a
 * simple pixelated pattern and background and foreground colors
 *
 * `ChartPatternFill` is a sub property of the {@link ChartFormat} class and is
 * used with the {@link ChartFormat#setPatternFill} method.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of setting a pattern fill for a chart element.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setPatternFill(new ChartPatternFill().setPattern("Dotted20Percent").setBackgroundColor("Yellow").setForegroundColor("Red"))));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_pattern_fill.png">
 */
export class ChartPatternFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartPatternFill;
    /**
     * Create a new `ChartPatternFill` object to represent a Chart pattern fill.
     */
    constructor();
    /**
     * Set the background color of a Chart pattern fill element.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * An example of setting a pattern fill for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setPatternFill(new ChartPatternFill().setPattern("Dotted20Percent").setBackgroundColor("Yellow").setForegroundColor("Red"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_pattern_fill.png">
     */
    setBackgroundColor(color: Color | number | (string & {})): ChartPatternFill;
    /**
     * Set the foreground color of a Chart pattern fill element.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     */
    setForegroundColor(color: Color | number | (string & {})): ChartPatternFill;
    /**
     * Set the pattern of a Chart pattern fill element.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `pattern`: The pattern property defined by a {@link ChartPatternFillType} enum value.
     *
     * # Examples
     *
     * An example of setting a pattern fill for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setPatternFill(new ChartPatternFill().setPattern("DiagonalBrick"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_pattern_fill_set_pattern.png">
     */
    setPattern(pattern: ChartPatternFillType): ChartPatternFill;
}

/**
 * The `ChartPlotArea` class is a representation of the plotting area an Excel
 * chart.
 *
 * <img src="https://rustxlsxwriter.github.io/images/plot_area_dialog.png">
 *
 * The `ChartPlotArea` class can be used to configure properties of the chart
 * plot area such as the formatting and layout and is usually obtained via the
 * {@link Chart#plotArea} method.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of formatting the chart plot area of a chart.
 *
 * ```ts
 * chart.plotArea().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFFFB3")));
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_set_plot_area_format.png">
 */
export class ChartPlotArea {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Set the formatting properties for the plot area.
     *
     * Set the formatting properties for a chart plot area via a
     * {@link ChartFormat} object. In Excel the plot area is the area between the
     * axes on which the chart series are plotted.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * - `format`: A {@link ChartFormat} class reference or a sub object that will
     *   convert into a `ChartFormat` instance. See the docs for
     *   `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of formatting the chart plot area of a chart. In Excel the plot
     * area is the area between the axes on which the chart series are plotted.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * chart.plotArea().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFFFB3")));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_plot_area_format.png">
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartPlotArea;
    /**
     * Set the manual position of the plot area.
     *
     * This method is used to simulate manual positioning of a chart plot area.
     * See {@link ChartLayout} for more details.
     *
     * # Parameters
     *
     * - `layout`: A {@link ChartLayout} class reference.
     *
     * # Examples
     *
     * An example of setting the layout of a chart element, in this case the
     * chart plot area.
     *
     * ```ts
     * const chart = new Chart("Column");
     * chart.pushSeries(new ChartSeries().setValues(["Sheet1", 0, 0, 5, 0]));
     *
     * // Set a chart title and turn off legend for clarity.
     * chart.title().setName("Standard layout");
     * chart.legend().setHidden();
     *
     * // Add the stand chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     *
     * // Create a new layout.
     * const layout = new ChartLayout().setOffset(0.20, 0.30).setDimensions(0.70, 0.50);
     *
     * // Apply the layout to the chart plot area.
     * chart.plotArea().setLayout(layout);
     *
     * // Set a chart title and turn off legend for clarity.
     * chart.title().setName("Modified layout");
     * chart.legend().setHidden();
     *
     * // Add the modified chart to the worksheet.
     * worksheet.insertChart(16, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_plot_area_set_layout.png">
     */
    setLayout(layout: ChartLayout): ChartPlotArea;
}

/**
 * The `ChartPoint` class represents a chart point.
 *
 * The {@link ChartPoint} class represents a "point" in a data series which is the
 * element you get in Excel if you right click on an individual data point or
 * segment and select "Format Data Point".
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_point_dialog.png">
 *
 * The meaning of "point" varies between chart types. For a Line chart a point
 * is a line segment; in a Column chart a point is a an individual bar; and in
 * a Pie chart a point is a pie segment.
 *
 * Chart points are most commonly used for Pie and Doughnut charts to format
 * individual segments of the chart. In all other chart types the formatting
 * happens at the chart series level.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of formatting the individual segments of a Pie chart.
 *
 * ```ts
 * const chart = Chart.newPie();
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3").setPoints(points));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_set_points.png">
 */
export class ChartPoint {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartPoint;
    /**
     * Create a new `ChartPoint` object to represent a Chart point.
     */
    constructor();
    /**
     * Set the formatting properties for a chart point.
     *
     * Set the formatting properties for a chart point via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartPoint;
}

/**
 * The `ChartRange` class represents a chart range.
 *
 * A object to represent a chart range like `"Sheet1!$A$1:$A$4"`. The object is
 * public to allow for the `IntoChartRange` trait and for a limited set of
 * edge cases, but it isn't generally required to be manipulated by the end
 * user.
 *
 * It is used in conjunction with the {@link Chart} class.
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
     * Create a new `ChartRange` from a worksheet 5 tuple.
     *
     * # Parameters
     *
     * - `sheet_name`: The worksheet name that the range refers to.
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first row of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last row of the range.
     *
     * # Examples
     *
     * The following example demonstrates creating a new chart range.
     *
     * ```ts
     * // Same as "Sheet1!$A$1:$A$5".
     * const range = ChartRange.newFromRange("Sheet1", 0, 0, 4, 0);
     * ```
     */
    static newFromRange(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): ChartRange;
    /**
     * Create a new `ChartRange` from an Excel range formula.
     *
     * # Parameters
     *
     * - `range_string`: A range string ref like `"Sheet1!$A$1:$A$5"`.
     *
     * # Examples
     *
     * The following example demonstrates creating a new chart range.
     *
     * ```ts
     * const range = ChartRange.newFromString("Sheet1!$A$1:$A$5");
     * ```
     */
    static newFromString(range_string: string): ChartRange;
}

/**
 * The `ChartSeries` class represents a chart series.
 *
 * A chart in Excel can contain one of more data series. The `ChartSeries`
 * object represents the Category and Value ranges, and the formatting and
 * options for the chart series.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * A simple chart example using the `wasm-xlsxwriter` library.
 *
 * ```ts
 * import { Chart, ChartSeries, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * // Add some data for the chart.
 * worksheet.write(0, 0, 50);
 * worksheet.write(1, 0, 30);
 * worksheet.write(2, 0, 40);
 *
 * // Create a new chart.
 * const chart = new Chart("Column");
 *
 * // Add a data series using Excel formula syntax to describe the range.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 *
 * // Save the file.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_simple.png">
 */
export class ChartSeries {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartSeries;
    /**
     * Delete/hide the series name from the chart legend.
     *
     * The `deleteFromLegend()` method deletes/hides the series name from the
     * chart legend. This is sometimes required if there are a lot of secondary
     * series and their names are cluttering the chart legend.
     *
     * Note, to hide all the names in the chart legend you should use the
     * {@link ChartLegend#setHidden} method instead.
     *
     * See also the {@link ChartTrendline#deleteFromLegend} and the
     * {@link ChartLegend#deleteEntries} methods.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * A chart example demonstrating deleting/hiding a series name from the
     * chart legend.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a series whose name will appear in the legend.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Add a series but delete/hide its names from the legend.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$3").deleteFromLegend(true));
     *
     * // Add a series whose name will appear in the legend.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$C$1:$C$3"));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 3, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_delete_from_legend.png">
     *
     * The default display without deleting the names from the legend would
     * look like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_delete_from_legend2.png">
     */
    deleteFromLegend(enable: boolean): ChartSeries;
    /**
     * Create a new chart series object.
     *
     * Create a new chart series object. A chart in Excel must contain at least
     * one data series. The `ChartSeries` class represents the category and
     * value ranges, and the formatting and options for the chart series.
     *
     * It is used in conjunction with the {@link Chart} class.
     *
     * A chart series is usually created via the `Chart.addSeries()`
     * method, see the first example below. However, if required you can create
     * a standalone `ChartSeries` object and add it to a chart via the
     * {@link Chart#pushSeries} method, see the second example below.
     *
     * # Examples
     *
     * An example of creating a chart series via `Chart.addSeries()`.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * An example of creating a chart series as a standalone object and then
     * adding it to a chart via the {@link Chart#pushSeries} method.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Create a chart series and set the range for the values.
     * const series = new ChartSeries();
     * series.setValues("Sheet1!$A$1:$A$3");
     *
     * // Add the data series to the chart.
     * chart.pushSeries(series);
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file for both examples:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_simple.png">
     */
    constructor();
    /**
     * Add a category range chart series.
     *
     * This method sets the chart category labels. The category is more or less
     * the same as the X axis. In most chart types the categories property is
     * optional and the chart will just assume a sequential series from `1..n`.
     * The exception to this is the Scatter chart types for which a category
     * range is mandatory in Excel.
     *
     * The data range can be set using a formula as shown in the first part of
     * the example below or using a list of values as shown in the second part.
     *
     * # Parameters
     *
     * - `range`: The range property which can be one of two generic types:
     *    - A string with an Excel like range formula such as
     *      `"Sheet1!$A$1:$A$3"`.
     *    - A tuple that can be used to create the range programmatically using
     *      a sheet name and zero indexed row and column values like:
     *      `("Sheet1", 0, 0, 2, 0)` (this gives the same range as the previous
     *      string value).
     *
     * # Examples
     *
     * A chart example demonstrating setting the chart series categories and
     * values.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setCategories("Sheet1!$A$1:$A$3").setValues("Sheet1!$B$1:$B$3"));
     *
     * // Add another data series to the chart using the alternative tuple syntax
     * // to describe the range. This method is better when you need to create the
     * // ranges programmatically to match the data range in the worksheet.
     * chart.pushSeries(new ChartSeries().setCategories(["Sheet1", 0, 1, 2, 1]).setValues(["Sheet1", 0, 2, 2, 2]));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 4, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_set_categories.png">
     */
    setCategories(range: ChartRangeLike): ChartSeries;
    /**
     * Set custom data labels for a data series.
     *
     * The {@link ChartSeries#setDataLabel} method sets the data label
     * properties for every label in a series but it is occasionally required
     * to set separate properties for individual data labels, or set a custom
     * display value, or format or hide some of the labels. This can be
     * achieved with the `setCustomDataLabels()` method, see the examples
     * below.
     *
     * # Parameters
     *
     * `data_labels`: A slice of {@link ChartDataLabel} objects.
     *
     * # Examples
     *
     * An example of adding custom data labels to a chart series. This is
     * useful when you want to label the points of a data series with
     * information that isn't contained in the value or category names.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel().setValue("Alice").toCustom(), new ChartDataLabel().setValue("Bob").toCustom(), new ChartDataLabel().setValue("Carol").toCustom(), new ChartDataLabel().setValue("Dave").toCustom(), new ChartDataLabel().setValue("Eve").toCustom(), new ChartDataLabel().setValue("Frank").toCustom()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels1.png">
     *
     * This example shows how to get the data from cells. In Excel this is a
     * single command called "Value from Cells" but in `wasm-xlsxwriter` it
     * needs to be broken down into a cell reference for each data label.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel().setValue("=Sheet1!$B$1").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$2").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$3").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$4").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$5").toCustom(), new ChartDataLabel().setValue("=Sheet1!$B$6").toCustom()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels2.png">
     *
     * This example shows how to add default/non-custom data labels along with
     * custom data labels. This is done in two ways: with an explicit
     * `default()` data label and with an implicit default for points that
     * aren't covered at the end of the list.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel(), new ChartDataLabel(), new ChartDataLabel().setValue("Alice").toCustom(), new ChartDataLabel().setValue("Bob").toCustom()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels3.png">
     *
     * This example shows how to hide some of the data labels and keep others
     * visible.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels4.png">
     *
     * This example shows how to format some of the data labels and leave the
     * rest with the default formatting.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Create some custom data labels.
     * const dataLabels = [new ChartDataLabel().setValue("Start").setFormat(new ChartFormat().setBorder(new ChartLine().setColor("#FF0000")).setSolidFill(new ChartSolidFill().setColor("#FFFF00"))).toCustom(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel().setHidden().toCustom(), new ChartDataLabel().setValue("End").setFormat(new ChartFormat().setBorder(new ChartLine().setColor("#FF0000")).setSolidFill(new ChartSolidFill().setColor("#FFFF00"))).toCustom()];
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setCustomDataLabels(dataLabels));
     *
     * // Turn legend off for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_set_custom_data_labels5.png">
     */
    setCustomDataLabels(data_labels: ChartDataLabel[]): ChartSeries;
    /**
     * Set the data labels for a chart series.
     *
     * Set the data labels and marker properties for a data series using a
     * {@link ChartDataLabel} instance.
     *
     * # Parameters
     *
     * `data_label`: A {@link ChartDataLabel} instance.
     *
     * # Examples
     *
     * An example of adding data labels to a chart series.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setDataLabel(new ChartDataLabel().showValue()));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_data_labels.png">
     */
    setDataLabel(data_label: ChartDataLabel): ChartSeries;
    /**
     * Set the formatting properties for a chart series.
     *
     * Set the formatting properties for a chart series via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartSeries;
    /**
     * Set the gap width for a chart/bar chart.
     *
     * Set the gap width between series in a Bar/Column chart. The range is 0
     * <= gap <= 500 and the default is 150.
     *
     * Note, In Excel this property is only available for Bar and Column charts
     * and also only needs to be applied to one of the data series of the
     * chart.
     *
     * # Parameters
     *
     * - `gap`: Gap percentage of columns in Bar/Column charts. The range is 0
     *   <= gap <= 500 and the default is 150.
     *
     * See the example for {@link ChartSeries#setOverlap} above.
     */
    setGap(gap: number): ChartSeries;
    /**
     * Set the inverted color for negative values in a column/bar chart series.
     *
     * Bar and Column charts in Excel offer a series property called "Invert if
     * negative" (see {@link ChartSeries#setInvertIfNegative} above).
     *
     * The negative values are usually shown as a white solid fill with a black
     * border but the `setInvertIfNegativeColor()` method can be use to set
     * a user defined color. This also requires that you set a
     * {@link ChartSolidFill} for the series.
     *
     * # Parameters
     *
     * - `color`: The inverse color property defined by a {@link Color} enum value.
     *
     * # Examples
     *
     * A chart example demonstrating setting the "Invert if negative" property
     * and associated color for a chart series. This also requires that you set
     * a solid fill color for the series.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series and set the "Invert if negative" property and color.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5").setFormat(new ChartSolidFill().setColor("#4C9900")).setInvertIfNegativeColor("#FF6666"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_set_invert_if_negative_color.png">
     */
    setInvertIfNegativeColor(color: Color | number | (string & {})): ChartSeries;
    /**
     * Invert the color for negative values in a column/bar chart series.
     *
     * Bar and Column charts in Excel offer a series property called "Invert if
     * negative". This isn't available for other types of charts.
     *
     * The negative values are shown as a white solid fill with a black border.
     * To set the color of the negative part of the bar/column see
     * {@link ChartSeries#setInvertIfNegativeColor} below.
     *
     * # Examples
     *
     * A chart example demonstrating setting the "Invert if negative" property
     * for a chart series.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series and set the "Invert if negative" property.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$5").setInvertIfNegative());
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_set_invert_if_negative.png">
     */
    setInvertIfNegative(): ChartSeries;
    /**
     * Set the markers for a chart series.
     *
     * Set the markers and marker properties for a data series using a
     * {@link ChartMarker} instance. In general only Line, Scatter and Radar chart
     * support markers.
     *
     * # Parameters
     *
     * `marker`: A {@link ChartMarker} instance.
     *
     * # Examples
     *
     * An example of adding markers to a Line chart.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setMarker(new ChartMarker().setType("Square").setSize(10).setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FF0000")))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_marker.png">
     */
    setMarker(marker: ChartMarker): ChartSeries;
    /**
     * Add a name for a chart series.
     *
     * Set the name for the series. The name is displayed in the formula bar.
     * For non-Pie/Doughnut charts it is also displayed in the legend. The name
     * property is optional and if it isn’t supplied it will default to `Series
     * 1..n`. The name can be a simple string, a formula such as `Sheet1!$A$1`
     * or a tuple with a sheet name, row and column such as `('Sheet1', 0, 0)`.
     *
     * # Parameters
     *
     * - `range`: The range property which can be one of the following generic
     *   types:
     *    - A simple string title.
     *    - A string with an Excel like range formula such as `"Sheet1!$A$1"`.
     *    - A tuple that can be used to create the range programmatically using
     *      a sheet name and zero indexed row and column values like:
     *      `("Sheet1", 0, 0)` (this gives the same range as the previous
     *      string value).
     *
     * # Examples
     *
     * A chart example demonstrating setting the chart series name.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with a simple string name.
     * chart.pushSeries(new ChartSeries().setName("Year to date").setCategories("Sheet1!$A$2:$A$4").setValues("Sheet1!$B$2:$B$4"));
     *
     * // Add a data series using Excel formula syntax to describe the range/name.
     * chart.pushSeries(new ChartSeries().setName("Sheet1!$C$1").setCategories("Sheet1!$A$2:$A$4").setValues("Sheet1!$C$2:$C$4"));
     *
     * // Add another data series to the chart using the alternative tuple syntax
     * // to describe the range/name. This method is better when you need to create
     * // the ranges programmatically to match the data range in the worksheet.
     * chart.pushSeries(new ChartSeries().setName(["Sheet1", 0, 3]).setCategories(["Sheet1", 1, 0, 3, 0]).setValues(["Sheet1", 1, 3, 3, 3]));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 5, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_set_name.png">
     */
    setName(name: ChartRangeLike): ChartSeries;
    /**
     * Set the series overlap for a chart/bar chart.
     *
     * Set the overlap between series in a Bar/Column chart. The range is -100
     * <= overlap <= 100 and the default is 0.
     *
     * Note, In Excel this property is only available for Bar and Column charts
     * and also only needs to be applied to one of the data series of the
     * chart.
     *
     * # Parameters
     *
     * - `overlap`: Overlap percentage of columns in Bar/Column charts. The
     *   range is -100 <= overlap <= 100 and the default is 0.
     *
     * # Examples
     *
     * an example of setting the chart series gap and overlap. Note that it
     * only needs to be applied to one of the series in the chart.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Configure the data series and add a gap/overlap. Note that it only needs
     * // to be applied to one of the series in the chart.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$4").setOverlap(37).setGap(70));
     *
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$4"));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(1, 3, chart);
     *
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_set_overlap.png">
     */
    setOverlap(overlap: number): ChartSeries;
    /**
     * Set the colors for points in a chart series.
     *
     * As explained above, in the section on {@link ChartSeries#setPoints}, the
     * most common use case for point formatting is to set the formatting of
     * individual segments of Pie charts, or in particular to set the colors of
     * pie segments. For this simple use case the {@link ChartSeries#setPoints}
     * method can be overly verbose.
     *
     * As a syntactic shortcut the `setPointColors()` method allows you to
     * set the colors of chart points with a simpler interface.
     *
     * Compare the example below with the previous more general example which
     * both produce the same result.
     *
     * # Parameters
     *
     * `colors`: a slice of {@link Color} enum values or types that will convert
     * into {@link Color}.
     *
     * # Examples
     *
     * An example of setting the individual segment colors of a Pie chart.
     *
     * ```ts
     * const chart = Chart.newPie();
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3").setPointColors(["#FF000", "#FFC000", "#FFFF00"]));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_set_points.png">
     */
    setPointColors(colors: (Color | number | (string & {}))[]): ChartSeries;
    /**
     * Set the formatting and properties for points in a chart series.
     *
     * The meaning of "point" varies between chart types. For a Line chart a point
     * is a line segment; in a Column chart a point is a an individual bar; and in
     * a Pie chart a point is a pie segment.
     *
     * A point is represented by the {@link ChartPoint} class.
     *
     * Chart points are most commonly used for Pie and Doughnut charts to format
     * individual segments of the chart. In all other chart types the formatting
     * happens at the chart series level.
     *
     * # Parameters
     *
     * `points`: A slice of {@link ChartPoint} objects.
     *
     * # Examples
     *
     * An example of formatting the individual segments of a Pie chart.
     *
     * ```ts
     * // Some point object with formatting to use in the Pie chart.
     * const points = [new ChartPoint().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FF0000"))), new ChartPoint().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFC000"))), new ChartPoint().setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FFFF00")))];
     *
     * // Create a simple Pie chart.
     * const chart = Chart.newPie();
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3").setPoints(points));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_set_points.png">
     */
    setPoints(points: ChartPoint[]): ChartSeries;
    /**
     * Plot the chart series on the secondary axis.
     *
     * It is possible to add a secondary axis of the same type to a chart by
     * setting the `secondary_axis` property of the series. See [Chart Secondary
     * Axes](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/chart/index.html#secondary-axes)
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * A chart example demonstrating setting a secondary Y axis.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Configure a series that defaults to the primary axis.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Configure another series with a secondary axis.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$B$1:$B$6").setSecondaryAxis(true));
     *
     * // Add some axis labels.
     * chart.yAxis().setName("Y axis");
     * chart.y2Axis().setName("Y2 axis");
     *
     * // Move the legend to the bottom for clarity.
     * chart.legend().setPosition("Bottom");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChartWithOffset(0, 2, chart, 5, 5);
     *
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_set_secondary_axis.png">
     */
    setSecondaryAxis(enable: boolean): ChartSeries;
    /**
     * Set line type charts to smooth for a series.
     *
     * Line and Scatter charts can have a linear or smoothed line connecting
     * their data points. Some chart types such as `"ScatterSmooth"` have
     * smoothed series by default and some such as
     * `"ScatterStraight"` don't.
     *
     * The {@link ChartSeries#setSmooth} method can be used to turn on/off the
     * smooth property for a series.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. The default depends on the chart
     *   type.
     */
    setSmooth(enable: boolean): ChartSeries;
    /**
     * Set the trendline for a chart series.
     *
     * Excel allows you to add a trendline to a data series that represents the
     * trend or regression of the data using different types of fit. A
     * {@link ChartTrendline} class reference is used to represents the options of
     * Excel trendlines and can be added to a series via the
     * {@link ChartSeries#setTrendline} method.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/trendline_options.png">
     *
     * # Parameters
     *
     * `trendline`: A {@link ChartTrendline} reference.
     *
     * # Examples
     *
     * An example of adding a trendline to a chart data series. The options
     * used are shown in the image above.
     *
     * ```ts
     * const workbook = new Workbook();
     * const worksheet = workbook.addWorksheet();
     *
     * // Add some data for the chart.
     * worksheet.write(0, 0, 11.1);
     * worksheet.write(1, 0, 18.8);
     * worksheet.write(2, 0, 33.2);
     * worksheet.write(3, 0, 37.5);
     * worksheet.write(4, 0, 52.1);
     * worksheet.write(5, 0, 58.9);
     *
     * // Create a trendline.
     * const trendline = new ChartTrendline();
     * trendline.setType("Linear").displayEquation(true).displayRSquared(true);
     *
     * // Create a new chart.
     * const chart = new Chart("Line");
     *
     * // Add a data series with a trendline.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setTrendline(trendline));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     *
     * // Save the file.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_trendline_intro.png">
     */
    setTrendline(trendline: ChartTrendline): ChartSeries;
    /**
     * Add a values range to a chart series.
     *
     * All chart series in Excel must have a data range that defines the range
     * of values for the series. In Excel this is typically a range like
     * `"Sheet1!$B$1:$B$5"`.
     *
     * This is the most important property of a series and is the only
     * mandatory option for every chart object. This series values links the
     * chart with the worksheet data that it displays. The data range can be
     * set using a formula as shown in the first part of the example below or
     * using a list of values as shown in the second part.
     *
     * # Parameters
     *
     * - `range`: The range property which can be one of two generic types:
     *    - A string with an Excel like range formula such as
     *      `"Sheet1!$A$1:$A$3"`.
     *    - A tuple that can be used to create the range programmatically using
     *      a sheet name and zero indexed row and column values like:
     *      `("Sheet1", 0, 0, 2, 0)` (this gives the same range as the previous
     *      string value).
     *
     * # Examples
     *
     * A chart example demonstrating setting the chart series values.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Add another data series to the chart using the alternative tuple syntax
     * // to describe the range. This method is better when you need to create the
     * // ranges programmatically to match the data range in the worksheet.
     * chart.pushSeries(new ChartSeries().setValues(["Sheet1", 0, 1, 2, 1]));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 3, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_series_set_values.png">
     */
    setValues(range: ChartRangeLike): ChartSeries;
    /**
     * Set the horizontal error bars for a chart series.
     *
     * See {@link ChartSeries#setYErrorBars} above for a description of error
     * bars and their properties.
     *
     * Horizontal error bars can only be set in Excel for Scatter and Bar charts.
     *
     * # Parameters
     *
     * `error_bars`: A {@link ChartErrorBars} reference.
     */
    setXErrorBars(error_bars: ChartErrorBars): ChartSeries;
    /**
     * Set the vertical error bars for a chart series.
     *
     * Error bars on Excel charts allow you to show margins of error for a series
     * based on measures such as Standard Deviation, Standard Error, Fixed values,
     * Percentages or even custom defined ranges.
     *
     * The `ChartErrorBars` class represents the error bars for a chart series.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_error_bars_options.png">
     *
     * # Parameters
     *
     * `error_bars`: A {@link ChartErrorBars} reference.
     *
     * # Examples
     *
     * An example of adding error bars to a chart data series.
     *
     * ```ts
     * const chart = new Chart("Line");
     *
     * // Add a data series with error bars.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setYErrorBars(new ChartErrorBars().setType("StandardError").setFormat(new ChartLine().setColor("#FF0000"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_error_bars_intro.png">
     */
    setYErrorBars(error_bars: ChartErrorBars): ChartSeries;
}

/**
 * The `ChartSolidFill` class represents a the solid fill for a chart element.
 *
 * The {@link ChartSolidFill} class represents the formatting properties for the
 * solid fill of a Chart element. In Excel a solid fill is a single color fill
 * without a pattern or gradient.
 *
 * `ChartSolidFill` is a sub property of the {@link ChartFormat} class and is used
 * with the {@link ChartFormat#setSolidFill} method.
 *
 * It is used in conjunction with the {@link Chart} class.
 *
 * # Examples
 *
 * An example of setting a solid fill for a chart element.
 *
 * ```ts
 * const chart = new Chart("Column");
 *
 * // Add a data series with formatting.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FF9900").setTransparency(60))));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_solid_fill.png">
 */
export class ChartSolidFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartSolidFill;
    /**
     * Create a new `ChartSolidFill` object to represent a Chart solid fill.
     */
    constructor();
    /**
     * Set the color of a solid fill.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * An example of setting a solid fill color for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#B5A401"))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_solid_fill_set_color.png">
     */
    setColor(color: Color | number | (string & {})): ChartSolidFill;
    /**
     * Set the transparency of a solid fill.
     *
     * Set the transparency of a solid fill color for a Chart element. You must
     * also specify a fill color in order for the transparency to be applied.
     *
     * # Parameters
     *
     * - `transparency`: The color transparency in the range 0 <= transparency
     *   <= 100. The default value is 0.
     *
     * # Examples
     *
     * An example of setting a solid fill for a chart element.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series with formatting.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("#FF9900").setTransparency(60))));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_solid_fill.png">
     */
    setTransparency(transparency: number): ChartSolidFill;
}

/**
 * The `ChartTitle` class represents a chart title.
 *
 * It is used in conjunction with the {@link Chart} class.
 */
export class ChartTitle {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Set the font properties of a chart title.
     *
     * Set the font properties of a chart title using a {@link ChartFont}
     * reference. Example font properties that can be set are:
     *
     * - {@link ChartFont#setBold}
     * - {@link ChartFont#setItalic}
     * - {@link ChartFont#setName}
     * - {@link ChartFont#setSize}
     * - {@link ChartFont#setRotation}
     *
     * See {@link ChartFont} for full details.
     *
     * # Parameters
     *
     * `font`: A {@link ChartFont} class reference to represent the font
     * properties.
     *
     * # Examples
     *
     * An example of setting the font for a chart title.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6"));
     *
     * // Set the font.
     * chart.title().setName("Title").setFont(new ChartFont().setBold().setColor("#FF0000"));
     *
     * // Hide legend for clarity.
     * chart.legend().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_title_set_font.png">
     */
    setFont(font: ChartFont): ChartTitle;
    /**
     * Set the formatting properties for a chart title.
     *
     * Set the formatting properties for a chart title via a {@link ChartFormat}
     * object or a sub object that implements `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTitle;
    /**
     * Hide the chart title.
     *
     * By default Excel adds an automatic chart title to charts with a single
     * series and a user defined series name. The `setHidden()` method turns
     * this default title off.
     *
     * # Examples
     *
     * A simple chart example using the `wasm-xlsxwriter` library.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3").setName("Yearly results"));
     *
     * // Hide the default chart title.
     * chart.title().setHidden();
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     *  The output file is shown below. Note how there is a default title of
     * "Yearly results" in the `"=SERIES("Yearly results",,Sheet1!$A$1:$A$3,1)"`
     * formula in Excel but that it isn't displayed on the chart.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_title_set_hidden.png">
     */
    setHidden(): ChartTitle;
    /**
     * Set the manual position of the chart title.
     *
     * This method is used to simulate manual positioning of a chart title. See
     * {@link ChartLayout} for more details.
     *
     * Note, to position the title over the plot area of the chart you will
     * also need to set the {@link ChartTitle#setOverlay} property.
     *
     * # Parameters
     *
     * - `layout`: A {@link ChartLayout} class reference.
     */
    setLayout(layout: ChartLayout): ChartTitle;
    /**
     * Add a title for a chart.
     *
     * Set the name (title) for the chart. The name is displayed above the
     * chart.
     *
     * The name can be a simple string, a formula such as `Sheet1!$A$1` or a
     * tuple with a sheet name, row and column such as `('Sheet1', 0, 0)`.
     *
     * # Parameters
     *
     * - `range`: The range property which can be one of the following generic
     *   types:
     *    - A simple string title.
     *    - A string with an Excel like range formula such as `"Sheet1!$A$1"`.
     *    - A tuple that can be used to create the range programmatically using
     *      a sheet name and zero indexed row and column values like:
     *      `("Sheet1", 0, 0)` (this gives the same range as the previous
     *      string value).
     *
     * # Examples
     *
     * A chart example demonstrating setting the chart title.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Set the chart title.
     * chart.title().setName("This is the chart title");
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_title_set_name.png">
     */
    setName(name: ChartRangeLike): ChartTitle;
    /**
     * Set the chart title as overlaid on the chart.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setOverlay(enable: boolean): ChartTitle;
}

/**
 * The `ChartTrendline` class represents a trendline for a chart series.
 *
 * Excel allows you to add a trendline to a data series that represents the
 * trend or regression of the data using different types of fit. The
 * `ChartTrendline` class represents the options of Excel trendlines and can
 * be added to a series via the {@link ChartSeries#setTrendline} method.
 *
 * <img src="https://rustxlsxwriter.github.io/images/trendline_options.png">
 *
 * # Examples
 *
 * An example of adding a trendline to a chart data series. The options used
 * are shown in the image above.
 *
 * ```ts
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * // Add some data for the chart.
 * worksheet.write(0, 0, 11.1);
 * worksheet.write(1, 0, 18.8);
 * worksheet.write(2, 0, 33.2);
 * worksheet.write(3, 0, 37.5);
 * worksheet.write(4, 0, 52.1);
 * worksheet.write(5, 0, 58.9);
 *
 * // Create a trendline.
 * const trendline = new ChartTrendline();
 * trendline.setType("Linear").displayEquation(true).displayRSquared(true);
 *
 * // Create a new chart.
 * const chart = new Chart("Line");
 *
 * // Add a data series with a trendline.
 * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setTrendline(trendline));
 *
 * // Add the chart to the worksheet.
 * worksheet.insertChart(0, 2, chart);
 *
 * // Save the file.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/chart_trendline_intro.png">
 */
export class ChartTrendline {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ChartTrendline;
    /**
     * Delete/hide the trendline name from the chart legend.
     *
     * The `deleteFromLegend()` method deletes/hides the trendline name from
     * the chart legend. This is often desirable since the trendlines are
     * generally obvious relative to their series and their names can clutter
     * the chart legend.
     *
     * See also the {@link ChartSeries#deleteFromLegend} and the
     * {@link ChartLegend#deleteEntries} methods.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * An example of adding a trendline to a chart data series. This
     * demonstrates deleting/hiding the trendline name from the chart legend.
     *
     * ```ts
     * // Create a trendline.
     * const trendline = new ChartTrendline();
     * trendline.setType("Linear").deleteFromLegend(true);
     *
     * // Create a new chart.
     * const chart = new Chart("Line");
     *
     * // Add a data series with a trendline.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setTrendline(trendline));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_trendline_delete_from_legend.png">
     *
     * The default display without deleting the name from the legend would look
     * like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_trendline_delete_from_legend2.png">
     */
    deleteFromLegend(enable: boolean): ChartTrendline;
    /**
     * Display the trendline equation for a chart trendline.
     *
     * Note, the equation is calculated by Excel at runtime. It isn't
     * calculated by `wasm-xlsxwriter` or stored in the Excel file format.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    displayEquation(enable: boolean): ChartTrendline;
    /**
     * Display the R-squared value for a chart trendline.
     *
     * Display the R-squared [coefficient of determination] for the trendline
     * as an indicator of how accurate the fit is.
     *
     * Note, the R-squared value is calculated by Excel at runtime. It isn't
     * calculated by `wasm-xlsxwriter` or stored in the Excel file format.
     *
     * [coefficient of determination]:
     *     https://en.wikipedia.org/wiki/Coefficient_of_determination
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    displayRSquared(enable: boolean): ChartTrendline;
    /**
     * Create a new `ChartTrendline` object to represent a Chart series trendline.
     */
    constructor();
    /**
     * Set the backward period for a chart trendline.
     *
     * Extend the trendline backward by a multiplier of the default length.
     *
     * # Parameters
     *
     * - `period`: The backward period value.
     */
    setBackwardPeriod(period: number): ChartTrendline;
    /**
     * Set the formatting properties for a chart trendline.
     *
     * Set the formatting properties for a chart trendline via a
     * {@link ChartFormat} object or a sub object that implements
     * `IntoChartFormat`.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     * - `set_no_border`: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of adding a trendline to a chart data series with formatting.
     *
     * ```ts
     * // Create a trendline.
     * const trendline = new ChartTrendline();
     * trendline.setType("Linear").setFormat(new ChartLine().setColor("Red").setWidth(1).setDashType("LongDash"));
     *
     * // Create a new chart.
     * const chart = new Chart("Line");
     *
     * // Add a data series with a trendline.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setTrendline(trendline));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_trendline_set_format.png">
     */
    setFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTrendline;
    /**
     * Set the forward period for a chart trendline.
     *
     * Extend the trendline forward by a multiplier of the default length.
     *
     * # Parameters
     *
     * - `period`: The forward period value.
     */
    setForwardPeriod(period: number): ChartTrendline;
    /**
     * Set the Y-axis intercept for a chart trendline.
     *
     * Set the point where the trendline will intercept the Y-axis.
     *
     * # Parameters
     *
     * - `intercept`: The intercept with the Y-axis.
     */
    setIntercept(intercept: number): ChartTrendline;
    /**
     * Set the font properties of a chart trendline label.
     *
     * Set the font properties of a chart trendline label using a {@link ChartFont}
     * reference. The label is displayed when you use the
     * {@link ChartTrendline#displayEquation} or
     * {@link ChartTrendline#displayRSquared} methods.
     *
     * Example font properties that can be set are:
     *
     * - {@link ChartFont#setBold}
     * - {@link ChartFont#setItalic}
     * - {@link ChartFont#setName}
     * - {@link ChartFont#setSize}
     * - {@link ChartFont#setRotation}
     *
     * See {@link ChartFont} for full details.
     *
     * # Parameters
     *
     * `font`: A {@link ChartFont} class reference to represent the font
     * properties.
     */
    setLabelFont(font: ChartFont): ChartTrendline;
    /**
     * Set the formatting properties for a chart trendline label.
     *
     * Set the formatting properties for a chart trendline label via a
     * {@link ChartFormat} object or a sub object that implements
     * `IntoChartFormat`. The label is displayed when you use the
     * {@link ChartTrendline#displayEquation} or
     * {@link ChartTrendline#displayRSquared} methods.
     *
     * The formatting that can be applied via a {@link ChartFormat} object are:
     *
     * - {@link ChartFormat#setSolidFill}: Set the {@link ChartSolidFill} properties.
     * - {@link ChartFormat#setPatternFill}: Set the {@link ChartPatternFill} properties.
     * - {@link ChartFormat#setGradientFill}: Set the {@link ChartGradientFill} properties.
     * - {@link ChartFormat#setNoFill}: Turn off the fill for the chart object.
     * - {@link ChartFormat#setLine}: Set the {@link ChartLine} properties.
     * - {@link ChartFormat#setBorder}: Set the {@link ChartBorder} properties.
     *   A synonym for {@link ChartLine} depending on context.
     * - {@link ChartFormat#setNoLine}: Turn off the line for the chart object.
     * - {@link ChartFormat#setNoBorder}: Turn off the border for the chart object.
     *
     * # Parameters
     *
     * `format`: A {@link ChartFormat} class reference or a sub object that will
     * convert into a `ChartFormat` instance. See the docs for
     * `IntoChartFormat` for details.
     *
     * # Examples
     *
     * An example of adding a trendline to a chart data series and adding
     * formatting to the trendline data label.
     *
     * ```ts
     * // Create a trendline.
     * const trendline = new ChartTrendline();
     * trendline.setType("Linear").displayEquation(true).setLabelFormat(new ChartFormat().setSolidFill(new ChartSolidFill().setColor("Yellow")).setBorder(new ChartLine().setColor("Red")));
     *
     * // Create a new chart.
     * const chart = new Chart("Line");
     *
     * // Add a data series with a trendline.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setTrendline(trendline));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_trendline_set_label_format.png">
     */
    setLabelFormat(format: ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill): ChartTrendline;
    /**
     * Set the name for a chart trendline.
     *
     * Set a custom name for a the trendline when it is displayed in the chart
     * legend.
     *
     * # Parameters
     *
     * - `name`: The custom string to name the trendline in the chart legend.
     *
     * # Examples
     *
     * An example of adding a trendline to a chart data series with a custom
     * name.
     *
     * ```ts
     * // Create a trendline.
     * const trendline = new ChartTrendline();
     * trendline.setType("Linear").setName("My trend name");
     *
     * // Create a new chart.
     * const chart = new Chart("Line");
     *
     * // Add a data series with a trendline.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setTrendline(trendline));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_trendline_set_name.png">
     */
    setName(name: string): ChartTrendline;
    /**
     * Set the type of the Chart series trendlines.
     *
     * Set the trendline type to one of the Excel allowable types represented
     * by the {@link ChartTrendlineType} enum.
     *
     * <img src="https://rustxlsxwriter.github.io/images/trendline_types.png">
     *
     * # Parameters
     *
     * - `trend`: A {@link ChartTrendlineType} enum reference.
     *
     * # Examples
     *
     * An example of adding a trendline to a chart data series. Demonstrates
     * setting the polynomial trendline type.
     *
     * ```ts
     * // Create a trendline.
     * const trendline = new ChartTrendline();
     * trendline.setType({ Polynomial: 3 }).displayEquation(true);
     *
     * // Create a new chart.
     * const chart = new Chart("Line");
     *
     * // Add a data series with a trendline.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$6").setTrendline(trendline));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/chart_trendline_set_type.png">
     */
    setType(trend: ChartTrendlineType): ChartTrendline;
}

/**
 * The `ConditionalFormat2ColorScale` class represents a 2 Color Scale
 * conditional format.
 *
 * `ConditionalFormat2ColorScale` is used to represent a Cell style conditional
 * format in Excel. A 2 Color Scale Cell conditional format shows a per cell
 * color gradient from the minimum value to the maximum value.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_2color_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding a 2 color scale type conditional formatting to a worksheet.
 * Note, the colors in the fifth example (yellow to green) are the default
 * colors and could be omitted.
 *
 * ```ts
 * // Write 2 color scale formats with standard Excel colors.
 * let conditionalFormat = new ConditionalFormat2ColorScale().setMinimumColor("F8696B").setMaximumColor("FCFCFF");
 *
 * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat2ColorScale().setMinimumColor("FCFCFF").setMaximumColor("F8696B");
 *
 * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat2ColorScale().setMinimumColor("FCFCFF").setMaximumColor("63BE7B");
 *
 * worksheet.addConditionalFormat(2, 5, 11, 5, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat2ColorScale().setMinimumColor("63BE7B").setMaximumColor("FCFCFF");
 *
 * worksheet.addConditionalFormat(2, 7, 11, 7, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat2ColorScale().setMinimumColor("FFEF9C").setMaximumColor("63BE7B");
 *
 * worksheet.addConditionalFormat(2, 9, 11, 9, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat2ColorScale().setMinimumColor("63BE7B").setMaximumColor("FFEF9C");
 *
 * worksheet.addConditionalFormat(2, 11, 11, 11, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_2color_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_2color.png">
 */
export class ConditionalFormat2ColorScale {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormat2ColorScale;
    /**
     * Create a new Cell conditional format object.
     */
    constructor();
    /**
     * Set the color of the maximum in the 2 color scale.
     *
     * Set the maximum color value for a 2 color scale type of conditional
     * format. By default the maximum color is `#63BE7B` (green).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setMaximumColor(color: Color | number | (string & {})): ConditionalFormat2ColorScale;
    /**
     * Set the type and value of the maximum in the 2 color scale.
     *
     * Set the maximum type (number, percent, formula or percentile) and value
     * for a 2 color scale type of conditional format. By default the maximum
     * is the highest value in the conditional formatting range.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     */
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat2ColorScale;
    /**
     * Set the color of the minimum in the 2 color scale.
     *
     * Set the minimum color value for a 2 color scale type of conditional
     * format. By default the minimum color is `#FFEF9C` (yellow).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * Example of adding a 2 color scale type conditional formatting to a worksheet
     * with user defined minimum and maximum colors.
     *
     * ```ts
     * // Write a 2 color scale formats with standard Excel colors.
     * let conditionalFormat = new ConditionalFormat2ColorScale();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a 2 color scale formats with user defined colors. This reverses the
     * // default colors.
     * conditionalFormat = new ConditionalFormat2ColorScale().setMinimumColor("63BE7B").setMaximumColor("FFEF9C");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_2color_set_color.png">
     */
    setMinimumColor(color: Color | number | (string & {})): ConditionalFormat2ColorScale;
    /**
     * Set the type and value of the minimum in the 2 color scale.
     *
     * Set the minimum type (number, percent, formula or percentile) and value
     * for a 2 color scale type of conditional format. By default the minimum
     * is the lowest value in the conditional formatting range.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     *
     * # Examples
     *
     * Example of adding a 2 color scale type conditional formatting to a worksheet
     * with user defined minimum and maximum values.
     *
     * ```ts
     * // Write a 2 color scale formats with standard Excel colors. The conditional
     * // format is applied from the lowest to the highest value.
     * let conditionalFormat = new ConditionalFormat2ColorScale();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a 2 color scale formats with standard Excel colors but a user
     * // defined range. Values <= 3 will be shown with the minimum color while
     * // values >= 7 will be shown with the maximum color.
     * conditionalFormat = new ConditionalFormat2ColorScale().setMinimum("Number", 3).setMaximum("Number", 7);
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_2color_set_minimum.png">
     */
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat2ColorScale;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormat2ColorScale;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormat2ColorScale;
}

/**
 * The `ConditionalFormat3ColorScale` class represents a 3 Color Scale
 * conditional format.
 *
 * `ConditionalFormat3ColorScale` is used to represent a Cell style conditional
 * format in Excel. A 3 Color Scale Cell conditional format shows a per cell
 * color gradient from the minimum value to the maximum value.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_3color_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding 3 color scale type conditional formatting to a worksheet.
 * Note, the colors in the first example (red to yellow to green) are the
 * default colors and could be omitted.
 *
 * ```ts
 * // Write 3 color scale formats with standard Excel colors.
 * let conditionalFormat = new ConditionalFormat3ColorScale().setMinimumColor("F8696B").setMidpointColor("FFEB84").setMaximumColor("63BE7B");
 *
 * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat3ColorScale().setMinimumColor("63BE7B").setMidpointColor("FFEB84").setMaximumColor("F8696B");
 *
 * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat3ColorScale().setMinimumColor("F8696B").setMidpointColor("FCFCFF").setMaximumColor("63BE7B");
 *
 * worksheet.addConditionalFormat(2, 5, 11, 5, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat3ColorScale().setMinimumColor("63BE7B").setMidpointColor("FCFCFF").setMaximumColor("F8696B");
 *
 * worksheet.addConditionalFormat(2, 7, 11, 7, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat3ColorScale().setMinimumColor("F8696B").setMidpointColor("FCFCFF").setMaximumColor("5A8AC6");
 *
 * worksheet.addConditionalFormat(2, 9, 11, 9, conditionalFormat);
 *
 * conditionalFormat = new ConditionalFormat3ColorScale().setMinimumColor("5A8AC6").setMidpointColor("FCFCFF").setMaximumColor("F8696B");
 *
 * worksheet.addConditionalFormat(2, 11, 11, 11, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_3color_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_3color.png">
 */
export class ConditionalFormat3ColorScale {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormat3ColorScale;
    /**
     * Create a new Cell conditional format object.
     */
    constructor();
    /**
     * Set the color of the maximum in the 3 color scale.
     *
     * Set the maximum color value for a 3 color scale type of conditional
     * format. By default the maximum color is `#63BE7B` (green).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setMaximumColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    /**
     * Set the type and value of the maximum in the 3 color scale.
     *
     * Set the maximum type (number, percent, formula or percentile) and value
     * for a 3 color scale type of conditional format. By default the maximum
     * is the highest value in the conditional formatting range.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     */
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    /**
     * Set the color of the midpoint in the 3 color scale.
     *
     * Set the midpoint color value for a 3 color scale type of conditional
     * format. By default the midpoint color is `#FFEB84` (Yellow).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setMidpointColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    /**
     * Set the type and value of the midpoint in the 3 color scale.
     *
     * Set the midpoint type (number, percent, formula or percentile) and value
     * for a 3 color scale type of conditional format. By default the midpoint
     * is set as 50 percentile.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     */
    setMidpoint(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    /**
     * Set the color of the minimum in the 3 color scale.
     *
     * Set the minimum color value for a 3 color scale type of conditional
     * format. By default the minimum color is `#FCFCFF` (white).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * Example of adding 3 color scale type conditional formatting to a worksheet
     * with user defined minimum, midpoint and maximum colors.
     *
     * ```ts
     * // Write a 3 color scale formats with standard Excel colors.
     * let conditionalFormat = new ConditionalFormat3ColorScale();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a 3 color scale formats with user defined colors. This reverses the
     * // default colors.
     * conditionalFormat = new ConditionalFormat3ColorScale().setMinimumColor("63BE7B").setMidpointColor("FFEB84").setMaximumColor("F8696B");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_3color_set_color.png">
     */
    setMinimumColor(color: Color | number | (string & {})): ConditionalFormat3ColorScale;
    /**
     * Set the type and value of the minimum in the 3 color scale.
     *
     * Set the minimum type (number, percent, formula or percentile) and value
     * for a 3 color scale type of conditional format. By default the minimum
     * is the lowest value in the conditional formatting range.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     *
     * # Examples
     *
     * Example of adding 3 color scale type conditional formatting to a worksheet
     * with user defined minimum and maximum values.
     *
     * ```ts
     * // Write a 3 color scale formats with standard Excel colors. The conditional
     * // format is applied from the lowest to the highest value.
     * let conditionalFormat = new ConditionalFormat3ColorScale();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a 3 color scale formats with standard Excel colors but a user
     * // defined range. Values <= 3 will be shown with the minimum color while
     * // values >= 7 will be shown with the maximum color.
     * conditionalFormat = new ConditionalFormat3ColorScale().setMinimum("Number", 3).setMaximum("Number", 7);
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_3color_set_minimum.png">
     */
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormat3ColorScale;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormat3ColorScale;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormat3ColorScale;
}

/**
 * The `ConditionalFormatAverage` class represents an Average/Standard
 * Deviation style conditional format.
 *
 * `ConditionalFormatAverage` is used to represent a Average or Standard Deviation style
 * conditional format in Excel.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_average_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of how to add Average conditional formatting to a worksheet. Above
 * average values are in light red. Below average values are in light green.
 *
 * ```ts
 * // Write a conditional format. The default criteria is Above Average.
 * let conditionalFormat = new ConditionalFormatAverage().setFormat(format1);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 *
 * // Write another conditional format over the same range.
 * conditionalFormat = new ConditionalFormatAverage().setRule("BelowAverage").setFormat(format2);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_average_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_average.png">
 */
export class ConditionalFormatAverage {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatAverage;
    /**
     * Create a new Average conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatAverage;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatAverage;
    /**
     * Set the rule for the Average conditional format such as above or below
     * average or standard deviation ranges.
     *
     * # Parameters
     *
     * - `rule`: A {@link ConditionalFormatAverageRule} enum value.
     */
    setRule(criteria: ConditionalFormatAverageRule): ConditionalFormatAverage;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatAverage;
}

/**
 * The `ConditionalFormatBlank` class represents a Blank/Non-blank conditional
 * format.
 *
 * `ConditionalFormatBlank` is used to represent a Blank or Non-blank style
 * conditional format in Excel. A Blank conditional format highlights blank
 * values in a range while the inverted version highlights non-blanks values.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_blank_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of how to add a blank/non-blank conditional formatting to a
 * worksheet. Blank values are in light red. Non-blank values are in light
 * green. Note, that we invert the Blank rule to get Non-blank values.
 *
 * ```ts
 * // Write a conditional format over a range.
 * let conditionalFormat = new ConditionalFormatBlank().setFormat(format1);
 *
 * worksheet.addConditionalFormat(0, 0, 11, 0, conditionalFormat);
 *
 * // Invert the blank conditional format to show non-blank values.
 * conditionalFormat = new ConditionalFormatBlank().invert().setFormat(format2);
 *
 * worksheet.addConditionalFormat(0, 0, 11, 0, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_blank_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_blank.png">
 */
export class ConditionalFormatBlank {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatBlank;
    /**
     * Invert the functionality of the conditional format to get Non-blank
     * values instead of Blank values.
     *
     * See the example above.
     */
    invert(): ConditionalFormatBlank;
    /**
     * Create a new Blank conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatBlank;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatBlank;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatBlank;
}

/**
 * The `ConditionalFormatCell` class represents a Cell conditional format.
 *
 * `ConditionalFormatCell` is used to represent a Cell style conditional format
 * in Excel. Cell conditional formats use simple equalities such as "equal to"
 * or "greater than" or "between".
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_cell_intro.png">
 *
 * For more information see [Working with Conditional Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding a cell type conditional formatting to a worksheet. Cells
 * with values >= 50 are in light red. Values < 50 are in light green.
 *
 * ```ts
 * // Write a conditional format over a range.
 * let conditionalFormat = new ConditionalFormatCell().setRule({ GreaterThanOrEqualTo: 50 }).setFormat(format1);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 *
 * // Write another conditional format over the same range.
 * conditionalFormat = new ConditionalFormatCell().setRule({ LessThan: 50 }).setFormat(format2);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_cell1_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_cell1.png">
 *
 * Example of adding a cell type conditional formatting to a worksheet. Values
 * between 30 and 70 are highlighted in light red. Values outside that range
 * are in light green.
 *
 * ```ts
 * // Write a conditional format over a range.
 * let conditionalFormat = new ConditionalFormatCell().setRule({ Between: [30, 70] }).setFormat(format1);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 *
 * // Write another conditional format over the same range.
 * conditionalFormat = new ConditionalFormatCell().setRule({ NotBetween: [30, 70] }).setFormat(format2);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_cell2_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_cell2.png">
 */
export class ConditionalFormatCell {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatCell;
    /**
     * Create a new Cell conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatCell;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatCell;
    /**
     * Set the Cell conditional format rule.
     *
     * The conditional format rules for `ConditionalFormatCell` are equalities
     * such as  `=`, `!=`, `>`, `<`, `>=`, `<=`, `between` or `not between`.
     * These are defined in an {@link ConditionalFormatCellRule} enum instance
     * along with the value that the equality refers to. This
     * {@link ConditionalFormatValue} value can be a string, number, date, time or
     * range formula.
     *
     * # Parameters
     *
     * - `rule`: A {@link ConditionalFormatCellRule} enum value.
     *
     * # Examples
     *
     * Example of adding a cell type conditional formatting to a worksheet.
     * Cells with values >= 50 are in light green.
     *
     * ```ts
     * // Write a conditional format over a range.
     * const conditionalFormat = new ConditionalFormatCell().setRule({ GreaterThanOrEqualTo: 50 }).setFormat(format);
     *
     * worksheet.addConditionalFormat(0, 0, 9, 0, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_cell_set_value.png">
     *
     * Example of adding a cell type conditional formatting to a worksheet.
     * Values between 40 and 60 are highlighted in light green.
     *
     * ```ts
     * // Write a conditional format over a range.
     * const conditionalFormat = new ConditionalFormatCell().setRule({ Between: [40, 60] }).setFormat(format);
     *
     * worksheet.addConditionalFormat(0, 0, 9, 0, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_cell_set_minimum.png">
     */
    setRule(rule: ConditionalFormatCellRule): ConditionalFormatCell;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatCell;
}

/**
 * The `ConditionalFormatCustomIcon` class represents an icon in an Icon Set
 * style conditional format.
 *
 * The `ConditionalFormatCustomIcon` class is create user defined icons for a
 * {@link ConditionalFormatIconSet} conditional format.
 *
 * # Examples
 *
 * Example of adding icon style conditional formatting to a worksheet. In the
 * second example the default rules are changed.
 *
 * ```ts
 * // Three Traffic lights with default rules.
 * let conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights");
 *
 * worksheet.addConditionalFormat(1, 1, 1, 3, conditionalFormat);
 *
 * // Create some user defined rules. The number of rules (3-5) must match the
 * // number of symbols in the icon type and the first rule should always be
 * // "0%" (this is the default in Excel).
 * const icons = [new ConditionalFormatCustomIcon().setRule("Percent", 0), new ConditionalFormatCustomIcon().setRule("Percentile", 50), new ConditionalFormatCustomIcon().setRule("Percentile", 90)];
 *
 * // Three Traffic lights with user defined rules.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights").setIcons(icons);
 *
 * worksheet.addConditionalFormat(2, 1, 2, 3, conditionalFormat);
 * ```
 *
 * The default rules in the output file look like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_icon_set_icons1.png">
 *
 * The user defined rules in the output file look like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_icon_set_icons2.png">
 */
export class ConditionalFormatCustomIcon {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatCustomIcon;
    /**
     * Create a new Custom Icon object for an Icon Set style conditional
     * format.
     */
    constructor();
    /**
     * Set the rule to be "greater than" instead of the Excel default of
     * "greater than or equal to".
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setGreaterThan(enable: boolean): ConditionalFormatCustomIcon;
    /**
     * Set a custom icon type.
     *
     * In Excel you can specify a custom icon for one of more icons in the
     * default set using the following dialog:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_icon_custom_dialog.png">
     *
     * In `wasm-xlsxwriter` you can emulate this by using the `setIconType()`
     * API to specify the {@link ConditionalFormatIconType} and index to the icon
     * within the icon type. For example the following are the
     * `"FiveBoxes"` icons:
     *
     * <img src="https://rustxlsxwriter.github.io/images/icons_five_boxes.png">
     *
     * So to use the fully filled box icon we would use index 4, see the
     * example below.
     *
     * # Parameters
     *
     * - `icon_type`: A {@link ConditionalFormatIconType} enum value.
     * - `index`: Index to the icon within the type. See the indexes shown in
     *   the images for {@link ConditionalFormatIconType}.
     *
     * # Examples
     *
     * Example of adding icon style conditional formatting to a worksheet. In the
     * second example the default icons are changed.
     *
     * ```ts
     * // Three Traffic lights with default icons.
     * let conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights");
     *
     * worksheet.addConditionalFormat(1, 1, 1, 3, conditionalFormat);
     *
     * // Create some custom icons. Note, it is also required to set the default rules.
     * const icons = [new ConditionalFormatCustomIcon().setRule("Percent", 0), new ConditionalFormatCustomIcon().setRule("Percent", 33).setIconType("FourHistograms", 0), new ConditionalFormatCustomIcon().setRule("Percent", 67).setIconType("FiveBoxes", 4)];
     *
     * // Three Traffic lights with user defined icons.
     * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights").setIcons(icons);
     *
     * worksheet.addConditionalFormat(2, 1, 2, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_icon_set_custom.png">
     */
    setIconType(icon_type: ConditionalFormatIconType, index: number): ConditionalFormatCustomIcon;
    /**
     * Turn off the icon in the cell.
     *
     * This is a variant of a custom icon setting:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_icon_custom_dialog.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setNoIcon(enable: boolean): ConditionalFormatCustomIcon;
    /**
     * Set the rule for the custom icon.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     */
    setRule(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatCustomIcon;
}

/**
 * The `ConditionalFormatDataBar` class represents a Data Bar conditional
 * format.
 *
 * `ConditionalFormatDataBar` is used to represent a Cell style conditional
 * format in Excel. A Data Bar Cell conditional format shows a per cell color
 * gradient from the minimum value to the maximum value.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_intro.png">
 *
 * The options that can be applied to a data bar conditional format in Excel
 * are shown in the image below.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_intro2.png">
 *
 * The methods to replicate these options are explained in the following
 * documentation.
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding data bar type conditional formatting to a worksheet.
 *
 * ```ts
 * // Write a standard Excel data bar.
 * let conditionalFormat = new ConditionalFormatDataBar();
 *
 * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
 *
 * // Write a standard Excel data bar with negative data
 * conditionalFormat = new ConditionalFormatDataBar();
 *
 * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
 *
 * // Write a data bar with a user defined fill color.
 * conditionalFormat = new ConditionalFormatDataBar().setFillColor("009933");
 *
 * worksheet.addConditionalFormat(2, 5, 11, 5, conditionalFormat);
 *
 * // Write a data bar with the direction changed.
 * conditionalFormat = new ConditionalFormatDataBar().setDirection("RightToLeft");
 *
 * worksheet.addConditionalFormat(2, 7, 11, 7, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_databar.png">
 */
export class ConditionalFormatDataBar {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDataBar;
    /**
     * Create a new Cell conditional format object.
     */
    constructor();
    /**
     * Set the color of the axis in the data bar.
     *
     * Set the axis color for a data bar conditional format. By default the
     * axis color is `#000000` (black).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet with
     * a user defined axis color.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with a user defined axis color.
     * conditionalFormat = new ConditionalFormatDataBar().setAxisColor("FF0000");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_axis_color.png">
     */
    setAxisColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * Set the position of the axis in a data bar.
     *
     * The position can be set to midpoint or turned off.
     *
     * # Parameters
     *
     * - `position`: A {@link ConditionalFormatDataBarAxisPosition} enum value.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * with different axis positions.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with a midpoint axis.
     * conditionalFormat = new ConditionalFormatDataBar().setAxisPosition("Midpoint");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     *
     * // Write a standard Excel data bar with negative data
     * conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 5, 11, 5, conditionalFormat);
     *
     * // Write a data bar without an axis.
     * conditionalFormat = new ConditionalFormatDataBar().setAxisPosition("None");
     *
     * worksheet.addConditionalFormat(2, 7, 11, 7, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_axis_position.png">
     */
    setAxisPosition(position: ConditionalFormatDataBarAxisPosition): ConditionalFormatDataBar;
    /**
     * Hide the values and only show the data bars.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet with
     * the bar only and with the data hidden.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with the data hidden and bars shown only.
     * conditionalFormat = new ConditionalFormatDataBar().setBarOnly(true);
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_bar_only.png">
     */
    setBarOnly(enable: boolean): ConditionalFormatDataBar;
    /**
     * Set the color of the border in the data bar.
     *
     * Set the border color for a data bar conditional format. By default the
     * border is the same color as the data bar: `#638EC6` (blue).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * with user defined border color.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with a user defined border color.
     * conditionalFormat = new ConditionalFormatDataBar().setBorderColor("FF0000");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_border_color.png">
     */
    setBorderColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * Turn off the border for a data bar conditional format.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * without a border.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar without a border.
     * conditionalFormat = new ConditionalFormatDataBar().setBorderOff(true);
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_border_off.png">
     */
    setBorderOff(enable: boolean): ConditionalFormatDataBar;
    /**
     * Set the direction of the data bar conditional format.
     *
     * Set the data bar conditional format direction to "Right to left", "Left
     * to right" or "Context" (the default).
     *
     * # Parameters
     *
     * - `direction`: A {@link ConditionalFormatDataBarDirection} enum value.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * without a border
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with the direction changed.
     * conditionalFormat = new ConditionalFormatDataBar().setDirection("RightToLeft");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_direction.png">
     */
    setDirection(direction: ConditionalFormatDataBarDirection): ConditionalFormatDataBar;
    /**
     * Set the color of the fill in the data bar.
     *
     * Set the fill color for a data bar conditional format. By default the
     * data bar color is `#638EC6` (blue).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * with user defined fill color.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with a user defined fill color.
     * conditionalFormat = new ConditionalFormatDataBar().setFillColor("009933");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_fill_color.png">
     */
    setFillColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * Set the type and value of the maximum in the data bar.
     *
     * Set the maximum type (number, percent, formula or percentile) and value
     * for a data bar conditional format. By default the maximum is set
     * automatically.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     */
    setMaximum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatDataBar;
    /**
     * Set the type and value of the minimum in the data bar.
     *
     * Set the minimum type (number, percent, formula or percentile) and value
     * for a data bar conditional format. By default the minimum is set
     * automatically.
     *
     * # Parameters
     *
     * - `rule_type`: A {@link ConditionalFormatType} enum value.
     * - `value`: Any type that can convert into a {@link ConditionalFormatValue}
     *   such as numbers, dates, times and formula ranges. String values are
     *   ignored in this type of conditional format.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * with user defined minimum and maximum values.
     *
     * ```ts
     * // Write a standard Excel data bar. The conditional format is applied over
     * // the full range of values from minimum to maximum.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar a user defined range. Values <= 3 are shown with zero
     * // bar width while values >= 7 are shown with the maximum bar width.
     * conditionalFormat = new ConditionalFormatDataBar().setMinimum("Number", 3).setMaximum("Number", 7);
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_minimum.png">
     */
    setMinimum(rule_type: ConditionalFormatType, value: ConditionalFormatValue): ConditionalFormatDataBar;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatDataBar;
    /**
     * Set the color of the border for negative values in the data bar.
     *
     * Set the border color for negative values in a data bar conditional
     * format. By default the border is the same color as the data bar:
     * is `#FF0000` (red).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet with
     * user defined negative border color.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with a user defined negative border color.
     * conditionalFormat = new ConditionalFormatDataBar().setNegativeBorderColor("000000");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_negative_border_color.png">
     */
    setNegativeBorderColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * Set the color of the fill for negative values in the data bar.
     *
     * Set the fill color for negative values in a data bar conditional format.
     * By default the negative data bar color is `#FF0000` (red).
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * with user defined negative fill color.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with a user defined negative fill color.
     * conditionalFormat = new ConditionalFormatDataBar().setNegativeFillColor("009933");
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_negative_fill_color.png">
     */
    setNegativeFillColor(color: Color | number | (string & {})): ConditionalFormatDataBar;
    /**
     * Set the data bar fill to solid.
     *
     * By default Excel uses a gradient fill for data bar conditional formats.
     * This option can be used to turn on a solid fill.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of adding a data bar type conditional formatting to a worksheet
     * with a solid (non-gradient) style bar.
     *
     * ```ts
     * // Write a standard Excel data bar.
     * let conditionalFormat = new ConditionalFormatDataBar();
     *
     * worksheet.addConditionalFormat(2, 1, 11, 1, conditionalFormat);
     *
     * // Write a data bar with a solid fill.
     * conditionalFormat = new ConditionalFormatDataBar().setSolidFill(true);
     *
     * worksheet.addConditionalFormat(2, 3, 11, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_databar_set_solid_fill.png">
     */
    setSolidFill(enable: boolean): ConditionalFormatDataBar;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatDataBar;
}

/**
 * The `ConditionalFormatDate` class represents a Dates Occurring style
 * conditional format.
 *
 * `ConditionalFormatDate` is used to represent a Dates Occurring style
 * conditional format in Excel. This is used to identify dates in ranges like
 * "Last Week" or "Last Month".
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_date_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding a Dates Occurring type conditional formatting to a
 * worksheet. Note, the rules in this example such as "Last month", "This
 * month" and "Next month" are applied to the sample dates which by default are
 * for November 2023. Changes the dates to some range closer to the time you
 * run the example.
 *
 * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.ConditionalFormatDate.html).
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_date_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_date.png">
 */
export class ConditionalFormatDate {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDate;
    /**
     * Create a new Date conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatDate;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatDate;
    /**
     * Set the rule for the Dates Occurring  conditional format rule such
     * "Today" or "Last Week".
     *
     * # Parameters
     *
     * - `rule`: A {@link ConditionalFormatDateRule} enum value.
     */
    setRule(criteria: ConditionalFormatDateRule): ConditionalFormatDate;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatDate;
}

/**
 * The `ConditionalFormatDuplicate` class represents a Duplicate/Unique
 * conditional format.
 *
 * `ConditionalFormatDuplicate` is used to represent a Duplicate or Unique
 * style conditional format in Excel. Duplicate conditional formats show
 * duplicated values in a range while Unique conditional formats show unique
 * values.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_duplicate_intro.png">
 *
 * For more information see [Working with Conditional Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of how to add a duplicate/unique conditional formatting to a
 * worksheet. Duplicate values are in light red. Unique values are in light
 * green. Note, that we invert the Duplicate rule to get Unique values.
 *
 * ```ts
 * // Write a conditional format over a range.
 * let conditionalFormat = new ConditionalFormatDuplicate().setFormat(format1);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 *
 * // Invert the duplicate conditional format to show unique values.
 * conditionalFormat = new ConditionalFormatDuplicate().invert().setFormat(format2);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_duplicate_rules.png">
 *
 * And the following output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_duplicate.png">
 */
export class ConditionalFormatDuplicate {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatDuplicate;
    /**
     * Invert the functionality of the conditional format to get Unique values
     * instead of Duplicate values.
     *
     * See the example above.
     */
    invert(): ConditionalFormatDuplicate;
    /**
     * Create a new Duplicate conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatDuplicate;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatDuplicate;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatDuplicate;
}

/**
 * The `ConditionalFormatError` class represents an Error/Non-error conditional
 * format.
 *
 * `ConditionalFormatError` is used to represent an Error or Non-error style
 * conditional format in Excel. An error conditional format highlights error
 * values in a range while the inverted version highlights non-errors values.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_error_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of how to add an error/non-error conditional formatting to a
 * worksheet. Error values are in light red. Non-error values are in light
 * green. Note, that we invert the Error rule to get Non-error values.
 *
 * ```ts
 * // Write a conditional format over a range.
 * let conditionalFormat = new ConditionalFormatError().setFormat(format1);
 *
 * worksheet.addConditionalFormat(0, 0, 11, 0, conditionalFormat);
 *
 * // Invert the error conditional format to show non-error values.
 * conditionalFormat = new ConditionalFormatError().invert().setFormat(format2);
 *
 * worksheet.addConditionalFormat(0, 0, 11, 0, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_error_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_error.png">
 */
export class ConditionalFormatError {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatError;
    /**
     * Invert the functionality of the conditional format to get Non-error
     * values instead of Error values.
     *
     * See the example above.
     */
    invert(): ConditionalFormatError;
    /**
     * Create a new Error conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatError;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatError;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatError;
}

/**
 * The `ConditionalFormatFormula` class represents a Formula style conditional
 * format.
 *
 * `ConditionalFormatFormula` is used to represent a Formula style conditional
 * format in Excel. A Formula conditional format highlights formula values in a
 * range based on a user supplied formula.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_formula_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding a Formula type conditional formatting to a worksheet.
 * Cells with odd numbered values are in light red while even numbered values
 * are in light green.
 *
 * ```ts
 * // Write a conditional format over a range.
 * let conditionalFormat = new ConditionalFormatFormula().setRule("=ISODD(B3)").setFormat(format1);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 *
 * // Write another conditional format over the same range.
 * conditionalFormat = new ConditionalFormatFormula().setRule("=ISEVEN(B3)").setFormat(format2);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_formula_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_formula.png">
 */
export class ConditionalFormatFormula {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatFormula;
    /**
     * Create a new Formula conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatFormula;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatFormula;
    /**
     * Set the rule of a Formula conditional format.
     *
     * Set the formula rule in a Formula style conditional format.
     *
     * There are some caveats to be aware of when creating the formula:
     *
     * - The formula must evaluate to a boolean, number, date, time or string.
     * - Some newer "dynamic range" style functions aren't supported by Excel
     *   in Formula conditional formats.
     * - The formula should be in English with US style punctuation. See
     *   {@link Formula} for details.
     *
     * If you encounter any issues you should verify that the formula works in
     * Excel before transferring it to `wasm-xlsxwriter`.
     *
     * # Parameters
     *
     * - `value`: A {@link Formula} value or type that converts "into" a `Formula`
     *   such as a `string` or `&Formula`.
     *
     * # Examples
     *
     * Example of adding a Formula type conditional formatting to a worksheet.
     * Cells with odd numbered values are in light red while even numbered
     * values are in light green.
     *
     * ```ts
     * // Write a conditional format over a range.
     * let conditionalFormat = new ConditionalFormatFormula().setRule("=ISODD(B3)").setFormat(format1);
     *
     * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
     *
     * // Write another conditional format over the same range.
     * conditionalFormat = new ConditionalFormatFormula().setRule("=ISEVEN(B3)").setFormat(format2);
     *
     * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_formula.png">
     */
    setRule(rule: string | Formula): ConditionalFormatFormula;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatFormula;
}

/**
 * The `ConditionalFormatIconSet` class represents an Icon Set style
 * conditional format.
 *
 * `ConditionalFormatIconSet` is used to represent an Icon Set style
 * conditional format in Excel. An Icon Set conditional format highlights items
 * with groups of 3-5 symbols such as traffic lights, arrows, or flags.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_icon_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding icon-style conditional formatting to a worksheet.
 *
 * ```ts
 * // Three Traffic lights - Green is highest.
 * let conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights");
 *
 * worksheet.addConditionalFormat(1, 1, 1, 3, conditionalFormat);
 *
 * // Reversed - Red is highest.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights").reverseIcons(true);
 *
 * worksheet.addConditionalFormat(2, 1, 2, 3, conditionalFormat);
 *
 * // Icons only - The number data is hidden.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights").showIconsOnly(true);
 *
 * worksheet.addConditionalFormat(3, 1, 3, 3, conditionalFormat);
 *
 * // Three arrows.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeArrows");
 *
 * worksheet.addConditionalFormat(5, 1, 5, 3, conditionalFormat);
 *
 * // Three symbols.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeSymbolsCircled");
 *
 * worksheet.addConditionalFormat(6, 1, 6, 3, conditionalFormat);
 *
 * // Three stars.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeStars");
 *
 * worksheet.addConditionalFormat(7, 1, 7, 3, conditionalFormat);
 *
 * // Four Arrows.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("FourArrows");
 *
 * worksheet.addConditionalFormat(8, 1, 8, 4, conditionalFormat);
 *
 * // Four circles - Red (highest) to Black (lowest).
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("FourRedToBlack");
 *
 * worksheet.addConditionalFormat(9, 1, 9, 4, conditionalFormat);
 *
 * // Four rating histograms.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("FourHistograms");
 *
 * worksheet.addConditionalFormat(10, 1, 10, 4, conditionalFormat);
 *
 * // Four Arrows.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("FiveArrows");
 *
 * worksheet.addConditionalFormat(11, 1, 11, 5, conditionalFormat);
 *
 * // Four rating histograms.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("FiveHistograms");
 *
 * worksheet.addConditionalFormat(12, 1, 12, 5, conditionalFormat);
 *
 * // Four rating quadrants.
 * conditionalFormat = new ConditionalFormatIconSet().setIconType("FiveQuadrants");
 *
 * worksheet.addConditionalFormat(13, 1, 13, 5, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_icon_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_icon.png">
 */
export class ConditionalFormatIconSet {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatIconSet;
    /**
     * Create a new Icon Set conditional format object.
     */
    constructor();
    /**
     * Reverse the order of icons from lowest to highest.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of adding icon style conditional formatting to a worksheet. In the
     * second example the order of the icons is reversed.
     *
     * ```ts
     * // Three Traffic lights - Green is highest.
     * let conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights");
     *
     * worksheet.addConditionalFormat(1, 1, 1, 3, conditionalFormat);
     *
     * // Reversed - Red is highest.
     * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights").reverseIcons(true);
     *
     * worksheet.addConditionalFormat(2, 1, 2, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_icon_reverse_icons.png">
     */
    reverseIcons(enable: boolean): ConditionalFormatIconSet;
    /**
     * Set the icon types such as traffic lights or histograms.
     *
     * # Parameters
     *
     * - `icon_type`: A {@link ConditionalFormatIconType} enum value.
     */
    setIconType(icon_type: ConditionalFormatIconType): ConditionalFormatIconSet;
    /**
     * Set user defined rules for the icon set.
     *
     * Set custom rules for the icon ranges in an Icon Set conditional format.
     *
     * Excel sets default rules for Icon Set conditional formats depending on
     * whether they have 3, 4, or 5 icons. The equivalent rules in `wasm-xlsxwriter` are:
     *
     * ```ts
     * // Default rules for three symbol icon sets.
     * const icons3 = [new ConditionalFormatCustomIcon().setRule("Percent", 0), new ConditionalFormatCustomIcon().setRule("Percent", 33), new ConditionalFormatCustomIcon().setRule("Percent", 67)];
     *
     * // Default rules for four symbol icon sets.
     * const icons4 = [new ConditionalFormatCustomIcon().setRule("Percent", 0), new ConditionalFormatCustomIcon().setRule("Percent", 25), new ConditionalFormatCustomIcon().setRule("Percent", 50), new ConditionalFormatCustomIcon().setRule("Percent", 75)];
     *
     * // Default rules for five symbol icon sets.
     * const icons5 = [new ConditionalFormatCustomIcon().setRule("Percent", 0), new ConditionalFormatCustomIcon().setRule("Percent", 20), new ConditionalFormatCustomIcon().setRule("Percent", 40), new ConditionalFormatCustomIcon().setRule("Percent", 60), new ConditionalFormatCustomIcon().setRule("Percent", 80)];
     * ```
     *
     * # Parameters
     *
     * `icons`: A slice of {@link ConditionalFormatCustomIcon} objects.
     *
     * # Examples
     *
     * Example of adding icon-style conditional formatting to a worksheet. In the
     * second example, the default rules are changed.
     *
     * ```ts
     * // Three Traffic lights with default rules.
     * let conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights");
     *
     * worksheet.addConditionalFormat(1, 1, 1, 3, conditionalFormat);
     *
     * // Create some user defined rules. The number of rules (3-5) must match the
     * // number of symbols in the icon type and the first rule should always be
     * // "0%" (this is the default in Excel).
     * const icons = [new ConditionalFormatCustomIcon().setRule("Percent", 0), new ConditionalFormatCustomIcon().setRule("Percentile", 50), new ConditionalFormatCustomIcon().setRule("Percentile", 90)];
     *
     * // Three Traffic lights with user defined rules.
     * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights").setIcons(icons);
     *
     * worksheet.addConditionalFormat(2, 1, 2, 3, conditionalFormat);
     * ```
     *
     * The default rules in the output file look like this:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_icon_set_icons1.png">
     *
     * The user-defined rules in the output file look like this:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_icon_set_icons2.png">
     */
    setIcons(icons: ConditionalFormatCustomIcon[]): ConditionalFormatIconSet;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatIconSet;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatIconSet;
    /**
     * Show only the icons and not the data in the cells.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of adding icon style conditional formatting to a worksheet. In the
     * second example the icons are shown without the cell data.
     *
     * ```ts
     * // Three Traffic lights - Green is highest.
     * let conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights");
     *
     * worksheet.addConditionalFormat(1, 1, 1, 3, conditionalFormat);
     *
     * // Icons only - The number data is hidden.
     * conditionalFormat = new ConditionalFormatIconSet().setIconType("ThreeTrafficLights").showIconsOnly(true);
     *
     * worksheet.addConditionalFormat(2, 1, 2, 3, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/conditional_format_icon_show_icons_only.png">
     */
    showIconsOnly(enable: boolean): ConditionalFormatIconSet;
}

/**
 * The `ConditionalFormatText` class represents a Text conditional format.
 *
 * `ConditionalFormatText` is used to represent a Text style conditional format
 * in Excel. Text conditional formats use simple equalities such as "equal to"
 * or "greater than" or "between".
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_text_intro.png">
 *
 * For more information see [Working with Conditional Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of adding a text type conditional formatting to a worksheet.
 *
 * ```ts
 * // Write a text "containing" conditional format over a range.
 * let conditionalFormat = new ConditionalFormatText().setRule({ Contains: "rust" }).setFormat(format1);
 *
 * worksheet.addConditionalFormat(0, 0, 12, 0, conditionalFormat);
 *
 * // Write a text "not containing" conditional format over the same range.
 * conditionalFormat = new ConditionalFormatText().setRule({ DoesNotContain: "rust" }).setFormat(format2);
 *
 * worksheet.addConditionalFormat(0, 0, 12, 0, conditionalFormat);
 *
 * // Write a text "begins with" conditional format over a range.
 * conditionalFormat = new ConditionalFormatText().setRule({ BeginsWith: "t" }).setFormat(format1);
 *
 * worksheet.addConditionalFormat(0, 2, 12, 2, conditionalFormat);
 *
 * // Write a text "ends with" conditional format over the same range.
 * conditionalFormat = new ConditionalFormatText().setRule({ EndsWith: "t" }).setFormat(format2);
 *
 * worksheet.addConditionalFormat(0, 2, 12, 2, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_text_rules.png">
 *
 * And the following output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_text.png">
 */
export class ConditionalFormatText {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatText;
    /**
     * Create a new Text conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatText;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatText;
    /**
     * Set the rule for the Text conditional format rule such "contains" or
     * "starts with".
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `rule`: A {@link ConditionalFormatTextRule} enum value.
     */
    setRule(rule: ConditionalFormatTextRule): ConditionalFormatText;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatText;
}

/**
 * The `ConditionalFormatTop` class represents a Top/Bottom style conditional
 * format.
 *
 * `ConditionalFormatTop` is used to represent a Top or Bottom style
 * conditional format in Excel. Top conditional formats show the top X values
 * in a range. The value of the conditional can be a rank, i.e., Top X, or a
 * percentage, i.e., Top X%.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_top_intro.png">
 *
 * For more information see [Working with Conditional
 * Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html).
 *
 * # Examples
 *
 * Example of how to add Top and Bottom conditional formatting to a worksheet.
 * Top 10 values are in light red. Bottom 10 values are in light green.
 *
 * ```ts
 * // Write a conditional format over a range.
 * let conditionalFormat = new ConditionalFormatTop().setRule({ Top: 10 }).setFormat(format1);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 *
 * // Invert the Top conditional format to show Bottom values.
 * conditionalFormat = new ConditionalFormatTop().setRule({ Bottom: 10 }).setFormat(format2);
 *
 * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
 * ```
 *
 * This creates conditional format rules like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/conditional_format_top_rules.png">
 *
 * And the following output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/conditional_format_top.png">
 */
export class ConditionalFormatTop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ConditionalFormatTop;
    /**
     * Create a new Top conditional format object.
     */
    constructor();
    /**
     * Set the {@link Format} of the conditional format rule.
     *
     * Set the {@link Format} that will be applied to the cell range if the conditional
     * format rule applies. Not all cell format properties can be set in a
     * conditional format. See [Excel's limitations on conditional format
     * properties](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#excels-limitations-on-conditional-format-properties) for
     * more information.
     *
     * See the examples above.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the conditional format.
     */
    setFormat(format: string | Format): ConditionalFormatTop;
    /**
     * Set an additional multi-cell range for the conditional format.
     *
     * The `setMultiRange()` method is used to extend a conditional
     * format over non-contiguous ranges like `"B3:D6 I3:K6 B9:D12
     * I9:K12"`.
     *
     * See [Selecting a non-contiguous
     * range](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html#selecting-a-non-contiguous-range)
     * for more information.
     *
     * # Parameters
     *
     * - `range`: A string like type representing an Excel range.
     *
     *   Note, you can use an Excel range like `"$B$3:$D$6,$I$3:$K$6"` or
     *   omit the `$` anchors and replace the commas with spaces to have a
     *   clearer range like `"B3:D6 I3:K6"`. The documentation and examples
     *   use the latter format for clarity but it you are copying and
     *   pasting from Excel you can use the first format.
     *
     *   Note, if the range is invalid then Excel will omit it silently.
     */
    setMultiRange(range: string): ConditionalFormatTop;
    /**
     * Set the top/bottom rank of the conditional format.
     *
     * # Parameters
     *
     * - `rule`: A {@link ConditionalFormatTextRule} enum value.
     *
     * See the example above.
     */
    setRule(rule: ConditionalFormatTopRule): ConditionalFormatTop;
    /**
     * Set the "Stop if True" option for the conditional format rule.
     *
     * The `setStopIfTrue()` method can be used to set the “Stop if true”
     * feature of a conditional formatting rule when more than one rule is
     * applied to a cell or a range of cells. When this parameter is set then
     * subsequent rules are not evaluated if the current rule is true.
     *
     * Note, Excel doesn't support "Stop if True" for Data Bar, Color
     * Scale or Icon Set conditional formats so the option is ignored for
     * those types.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setStopIfTrue(enable: boolean): ConditionalFormatTop;
}

/**
 * The `DataValidation` class represents a data validation in Excel.
 *
 * `DataValidation` is used in conjunction with the
 * {@link Worksheet#addDataValidation}
 * method.
 *
 * # Working with Data Validation
 *
 * Data validation is a feature of Excel that allows you to restrict the data
 * that a user enters in a cell and to display associated help and warning
 * messages. It also allows you to restrict input to values in a dropdown list.
 *
 * A typical use case would be to restrict data in a cell to integer values
 * within a certain range, to provide a help message to explain the required
 * value, and to issue a warning if the input data doesn't meet the defined
 * criteria. For example:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/data_validation_intro1.png">
 *
 * The example above was created with the following code:
 *
 * ```ts
 * import { DataValidation, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * worksheet.write(1, 0, "Enter rating in cell D2:");
 *
 * const dataValidation = new DataValidation().allowWholeNumber({ Between: [1, 5] }).setInputTitle("Enter a star rating!").setInputMessage("Enter rating 1-5.\nWhole numbers only.").setErrorTitle("Value outside allowed range").setErrorMessage("The input value must be an integer in the range 1-5.");
 *
 * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
 *
 * // Save the file.
 * workbook.saveToBufferSync();
 * ```
 *
 * Another common data validation task is to limit input to values in a
 * dropdown list.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/data_validation_allow_list_strings.png">
 *
 * The example above was created with the following code:
 *
 * ```ts
 * import { DataValidation, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * worksheet.write(1, 0, "Select value in cell D2:");
 *
 * const dataValidation = new DataValidation().allowListStrings(["Pass", "Fail", "Incomplete"]);
 *
 * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
 *
 * // Save the file.
 * workbook.saveToBufferSync();
 * ```
 *
 * For more information and examples see the API documentation below.
 *
 * ## Using cell references in Data Validations
 *
 * Excel allows the values for data validation to be either a "literal" number,
 * date or time value or a cell reference such as `=D1`. In the
 * `DataValidation` interfaces the cell reference values are represented using
 * a {@link Formula} value, like this:
 *
 * ```ts
 * const dataValidation = new DataValidation().allowWholeNumberFormula({ LessThanOrEqualTo: new Formula("=D1") });
 * ```
 * In Excel this creates the following data validation:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/data_validation_allow_whole_number_formula.png">
 *
 * As a syntactic shorthand you can also use `into()` for `Formula` like this:
 *
 * ```ts
 * const dataValidation = new DataValidation().allowWholeNumberFormula({ LessThanOrEqualTo: "=D1" });
 * ```
 *
 * APIs that use {@link Formula} can also take Excel formulas, where appropriate.
 *
 * **Note**: The contents of the `Formula` aren't validated by
 * `wasm-xlsxwriter`, so if you are using anything other than a simple cell
 * reference, you should take care to ensure that the ranges or formulas are
 * valid in Excel.
 */
export class DataValidation {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Set a data validation to allow any input data.
     *
     * The "Any" data validation type doesn't restrict data input and is mainly
     * used to allow access to the "Input Message" dialog when a user enters data
     * in a cell.
     *
     * This is the default validation type for {@link DataValidation} if no other
     * `allow_TYPE()` method is used. Situations where this type of data
     * validation are required are uncommon.
     */
    allowAnyValue(): DataValidation;
    /**
     * Set a data validation to limit input based on a custom formula.
     *
     * Set a data validation rule to restrict cell input based on an Excel
     * formula that returns a boolean value. Excel refers to this data
     * validation type as "Custom".
     *
     * # Parameters
     *
     * - `rule`: A {@link Formula} value. You should ensure that the formula is
     *   valid in Excel.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to text/strings that are uppercase.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowCustom("=AND(ISTEXT(D2), EXACT(D2, UPPER(D2)))");
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * The Excel Data Validation dialog for this file should look something
     * like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_custom_dialog.png">
     */
    allowCustom(rule: string | Formula): DataValidation;
    /**
     * Set a data validation to limit input to dates using defined rules and a
     * cell reference.
     *
     * Set a data validation rule to restrict cell input to date values based
     * on {@link DataValidationRule} rules such as "between" or "less than". Excel
     * refers to this data validation type as "Date".
     *
     * The values used for the rules should be a cell reference represented by
     * a {@link Formula}, see [Using cell references in Data Validations] and the
     * `allow_TYPE_formula()` examples above.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with cell references using
     *   {@link Formula} values. See [Using cell references in Data Validations].
     *
     * [Using cell references in Data Validations]:
     *     #using-cell-references-in-data-validations
     */
    allowDateFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * Set a data validation to limit input to dates using defined rules.
     *
     * Set a data validation rule to restrict cell input to date values based
     * on {@link DataValidationRule} rules such as "between" or "less than". Excel
     * refers to this data validation type as "Date".
     *
     * This method uses date types that implement `IntoExcelDateTime`. The
     * main date type supported is {@link ExcelDateTime}. If the `chrono` or `jiff`
     * features are enabled you can also use `Chrono` or `Jiff` date types
     * for which `IntoExcelDateTime` is implemented.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with `IntoExcelDateTime` values.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to date values in a fixed range.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowDate({ Between: [ExcelDateTime.parseFromStr("2025-01-01"), ExcelDateTime.parseFromStr("2025-12-12")] });
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * The Excel Data Validation dialog for this file should look something
     * like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_date_dialog.png">
     */
    allowDate(rule: DataValidationRule<Date | ExcelDateTime>): DataValidation;
    /**
     * Set a data validation to limit input to floating point numbers using
     * defined rules and a cell reference.
     *
     * Set a data validation rule to restrict cell input to floating point
     * numbers based on {@link DataValidationRule} rules such as "between" or "less
     * than". Excel refers to this data validation type as "Decimal". The
     * values used for the rules should be a cell reference represented by a
     * {@link Formula}, see [Using cell references in Data Validations] and the
     * example below.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with cell references using
     *   {@link Formula} values. See [Using cell references in Data Validations].
     *
     * [Using cell references in Data Validations]:
     *     #using-cell-references-in-data-validations
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to floating point values based on a value from another
     * cell.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowDecimalNumberFormula({ LessThanOrEqualTo: "=D1" });
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * The Excel Data Validation dialog for the output file should look something like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_decimal_number_formula.png">
     */
    allowDecimalNumberFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * Set a data validation to limit input to floating point numbers using
     * defined rules.
     *
     * Set a data validation rule to restrict cell input to floating point
     * numbers based on {@link DataValidationRule} rules such as "between" or "less
     * than". Excel refers to this data validation type as "Decimal" but it
     * equates to the Rust type `number`.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with `number` values.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to floating point values in a fixed range.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowDecimalNumber({ Between: [-9.9, 9.9] });
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_decimal_number.png">
     *
     * The Excel Data Validation dialog for this file should look something like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_decimal_number_dialog.png">
     */
    allowDecimalNumber(rule: DataValidationRule<number>): DataValidation;
    /**
     * Set a data validation rule to restrict cell input to a selection of
     * strings via a dropdown menu and a cell range reference.
     *
     * The strings for the dropdown should be placed somewhere in the
     * worksheet/workbook and should be referred to via a cell range reference
     * represented by a {@link Formula}, see [Using cell references in Data
     * Validations] and the example below.
     *
     * # Parameters
     * - `list`: A cell range reference such as `=B1:B9`, `=$B$1:$B$9` or
     *   `=Sheet2!B1:B9` using a {@link Formula}. See [Using cell references in
     *   Data Validations].
     *
     * [Using cell references in Data Validations]:
     *     #using-cell-references-in-data-validations
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts users to a selection of values from a dropdown list. The list data
     * is provided from a cell range.
     *
     * ```ts
     * // Write the string list data to some cells.
     * const stringList = ["Pass", "Fail", "Incomplete"];
     * worksheet.writeColumn(1, 5, stringList);
     *
     * const dataValidation = new DataValidation().allowListFormula("F2:F4");
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/data_validation_allow_list_formula.png">
     *
     * The Excel Data Validation dialog for this file should look something
     * like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_list_formula_dialog.png">
     */
    allowListFormula(list: string | Formula): DataValidation;
    /**
     * Set a data validation rule to restrict cell input to a selection of
     * strings via a dropdown menu.
     *
     * This type of validation presents the user with a list of allowed strings
     * via a dropdown menu similar to online forms.
     *
     * Excel has a 255 character limit to the string used to store the
     * comma-separated list of strings, including the commas. This limit makes
     * it unsuitable for long lists such as a list of provinces or states. For
     * longer lists, it is better to place the string values somewhere in the
     * Excel workbook and refer to them using a range formula via the
     * {@link DataValidation#allowListFormula} method shown below.
     *
     * # Parameters
     *
     * - `list`: A list of string-like objects.
     *
     * # Errors
     *
     * - `"DataValidationError"` - The length of the combined
     *   comma-separated list of strings, including commas, exceeds Excel's
     *   limit of 255 characters, see the explanation above.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts users to a selection of values from a dropdown list.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowListStrings(["Pass", "Fail", "Incomplete"]);
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_list_strings.png">
     *
     * The Excel Data Validation dialog for this file should look something
     * like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_list_strings_dialog.png">
     *
     * The following is a similar example but it demonstrates how to
     * pre-populate a default choice.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowListStrings(["Pass", "Fail", "Incomplete"]);
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     *
     * // Add a default string to the cell with the data validation
     * // to pre-populate a default choice.
     * worksheet.write(1, 3, "Pass");
     * ```
     */
    allowListStrings(list: string[]): DataValidation;
    /**
     * Set a data validation to limit input to string lengths using defined
     * rules and a cell reference.
     *
     * Set a data validation rule to restrict cell input to string lengths
     * based on {@link DataValidationRule} rules such as "between" or "less than".
     * Excel refers to this data validation type as "Text length".
     *
     * The values used for the rules should be a cell reference represented by
     * a {@link Formula}, see [Using cell references in Data Validations] and the
     * `allow_TYPE_formula()` examples above.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with cell references using
     *   {@link Formula} values. See [Using cell references in Data Validations].
     *
     * [Using cell references in Data Validations]:
     *     #using-cell-references-in-data-validations
     */
    allowTextLengthFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * Set a data validation to limit input to string lengths using defined
     * rules.
     *
     * Set a data validation rule to restrict cell input to string lengths
     * based on {@link DataValidationRule} rules such as "between" or "less than".
     * Excel refers to this data validation type as "Text length" but it
     * equates to any Rust type that can convert `Into` a `number` (`number`
     * values or strings of that length aren't supported by Excel).
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with `number` values.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to strings whose length is in a fixed range.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowTextLength({ Between: [4, 8] });
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * The Excel Data Validation dialog for this file should look something
     * like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_text_length_dialog.png">
     */
    allowTextLength(rule: DataValidationRule<number>): DataValidation;
    /**
     * Set a data validation to limit input to time values using defined rules
     * and a cell reference.
     *
     * Set a data validation rule to restrict cell input to time values based
     * on {@link DataValidationRule} rules such as "between" or "less than". Excel
     * refers to this data validation type as "Time".
     *
     * The values used for the rules should be a cell reference represented by
     * a {@link Formula}, see [Using cell references in Data Validations] and the
     * `allow_TYPE_formula()` examples above.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with cell references using
     *   {@link Formula} values. See [Using cell references in Data Validations].
     *
     * [Using cell references in Data Validations]:
     *     #using-cell-references-in-data-validations
     */
    allowTimeFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * Set a data validation to limit input to time values using defined rules.
     *
     * Set a data validation rule to restrict cell input to time values based
     * on {@link DataValidationRule} rules such as "between" or "less than". Excel
     * refers to this data validation type as "Time".
     *
     * This method uses time types that implement `IntoExcelDateTime`. The
     * main date type supported is {@link ExcelDateTime}. If the `chrono` or `jiff`
     * features are enabled you can also use `Chrono` or `Jiff` time types
     * for which `IntoExcelDateTime` is implemented.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with `IntoExcelDateTime` values.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to time values in a fixed range.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowTime({ Between: [ExcelDateTime.parseFromStr("6:00"), ExcelDateTime.parseFromStr("12:00")] });
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * The Excel Data Validation dialog for this file should look something
     * like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_time_dialog.png">
     */
    allowTime(rule: DataValidationRule<Date | ExcelDateTime>): DataValidation;
    /**
     * Set a data validation to limit input to integers using defined rules and
     * a cell reference.
     *
     * Set a data validation rule to restrict cell input to integers based on
     * {@link DataValidationRule} rules such as "between" or "less than". Excel
     * refers to this data validation type as "Whole number". The values used
     * for the rules should be a cell reference represented by a {@link Formula},
     * see [Using cell references in Data Validations] and the example below.
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with cell references using
     *   {@link Formula} values. See [Using cell references in Data Validations].
     *
     * [Using cell references in Data Validations]:
     *     #using-cell-references-in-data-validations
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to integer values based on a value from another cell.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowWholeNumberFormula({ LessThanOrEqualTo: "=D1" });
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * The Excel Data Validation dialog for the output file should look
     * something like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_whole_number_formula.png">
     */
    allowWholeNumberFormula(rule: DataValidationRule<string | Formula>): DataValidation;
    /**
     * Set a data validation to limit input to integers using defined rules.
     *
     * Set a data validation rule to restrict cell input to integers based on
     * {@link DataValidationRule} rules such as "between" or "less than". Excel
     * refers to this data validation type as "Whole number" but it equates to
     * any Rust type that can convert `Into` a `number` (`i64/u64` values
     * aren't supported by Excel).
     *
     * # Parameters
     *
     * - `rule`: A {@link DataValidationRule} with `number` values.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts input to integer values in a fixed range.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowWholeNumber({ Between: [1, 10] });
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_whole_number.png">
     *
     * The Excel Data Validation dialog for this file should look something like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_whole_number_dialog.png">
     */
    allowWholeNumber(rule: DataValidationRule<number>): DataValidation;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): DataValidation;
    /**
     * Set the data validation option that defines how blank cells are handled.
     *
     * By default, Excel data validations have an "Ignore blank" option turned
     * on. This allows the user to optionally leave the cell blank and not
     * enter any value. This is generally the best default option since it
     * allows users to exit the cell without inputting any data.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_whole_number_dialog.png">
     *
     * If you need to ensure that the user inserts some information, then you
     * can use `ignoreBlank()` to turn this option off.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    ignoreBlank(enable: boolean): DataValidation;
    /**
     * Create a new cell Data Validation object.
     *
     * The default type of a new data validation is equivalent to Excel's "Any"
     * data validation. Refer to the `allow_TYPE()` functions below to
     * constrain the data validation to defined types and to apply rules.
     */
    constructor();
    /**
     * Set the error message when there is a validation error.
     *
     * This option is used to set an error message when there is a validation
     * error. This can be used to explain to the user what the data validation
     * rules are for the cell.
     *
     * # Parameters
     *
     * - `text`: Message string. Must be less than or equal to the Excel limit
     *   of 255 characters. The string can contain newlines to split it over
     *   several lines.
     *
     * # Errors
     *
     * - `"DataValidationError"` - The length of the message exceeds
     *   Excel's limit of 255 characters.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * shows a custom error message.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowWholeNumber({ Between: [1, 10] }).setErrorTitle("Value outside allowed range").setErrorMessage("The input value must be an integer in the range 1-10.");
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_set_error_message.png">
     */
    setErrorMessage(text: string): DataValidation;
    /**
     * Set the style of the error dialog type for a data validation.
     *
     * Set the error dialog to be either "Stop" (the default), "Warning" or
     * "Information". This option only has an effect on Windows.
     *
     * # Parameters
     *
     * - `error_style`: A {@link DataValidationErrorStyle} enum value.
     */
    setErrorStyle(error_style: DataValidationErrorStyle): DataValidation;
    /**
     * Set the title for the error message when there is a validation error.
     *
     * This option is used to set a title in bold for the error message when
     * there is a validation error.
     *
     * # Parameters
     *
     * - `text`: Title string. Must be less than or equal to the Excel limit
     *   of 32 characters.
     *
     * # Errors
     *
     * - `"DataValidationError"` - The length of the title exceeds
     *   Excel's limit of 32 characters.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * shows a custom error title.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowWholeNumber({ Between: [1, 10] }).setErrorTitle("Danger, Will Robinson!");
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/data_validation_set_error_title.png">
     */
    setErrorTitle(text: string): DataValidation;
    /**
     * Set the input message when a data validation cell is entered.
     *
     * This option is used to set an input message when a data validation cell
     * is entered. This can be used to explain to the user what the data
     * validation rules are for the cell.
     *
     * # Parameters
     *
     * - `text`: Message string. Must be less than or equal to the Excel limit
     *   of 255 characters. The string can contain newlines to split it over
     *   several lines.
     *
     * # Errors
     *
     * - `"DataValidationError"` - The length of the message exceeds
     *   Excel's limit of 255 characters.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * uses an input message to explain to the user what type of input is
     * required.
     *
     * ```ts
     * const dataValidation = new DataValidation().allowWholeNumber({ Between: [1, 5] }).setInputTitle("Enter a star rating!").setInputMessage("Enter rating 1-5.\nWhole numbers only.");
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_set_input_message.png">
     */
    setInputMessage(text: string): DataValidation;
    /**
     * Set the title for the input message when the cell is entered.
     *
     * This option is used to set a title in bold for the input message when a
     * data validation cell is entered.
     *
     * The title is only visible if there is also an input message. See the
     * {@link DataValidation#setInputMessage} example below.
     *
     * # Parameters
     *
     * - `text`: Title string. Must be less than or equal to the Excel limit
     *   of 32 characters.
     *
     * # Errors
     *
     * - `"DataValidationError"` - The length of the title exceeds
     *   Excel's limit of 32 characters.
     */
    setInputTitle(text: string): DataValidation;
    /**
     * Set an additional multi-cell range for the data validation.
     *
     * The `setMultiRange()` method is used to extend a data validation
     * over non-contiguous ranges like `"B3 I3 B9:D12 I9:K12"`.
     *
     * # Parameters
     *
     * - `range`: A string-like type representing an Excel range.
     */
    setMultiRange(range: string): DataValidation;
    /**
     * Turn on/off the in-cell dropdown for list data validations.
     *
     * By default, the Excel list data validation has an "In-cell drop-down"
     * option turned on. This shows a dropdown arrow for list-style data
     * validations and displays the list items.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/data_validation_allow_list_strings_dialog.png">
     *
     * If this option is turned off the data validation will restrict input to
     * the specified list values but it won't display a visual indicator of
     * what those values are.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    showDropdown(enable: boolean): DataValidation;
    /**
     * Toggle option to show an error message when there is a validation error.
     *
     * This function is used to toggle the option that controls whether an
     * error message is shown when there is a validation error.
     *
     * If this option is toggled off then any data can be entered in a cell and
     * an error message will not be raised, which has limited practical
     * applications for a data validation.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    showErrorMessage(enable: boolean): DataValidation;
    /**
     * Toggle option to show an input message when the cell is entered.
     *
     * This function is used to toggle the option that controls whether an
     * input message is shown when a data validation cell is entered.
     *
     * The option only has an effect if there is an input message, so for the
     * majority of use cases it isn't required.
     *
     * See also {@link DataValidation#setInputMessage} below.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    showInputMessage(enable: boolean): DataValidation;
}

/**
 * The `DocProperties` class is used to create an object to represent document
 * metadata properties.
 *
 * The `DocProperties` class is used to create an object to represent various
 * document properties for an Excel file such as the Author's name or the
 * Creation Date.
 *
 * <img src="https://rustxlsxwriter.github.io/images/app_doc_properties.png">
 *
 * Document Properties can be set for the "Summary" section and also for the
 * "Custom" section of the Excel document properties. See the examples below.
 *
 * The `DocProperties` class is used in conjunction with the
 * {@link Workbook#setProperties} method.
 *
 * # Examples
 *
 * An example of setting workbook document properties for a file created using
 * the `wasm-xlsxwriter` library. This creates the file used to generate the
 * above image.
 *
 * ```ts
 * import { DocProperties, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 *
 * const properties = new DocProperties().setTitle("This is an example spreadsheet").setSubject("That demonstrates document properties").setAuthor("A. Rust User").setManager("J. Alfred Prufrock").setCompany("Rust Solutions Inc").setCategory("Sample spreadsheets").setKeywords("Sample, Example, DocProperties").setComment("Created with Rust and rust_xlsxwriter");
 *
 * workbook.setProperties(properties);
 *
 * const worksheet = workbook.addWorksheet();
 *
 * worksheet.setColumnWidth(0, 30);
 * worksheet.writeString(0, 0, "See File -> Info -> Properties");
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * An example of setting custom/user defined workbook document properties.
 *
 * ```ts
 * import { DocProperties, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 *
 * const properties = new DocProperties().setCustomProperty("Checked by", "Admin").setCustomProperty("Cross check", true).setCustomProperty("Department", "Finance").setCustomProperty("Document number", 55301);
 *
 * workbook.setProperties(properties);
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/doc_properties_custom.png">
 *
 * # Setting the Sensitivity Label for a file
 *
 * Sensitivity Labels are a property that can be added to an Office 365
 * document to indicate that it is compliant with a company's information
 * protection policies. Sensitivity Labels have designations like
 * "Confidential", "Internal use only", or "Public" depending on the policies
 * implemented by the company. They are generally only enabled for enterprise
 * versions of Office.
 *
 * See the following Microsoft documentation on how to [Apply sensitivity
 * labels to your files and email].
 *
 * Sensitivity Labels are generally stored as custom document properties so
 * they can be enabled using {@link DocProperties#setCustomProperty}. However,
 * since the metadata differs from company to company you will need to extract
 * some of the required metadata from sample files.
 *
 * The first step is to create a new file in Excel and set a non-encrypted
 * sensitivity label. Then unzip the file by changing the extension from
 * `.xlsx` to `.zip` or by using a command line utility like this:
 *
 * Then examine the `docProps/custom.xml` file from the unzipped xlsx file. The
 * file doesn't contain newlines so it is best to view it in an editor that can
 * handle XML or use a commandline utility like libxml’s [xmllint] to format
 * the XML for clarity:
 *
 * [xmllint]: http://xmlsoft.org/xmllint.html
 *
 * ```xml
 * $ xmllint --format myfile/docProps/custom.xml
 * <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
 * <Properties
 *     xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
 *     xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
 *   <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
 *             pid="2"
 *             name="MSIP_Label_2096f6a2-d2f7-48be-b329-b73aaa526e5d_Enabled">
 *     <vt:lpwstr>true</vt:lpwstr>
 *   </property>
 *   <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
 *             pid="3"
 *             name="MSIP_Label_2096f6a2-d2f7-48be-b329-b73aaa526e5d_SetDate">
 *     <vt:lpwstr>2024-01-01T12:00:00Z</vt:lpwstr>
 *   </property>
 *   <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
 *             pid="4"
 *             name="MSIP_Label_2096f6a2-d2f7-48be-b329-b73aaa526e5d_Method">
 *     <vt:lpwstr>Privileged</vt:lpwstr>
 *   </property>
 *   <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
 *             pid="5"
 *             name="MSIP_Label_2096f6a2-d2f7-48be-b329-b73aaa526e5d_Name">
 *     <vt:lpwstr>Confidential</vt:lpwstr>
 *   </property>
 *   <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
 *             pid="6"
 *             name="MSIP_Label_2096f6a2-d2f7-48be-b329-b73aaa526e5d_SiteId">
 *     <vt:lpwstr>cb46c030-1825-4e81-a295-151c039dbf02</vt:lpwstr>
 *   </property>
 *   <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
 *             pid="7"
 *             name="MSIP_Label_2096f6a2-d2f7-48be-b329-b73aaa526e5d_ActionId">
 *     <vt:lpwstr>88124cf5-1340-457d-90e1-0000a9427c99</vt:lpwstr>
 *   </property>
 *   <property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
 *             pid="8"
 *             name="MSIP_Label_2096f6a2-d2f7-48be-b329-b73aaa526e5d_ContentBits">
 *     <vt:lpwstr>2</vt:lpwstr>
 *   </property>
 * </Properties>
 * ```
 *
 * The MSIP (Microsoft Information Protection) labels in the `name` attributes
 * contain a GUID that is unique to each company. The `SiteId` field will also
 * be unique to your company/location. The meaning of each of these fields is
 * explained in the the following Microsoft document on [Microsoft Information
 * Protection SDK - Metadata]. Once you have identified the necessary metadata
 * you can add it to a new document as shown below.
 *
 * [Microsoft Information Protection SDK - Metadata]:
 *     https://learn.microsoft.com/en-us/information-protection/develop/concept-mip-metadata
 *
 * ```ts
 * import { DocProperties, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 *
 * // Metadata extracted from a company specific file.
 * const siteId = "cb46c030-1825-4e81-a295-151c039dbf02";
 * const actionId = "88124cf5-1340-457d-90e1-0000a9427c99";
 * const companyGuid = "2096f6a2-d2f7-48be-b329-b73aaa526e5d";
 *
 * // Add the document properties. Note that these should all be in text format.
 * const properties = new DocProperties().setCustomProperty(`MSIP_Label_${companyGuid}_Method`, "Privileged").setCustomProperty(`MSIP_Label_${companyGuid}_Name`, "Confidential").setCustomProperty(`MSIP_Label_${companyGuid}_SiteId`, siteId).setCustomProperty(`MSIP_Label_${companyGuid}_ActionId`, actionId).setCustomProperty(`MSIP_Label_${companyGuid}_ContentBits`, "2");
 *
 * workbook.setProperties(properties);
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/app_sensitivity_label.png">
 *
 * Note, some sensitivity labels require that the document is encrypted. In
 * order to extract the required metadata you will need to unencrypt the file
 * which may remove the sensitivity label. In that case you may need to use a
 * third party tool such as [msoffice-crypt].
 *
 * [msoffice-crypt]: https://github.com/herumi/msoffice
 *
 * [Apply sensitivity labels to your files and email]:
 *     https://support.microsoft.com/en-us/office/apply-sensitivity-labels-to-your-files-and-email-2f96e7cd-d5a4-403b-8bd7-4cc636bae0f9
 *
 * # Checksum of a saved file
 *
 * A common issue that occurs with `wasm-xlsxwriter`, but also with Excel, is
 * that running the same program twice doesn't generate the same file, byte for
 * byte. This can cause issues with applications that do checksumming for
 * testing purposes.
 *
 * For example consider the following simple `wasm-xlsxwriter` program:
 *
 * ```ts
 * import { Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 * const worksheet = workbook.addWorksheet();
 *
 * worksheet.writeString(0, 0, "Hello");
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * If we run this several times, with a small delay, we will get different
 * checksums as shown below:
 *
 * This is due to a file creation datetime that is included in the file and
 * which changes each time a new file is created.
 *
 * The relevant section of the `docProps/core.xml` sub-file in the xlsx format
 * looks like this:
 *
 * ```xml
 * <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
 * <cp:coreProperties>
 *   <dc:creator/>
 *   <cp:lastModifiedBy/>
 *   <dcterms:created xsi:type="dcterms:W3CDTF">2023-01-08T00:23:58Z</dcterms:created>
 *   <dcterms:modified xsi:type="dcterms:W3CDTF">2023-01-08T00:23:58Z</dcterms:modified>
 * </cp:coreProperties>
 * ```
 *
 * If required this can be avoided by setting a constant creation date in the
 * document properties metadata:
 *
 * ```ts
 * import { DocProperties, ExcelDateTime, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 *
 * // Create a file creation date for the file.
 * const date = ExcelDateTime.fromYmd(2023, 1, 1);
 *
 * // Add it to the document metadata.
 * const properties = new DocProperties().setCreationDatetime(date);
 * workbook.setProperties(properties);
 *
 * const worksheet = workbook.addWorksheet();
 * worksheet.writeString(0, 0, "Hello");
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * Then we will get the same checksum for the same output every time:
 */
export class DocProperties {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): DocProperties;
    /**
     * Create a new `DocProperties` class.
     */
    constructor();
    /**
     * Set the Author field of the document properties.
     *
     * Set the "Author" field of the document properties. See the example
     * above.
     *
     * # Parameters
     *
     * - `author`: The author string property.
     */
    setAuthor(author: string): DocProperties;
    /**
     * Set the Category field of the document properties.
     *
     * Set the "Category" field of the document properties to indicate the
     * category that the file belongs to. See the example above.
     *
     * # Parameters
     *
     * - `category`: The category string property.
     */
    setCategory(category: string): DocProperties;
    /**
     * Set the Comment field of the document properties.
     *
     * Set the "Comment" field of the document properties. This can be a
     * general comment or summary that you want to add to the properties. See
     * the example above.
     *
     * # Parameters
     *
     * - `comment`: The comment string property.
     */
    setComment(comment: string): DocProperties;
    /**
     * Set the Company field of the document properties.
     *
     * Set the "Company" field of the document properties. See the example
     * above.
     *
     * # Parameters
     *
     * - `company`: The company string property.
     */
    setCompany(company: string): DocProperties;
    /**
     * Set the create date/time for the document.
     *
     * Excel sets a date and time for every new document in UTC. The
     * `wasm-xlsxwriter` library does the same. However there may be cases
     * where you wish to set a different creation time.  See the example above.
     *
     * # Parameters
     *
     * - `datetime`: The creation date property. A type that implements
     *   `IntoCustomDateTime`.
     */
    setCreationDatetime(create_time: Date | ExcelDateTime): DocProperties;
    /**
     * Set a custom document property.
     *
     * Set a user defined property that will appear in the Custom section of
     * the document properties.
     *
     * Excel support custom data types that are equivalent to the Rust types:
     * `string`, `number`, `number` `boolean` and dates that support
     * `IntoCustomDateTime`.
     *
     * # Parameters
     *
     * - `name`: The user defined name of the custom property.
     * - `value`: The value can be a `string`, `number`, `number` `boolean`,
     *   {@link ExcelDateTime} or a date type for which the `IntoCustomDateTime`
     *   trait is implemented.
     *
     * # Examples
     *
     * An example of setting custom/user defined workbook document properties.
     *
     * ```ts
     * import { DocProperties, Workbook } from "wasm-xlsxwriter";
     *
     * const workbook = new Workbook();
     *
     * const properties = new DocProperties().setCustomProperty("Checked by", "Admin").setCustomProperty("Cross check", true).setCustomProperty("Department", "Finance").setCustomProperty("Document number", 55301);
     *
     * workbook.setProperties(properties);
     *
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/doc_properties_custom.png">
     */
    setCustomProperty(name: string, value: string | number | boolean | Date | ExcelDateTime): DocProperties;
    /**
     * Set the hyperlink base field of the document properties.
     *
     * Set the "Hyperlink base" field of the document properties to have a
     * default base URL.
     *
     * # Parameters
     *
     * - `hyperlink_base`: The hyperlink base string property.
     */
    setHyperlinkBase(hyperlink_base: string): DocProperties;
    /**
     * Set the Keywords field of the document properties.
     *
     * Set the "Keywords" field of the document properties. This can be one or
     * more keywords that can be used in searches. See the example above.
     *
     * # Parameters
     *
     * - `keywords`: The keywords string property.
     */
    setKeywords(keywords: string): DocProperties;
    /**
     * Set the Manager field of the document properties.
     *
     * Set the "Manager" field of the document properties. See the example
     * above. See the example above.
     *
     * # Parameters
     *
     * - `manager`: The manager string property.
     */
    setManager(manager: string): DocProperties;
    /**
     * Set the Status field of the document properties.
     *
     * Set the "Status" field of the document properties, such as "Draft" or
     * "Final".
     *
     * # Parameters
     *
     * - `status`: The status string property.
     */
    setStatus(status: string): DocProperties;
    /**
     * Set the Subject field of the document properties.
     *
     * Set the "Subject" field of the document properties to indicate the
     * subject matter. See the example above.
     *
     * # Parameters
     *
     * - `subject`: The subject string property.
     */
    setSubject(subject: string): DocProperties;
    /**
     * Set the Title field of the document properties.
     *
     * Set the "Title" field of the document properties to create a title for
     * the document such as "Sales Report". See the example above.
     *
     * # Parameters
     *
     * - `title`: The title string property.
     */
    setTitle(title: string): DocProperties;
}

/**
 * The `ExcelDateTime` class is used to represent an Excel date and/or time.
 *
 * The `wasm-xlsxwriter` library supports converting different date and time
 * types to an Excel serial datetime. The main option is the inbuilt
 * {@link ExcelDateTime} type which has a limited but workable set of conversion
 * methods and which only targets Excel specific dates and times. The second is
 * via the optional external crates `Chrono` and `Jiff` which have more
 * comprehensive functionality for dealing with dates and times.
 *
 * Here is an example using `ExcelDateTime` to write some dates and times:
 *
 * ```ts
 * import { ExcelDateTime, Format, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Create some formats to use with the datetimes below.
 * const format1 = new Format().setNumFormat("dd/mm/yyyy hh:mm");
 * const format2 = new Format().setNumFormat("mm/dd/yyyy hh:mm");
 * const format3 = new Format().setNumFormat("yyyy-mm-ddThh:mm:ss");
 * const format4 = new Format().setNumFormat("ddd dd mmm yyyy hh:mm");
 * const format5 = new Format().setNumFormat("dddd, mmmm dd, yyyy hh:mm");
 *
 * // Set the column width for clarity.
 * worksheet.setColumnWidth(0, 30);
 *
 * // Create a datetime object.
 * const datetime = ExcelDateTime.fromYmd(2023, 1, 25).andHms(12, 30, 0);
 *
 * // Write the datetime with different Excel formats.
 * worksheet.writeWithFormat(0, 0, datetime, format1);
 * worksheet.writeWithFormat(1, 0, datetime, format2);
 * worksheet.writeWithFormat(2, 0, datetime, format3);
 * worksheet.writeWithFormat(3, 0, datetime, format4);
 * worksheet.writeWithFormat(4, 0, datetime, format5);
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/datetime_intro.png">
 *
 * ## Datetimes in Excel
 *
 * Datetimes in Excel are serial dates with days counted from an epoch (usually
 * 1900-01-01) and where the time is a percentage/decimal of the milliseconds
 * in the day. Both the date and time are stored in the same f64 value. For
 * example, 2023/01/01 12:00:00 is stored as 44927.5.
 *
 * Datetimes in Excel must also be formatted with a number format like
 * `"yyyy/mm/dd hh:mm"` or otherwise they will appear as numbers (which
 * technically they are).
 *
 * Excel doesn't use timezones or try to convert or encode timezone information
 * in any way so they aren't supported by `wasm-xlsxwriter`.
 *
 * Excel can also save dates in a text ISO 8601 format when the file is saved
 * using the "Strict Open XML Spreadsheet" option in the "Save" dialog. However
 * this is rarely used in practice and isn't supported by `wasm-xlsxwriter`.
 *
 * ## `chrono` and `jiff` vs. `ExcelDateTime`
 *
 * The `wasm-xlsxwriter` native `ExcelDateTime` type provides most of the
 * functionality that you will need to work with Excel dates and times.
 *
 * For anything more advanced you can use the naive/civil date/time variants of
 * `Chrono` and `Jiff`, particularly if you are interacting with code that
 * already uses `Chrono` or `Jiff`.
 *
 * The supported `Chrono` or `Jiff` date/time types are:
 *
 * - {@link ExcelDateTime}: The inbuilt `wasm-xlsxwriter` datetime type.
 * - `Chrono` naive types:
 * - `Jiff` civil types:
 *
 * All date/time APIs in `wasm-xlsxwriter` support all of these types and the
 * `ExcelDateTime` method names are similar to `Chrono` method names to allow
 * easier portability between the two. Only the naive and civil types are
 * supported since Excel doesn't support timezones.
 *
 * In order to use `Chrono` or `Jiff` with `wasm-xlsxwriter` APIs you must
 * enable the optional `chrono` and `jiff` features when adding
 * `wasm-xlsxwriter` to your `Cargo.toml`.
 *
 * # Serializing dates with `serde`
 *
 * See the [Serializing dates and times] section of the `Working with Serde`
 * documentation for more information on serializing dates and times with
 * `wasm-xlsxwriter`.
 *
 * [Serializing dates and times]: https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/serializer/index.html#serializing-dates-and-times
 */
export class ExcelDateTime {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Adds to a `ExcelDateTime` date instance with hours, minutes, seconds and
     * milliseconds.
     *
     * Adds time to a existing `ExcelDateTime` date instance or creates a new
     * one if required.
     *
     * # Parameters
     *
     * - `hour`: Integer hours in the range 0-23.
     * - `min`: Integer minutes in the range 0-59.
     * - `sec`: Integer seconds in the range 0-59.
     * - `milli`: Integer milliseconds in the range 0-999. Excel only supports
     *   millisecond precision.
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create the
     *   date or time is outside Excel's allowed ranges.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted datetimes in an
     * Excel worksheet.
     *
     * ```ts
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("dd/mm/yyyy hh:mm");
     * const format2 = new Format().setNumFormat("mm/dd/yyyy hh:mm");
     * const format3 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss");
     * const format4 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss.0");
     * const format5 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss.000");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime = ExcelDateTime.fromYmd(2023, 1, 25).andHmsMilli(12, 30, 45, 195);
     *
     * // Write the datetime with different Excel formats.
     * worksheet.writeWithFormat(0, 0, datetime, format1);
     * worksheet.writeWithFormat(1, 0, datetime, format2);
     * worksheet.writeWithFormat(2, 0, datetime, format3);
     * worksheet.writeWithFormat(3, 0, datetime, format4);
     * worksheet.writeWithFormat(4, 0, datetime, format5);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/datetime_and_hms_milli.png">
     */
    andHmsMilli(hour: number, min: number, sec: number, milli: number): ExcelDateTime;
    /**
     * Adds to a `ExcelDateTime` date instance with hours, minutes and seconds.
     *
     * Adds time to a existing `ExcelDateTime` date instance or creates a new
     * one if required.
     *
     * # Parameters
     *
     * - `hour`: Integer hours in the range 0-23.
     * - `min`: Integer minutes in the range 0-59.
     * - `sec`: Integer or float seconds in the range 0-59.999. Excel only
     *   supports millisecond precision.
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create the
     *   date or time is outside Excel's allowed ranges.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted datetimes in an
     * Excel worksheet.
     *
     * ```ts
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("dd/mm/yyyy hh:mm");
     * const format2 = new Format().setNumFormat("mm/dd/yyyy hh:mm");
     * const format3 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss");
     * const format4 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss.0");
     * const format5 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss.000");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime = ExcelDateTime.fromYmd(2023, 1, 25).andHms(12, 30, 45.195);
     *
     * // Write the datetime with different Excel formats.
     * worksheet.writeWithFormat(0, 0, datetime, format1);
     * worksheet.writeWithFormat(1, 0, datetime, format2);
     * worksheet.writeWithFormat(2, 0, datetime, format3);
     * worksheet.writeWithFormat(3, 0, datetime, format4);
     * worksheet.writeWithFormat(4, 0, datetime, format5);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/datetime_and_hms.png">
     */
    andHms(hour: number, min: number, sec: number): ExcelDateTime;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ExcelDateTime;
    /**
     * Create a `ExcelDateTime` instance from hours, minutes, seconds and
     * milliseconds.
     *
     * # Parameters
     *
     * - `hour`: Integer hour. Generally in the range 0-23 but can be greater
     *   than 24 for time durations.
     * - `min`: Integer minutes in the range 0-59.
     * - `sec`: Integer seconds in the range 0-59.
     * - `milli`: Integer milliseconds in the range 0-999. Excel only supports
     *   millisecond precision.
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create the
     *   date or time is outside Excel's allowed ranges.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted times in an Excel
     * worksheet.
     *
     * ```ts
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("hh:mm");
     * const format2 = new Format().setNumFormat("hh:mm:ss");
     * const format3 = new Format().setNumFormat("hh:mm:ss.0");
     * const format4 = new Format().setNumFormat("hh:mm:ss.000");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime = ExcelDateTime.fromHmsMilli(12, 30, 45, 123);
     *
     * // Write the datetime with different Excel formats.
     * worksheet.writeWithFormat(0, 0, datetime, format1);
     * worksheet.writeWithFormat(1, 0, datetime, format2);
     * worksheet.writeWithFormat(2, 0, datetime, format3);
     * worksheet.writeWithFormat(3, 0, datetime, format4);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/datetime_from_hms_milli.png">
     */
    static fromHmsMilli(hour: number, min: number, sec: number, milli: number): ExcelDateTime;
    /**
     * Create a `ExcelDateTime` instance from hours, minutes and seconds.
     *
     * # Parameters
     *
     * - `hour`: Integer hour. Generally in the range 0-23 but can be greater
     *   than 24 for time durations.
     * - `min`: Integer minutes in the range 0-59.
     * - `sec`: Integer or float seconds in the range 0-59.999. Excel only
     *   supports millisecond precision.
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create the
     *   date or time is outside Excel's allowed ranges.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted times in an Excel
     * worksheet.
     *
     * ```ts
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("hh:mm");
     * const format2 = new Format().setNumFormat("hh:mm:ss");
     * const format3 = new Format().setNumFormat("hh:mm:ss.0");
     * const format4 = new Format().setNumFormat("hh:mm:ss.000");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime = ExcelDateTime.fromHms(12, 30, 45.5);
     *
     * // Write the datetime with different Excel formats.
     * worksheet.writeWithFormat(0, 0, datetime, format1);
     * worksheet.writeWithFormat(1, 0, datetime, format2);
     * worksheet.writeWithFormat(2, 0, datetime, format3);
     * worksheet.writeWithFormat(3, 0, datetime, format4);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/datetime_from_hms.png">
     */
    static fromHms(hour: number, min: number, sec: number): ExcelDateTime;
    /**
     * Create a `ExcelDateTime` instance from an Excel serial date.
     *
     * An Excel serial date is a f64 number that represents the time since the
     * Excel epoch. The `fromSerialDatetime()` method allows you to create a
     * `ExcelDateTime` instance from one of these numbers. This is generally
     * only required if you are creating your own date handling routines or if
     * you want to manipulate the datetime output from one of the other
     * routines to account for some offset.
     *
     * # Parameters
     *
     * - `number`: Excel serial date in the range 0.0 to 2,958,466.0 (years
     *   1900 to 9999).
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create the
     *   date or time is outside Excel's allowed ranges.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted datetimes in an Excel
     * worksheet.
     *
     * ```ts
     * // Create a formats to use with the datetimes below.
     * const format = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime1 = ExcelDateTime.fromSerialDatetime(1.5);
     * const datetime2 = ExcelDateTime.fromSerialDatetime(36526.61);
     * const datetime3 = ExcelDateTime.fromSerialDatetime(44951.72);
     *
     * // Write the formatted datetime.
     * worksheet.writeWithFormat(0, 0, datetime1, format);
     * worksheet.writeWithFormat(1, 0, datetime2, format);
     * worksheet.writeWithFormat(2, 0, datetime3, format);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/datetime_from_serial_datetime.png">
     */
    static fromSerialDatetime(number: number): ExcelDateTime;
    /**
     * Create a `ExcelDateTime` instance from a Unix time.
     *
     * Create a `ExcelDateTime` instance from a [Unix Time] which is the number
     * of seconds since the 1970-01-01 00:00:00 UTC epoch. This is a common
     * format used for system times and timestamps.
     *
     * Leap seconds are not taken into account.
     *
     * [Unix Time]: https://en.wikipedia.org/wiki/Unix_time
     *
     * # Parameters
     *
     * - `timestamp`: Unix time in the range -2,209,075,200 to 253,402,300,800
     *   (years 1900 to 9999).
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create the
     *   date or time is outside Excel's allowed ranges.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted datetimes in an Excel
     * worksheet.
     *
     * ```ts
     * // Create a formats to use with the datetimes below.
     * const format = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime1 = ExcelDateTime.fromTimestamp(0);
     * const datetime2 = ExcelDateTime.fromTimestamp(1000000000);
     * const datetime3 = ExcelDateTime.fromTimestamp(1687108108);
     *
     * // Write the formatted datetime.
     * worksheet.writeWithFormat(0, 0, datetime1, format);
     * worksheet.writeWithFormat(1, 0, datetime2, format);
     * worksheet.writeWithFormat(2, 0, datetime3, format);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/datetime_from_timestamp.png">
     */
    static fromTimestamp(timestamp: number): ExcelDateTime;
    /**
     * Create a `ExcelDateTime` instance from years, months and days.
     *
     * # Parameters
     *
     * - `year`: Integer year in range 1900-9999.
     * - `month`: Integer month in the range 1-12.
     * - `day`: Integer day in the range 1-31 (depending on year/month).
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create the
     *   date or time is outside Excel's allowed ranges. Excel dates must be in the
     *   range 1900-01-01 to 9999-12-31.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted dates in an Excel
     * worksheet.
     *
     * ```ts
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("dd/mm/yyyy hh:mm");
     * const format2 = new Format().setNumFormat("mm/dd/yyyy hh:mm");
     * const format3 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss");
     * const format4 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss.0");
     * const format5 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss.000");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime = ExcelDateTime.fromYmd(2023, 1, 25).andHms(12, 30, 45.195);
     *
     * // Write the datetime with different Excel formats.
     * worksheet.writeWithFormat(0, 0, datetime, format1);
     * worksheet.writeWithFormat(1, 0, datetime, format2);
     * worksheet.writeWithFormat(2, 0, datetime, format3);
     * worksheet.writeWithFormat(3, 0, datetime, format4);
     * worksheet.writeWithFormat(4, 0, datetime, format5);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/datetime_from_ymd.png">
     */
    static fromYmd(year: number, month: number, day: number): ExcelDateTime;
    /**
     * Create a `ExcelDateTime` instance from a string reference.
     *
     * This method provides simple conversions from strings representing dates,
     * times and datetimes in approximate ISO 8601 format to `ExcelDateTime`
     * instances.
     *
     * The allowable formats are:
     *
     * ```text
     * Dates:
     *     yyyy-mm-dd
     *
     * Times:
     *     hh:mm
     *     hh:mm:ss
     *     hh:mm:ss.sss
     *
     * DateTimes:
     *     yyyy-mm-ddThh:mm:ss
     *     yyyy-mm-dd hh:mm:ss
     *
     * ```
     *
     * Notes:
     *
     * 1. The time portion of `DateTimes` can contain optional or fractional
     *    seconds like the `Times` examples.
     * 2. Leading or trailing whitespace or text that isn't part of the
     *    date/times is ignored. For example a trailing `Z` in the datetime is
     *    ignored.
     * 3. Timezones aren't handled by Excel and are ignored in the input
     *    string.
     * 4. The `parseToStr()` method is deliberately simple and limited. It
     *    doesn't implement anything like a `strftime()` method. For more
     *    comprehensive date parsing you should use the `Chrono` or `Jiff`
     *    libraries.
     *
     * # Parameters
     *
     * `datetime` - A string representing a date, time or datetime in the
     * formats shown above.
     *
     * # Errors
     *
     * - `"DateTimeRangeError"` - One of the values used to create
     *   the date or time is outside Excel's allowed ranges.
     * - `"DateTimeParseError"` - The input string couldn't be
     *   parsed into a date/time.
     *
     * # Examples
     *
     * The following example demonstrates writing datetimes parsed from
     * strings.
     *
     * ```ts
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("hh:mm:ss");
     * const format2 = new Format().setNumFormat("yyyy-mm-dd");
     * const format3 = new Format().setNumFormat("yyyy-mm-dd hh:mm:ss");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create different datetime objects.
     * const datetime1 = ExcelDateTime.parseFromStr("12:30");
     * const datetime2 = ExcelDateTime.parseFromStr("12:30:45");
     * const datetime3 = ExcelDateTime.parseFromStr("12:30:45.5");
     * const datetime4 = ExcelDateTime.parseFromStr("2023-01-31");
     * const datetime5 = ExcelDateTime.parseFromStr("2023-01-31 12:30:45");
     * const datetime6 = ExcelDateTime.parseFromStr("2023-01-31T12:30:45Z");
     *
     * // Write the datetime with different Excel formats.
     * worksheet.writeWithFormat(0, 0, datetime1, format1);
     * worksheet.writeWithFormat(1, 0, datetime2, format1);
     * worksheet.writeWithFormat(2, 0, datetime3, format1);
     * worksheet.writeWithFormat(3, 0, datetime4, format2);
     * worksheet.writeWithFormat(4, 0, datetime5, format3);
     * worksheet.writeWithFormat(5, 0, datetime6, format3);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/datetime_parse_from_str.png">
     */
    static parseFromStr(datetime: string): ExcelDateTime;
    /**
     * Convert the `ExcelDateTime` to an Excel serial date.
     *
     * An Excel serial date is a f64 number that represents the time since the
     * Excel epoch. This method is mainly used internally when converting an
     * `ExcelDateTime` instance to an Excel datetime. The method is exposed
     * publicly to allow some limited manipulation of the date/time in
     * conjunction with
     * {@link ExcelDateTime.fromSerialDatetime}.
     *
     * # Examples
     *
     * The following example demonstrates the `ExcelDateTime` `toExcel()`
     * method.
     */
    toExcel(): number;
}

/**
 * The `FilterCondition` class is used to define autofilter rules.
 *
 * Autofilter rules are associated with ranges created using
 * {@link Worksheet#autofilter}.
 *
 * Excel supports two main types of filter conditions. The first, and most
 * common, is a list filter where the user selects the items to filter from a
 * list of all the values in the column range:
 *
 * <img src="https://rustxlsxwriter.github.io/images/autofilter_list.png">
 *
 * The other main type of filter is a custom filter where the user can specify
 * 1 or 2 conditions like ">= 4000" and "<= 6000":
 *
 * <img src="https://rustxlsxwriter.github.io/images/autofilter_custom.png">
 *
 * In Excel these are mutually exclusive and you will need to choose one or the
 * other via the {@link FilterCondition}
 * {@link FilterCondition#addListFilter} and
 * {@link FilterCondition#addCustomFilter} methods.
 *
 * # Examples
 *
 * The following example demonstrates setting an autofilter with a list filter
 * condition.
 *
 * ```ts
 * // Set a filter condition to only show cells matching "East" in the first
 * // column.
 * const filterCondition = new FilterCondition().addListFilter("East");
 * worksheet.filterColumn(0, filterCondition);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column1.png">
 *
 * The following example demonstrates setting an autofilter with multiple list
 * filter conditions.
 *
 * ```ts
 * // Set a filter condition to only show cells matching "East", "West" or
 * // "South" in the first column.
 * const filterCondition = new FilterCondition().addListFilter("East").addListFilter("West").addListFilter("South");
 * worksheet.filterColumn(0, filterCondition);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column2.png">
 *
 * The following example demonstrates setting an autofilter with a list filter
 * for blank cells.
 *
 * ```ts
 * // Set a filter condition to only show cells matching blanks.
 * const filterCondition = new FilterCondition().addListBlanksFilter();
 *
 * worksheet.filterColumn(0, filterCondition);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column3.png">
 *
 * The following example demonstrates setting an autofilter with different list
 * filter conditions in separate columns.
 *
 * ```ts
 * // Set a filter condition for 2 separate columns.
 * const filterCondition1 = new FilterCondition().addListFilter("East");
 * worksheet.filterColumn(0, filterCondition1);
 *
 * const filterCondition2 = new FilterCondition().addListFilter(3000);
 * worksheet.filterColumn(1, filterCondition2);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column4.png">
 *
 * The following example demonstrates setting an autofilter for a custom number
 * filter.
 *
 * ```ts
 * // Set a custom number filter.
 * const filterCondition = new FilterCondition().addCustomFilter("GreaterThan", 4000);
 * worksheet.filterColumn(1, filterCondition);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column5.png">
 *
 * The following example demonstrates setting an autofilter for two custom
 * number filters to create a "between" condition.
 *
 * ```ts
 * // Set two custom number filters in a "between" configuration.
 * const filterCondition = new FilterCondition().addCustomFilter("GreaterThanOrEqualTo", 4000).addCustomFilter("LessThanOrEqualTo", 8000);
 * worksheet.filterColumn(1, filterCondition);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column6.png">
 *
 * The following example demonstrates setting an autofilter to show all the
 * non-blank values in a column. This can be done in 2 ways: by adding a filter
 * for each district string/number in the column or since that may be difficult
 * to figure out programmatically you can set a custom filter. Excel uses both
 * of these methods depending on the data being filtered.
 *
 * ```ts
 * // Filter non-blanks by filtering on all the unique non-blank
 * // strings/numbers in the column.
 * let filterCondition = new FilterCondition().addListFilter("East").addListFilter("West").addListFilter("North").addListFilter("South");
 * worksheet.filterColumn(0, filterCondition);
 *
 * // Or you can add a simpler custom filter to get the same result.
 *
 * // Set a custom number filter of `!= " "` to filter non blanks.
 * filterCondition = new FilterCondition().addCustomFilter("NotEqualTo", " ");
 * worksheet.filterColumn(0, filterCondition);
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column7.png">
 */
export class FilterCondition {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Add an "or" logical condition for two custom filters.
     *
     * When two conditions are specified, like the example above, the logical
     * operator defaults to "and", as in Excel. However, you can use the
     * {@link FilterCondition#addCustomBooleanOr} method
     * to get an "or" logical condition.
     */
    addCustomBooleanOr(): FilterCondition;
    /**
     * Add a custom filter condition.
     *
     * Add a custom filter to a column in an autofilter range. Excel only
     * allows two custom conditions, so this method can only be called twice.
     *
     * When two conditions are specified, like the example below, the logical
     * operator defaults to "and", as in Excel. However, you can use the
     * {@link FilterCondition#addCustomBooleanOr} method
     * below to get an "or" logical condition.
     *
     * # Parameters
     *
     * - `value`: The value can be a `string`,`number` or `number` type for which the
     *   `IntoFilterData` trait is implemented.
     * - `criteria`: The criteria/operator to use in the filter as defined by
     *   the {@link FilterCriteria} class.
     *
     * # Examples
     *
     * The following example demonstrates setting an autofilter for two custom
     * number filters to create a "between" condition.
     *
     * ```ts
     * // Set two custom number filters in a "between" configuration.
     * const filterCondition = new FilterCondition().addCustomFilter("GreaterThanOrEqualTo", 4000).addCustomFilter("LessThanOrEqualTo", 8000);
     * worksheet.filterColumn(1, filterCondition);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column6.png">
     */
    addCustomFilter(criteria: FilterCriteria, value: string | number): FilterCondition;
    /**
     * Add a list filter to filter on blanks.
     *
     * Add a filter condition to a list filter to show blank cells. For
     * autofilters Excel treats empty or whitespace only cells as "Blank".
     *
     * Filtering non-blanks can be done in two ways. See the second example
     * below.
     *
     * # Examples
     *
     * The following example demonstrates setting an autofilter with a list
     * filter for blank cells.
     *
     * ```ts
     * // Set a filter condition to only show cells matching blanks.
     * const filterCondition = new FilterCondition().addListBlanksFilter();
     *
     * worksheet.filterColumn(0, filterCondition);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column3.png">
     *
     * The following example demonstrates does the opposite of the previous
     * example, it sets an autofilter to show all the non-blank values in a
     * column. This can be done in two ways: by adding a filter for each district
     * string/number in the column or since that may be difficult to figure out
     * programmatically you can set a custom filter. Excel uses both of these
     * methods depending on the data being filtered.
     *
     * ```ts
     * // Filter non-blanks by filtering on all the unique non-blank
     * // strings/numbers in the column.
     * let filterCondition = new FilterCondition().addListFilter("East").addListFilter("West").addListFilter("North").addListFilter("South");
     * worksheet.filterColumn(0, filterCondition);
     *
     * // Or you can add a simpler custom filter to get the same result.
     *
     * // Set a custom number filter of `!= " "` to filter non blanks.
     * filterCondition = new FilterCondition().addCustomFilter("NotEqualTo", " ");
     * worksheet.filterColumn(0, filterCondition);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column7.png">
     */
    addListBlanksFilter(): FilterCondition;
    /**
     * Add a list filter condition.
     *
     * Add a list filter to a column in an autofilter range. This method can be
     * called multiple times to add multiple "equal to" filter conditions with
     * a boolean "or". So in the example below the the equivalent Rust
     * expression for the filter condition would be: `value == "East" || value
     * == "West" || value == "South"`.
     *
     * # Parameters
     *
     * - `value`: The value can be a `string`,`number` or `number` type for which the
     *   `IntoFilterData` trait is implemented.
     *
     * # Examples
     *
     * The following example demonstrates setting an autofilter with multiple
     * list filter conditions.
     *
     * ```ts
     * // Set a filter condition to only show cells matching "East", "West" or
     * // "South" in the first column.
     * const filterCondition = new FilterCondition().addListFilter("East").addListFilter("West").addListFilter("South");
     * worksheet.filterColumn(0, filterCondition);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column2.png">
     */
    addListFilter(value: string | number): FilterCondition;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): FilterCondition;
    /**
     * Create a new `FilterCondition` class to define autofilter rules
     * associated with an {@link Worksheet#autofilter}
     * range and the the {@link Worksheet#filterColumn}
     * method.
     *
     * See the examples above.
     */
    constructor();
}

/**
 * The `Format` class is used to define cell formatting for data in a
 * worksheet.
 *
 * The properties of a cell that can be formatted include: fonts, colors,
 * patterns, borders, alignment and number formatting.
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_intro.png">
 *
 * The output file above was created with the following code:
 *
 * ```ts
 * import { Format, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet.
 * const worksheet = workbook.addWorksheet();
 *
 * // Make the first column wider for clarity.
 * worksheet.setColumnWidth(0, 14);
 *
 * // Create some sample formats to display
 * const format1 = new Format().setFontName("Arial");
 * worksheet.writeWithFormat(0, 0, "Fonts", format1);
 *
 * const format2 = new Format().setFontName("Algerian").setFontSize(14);
 * worksheet.writeWithFormat(1, 0, "Fonts", format2);
 *
 * const format3 = new Format().setFontName("Comic Sans MS");
 * worksheet.writeWithFormat(2, 0, "Fonts", format3);
 *
 * const format4 = new Format().setFontName("Edwardian Script ITC");
 * worksheet.writeWithFormat(3, 0, "Fonts", format4);
 *
 * const format5 = new Format().setFontColor("Red");
 * worksheet.writeWithFormat(4, 0, "Font color", format5);
 *
 * const format6 = new Format().setBackgroundColor({ RGB: 0xDAA520 });
 * worksheet.writeWithFormat(5, 0, "Fills", format6);
 *
 * const format7 = new Format().setBorder("Thin");
 * worksheet.writeWithFormat(6, 0, "Borders", format7);
 *
 * const format8 = new Format().setBold();
 * worksheet.writeWithFormat(7, 0, "Bold", format8);
 *
 * const format9 = new Format().setItalic();
 * worksheet.writeWithFormat(8, 0, "Italic", format9);
 *
 * const format10 = new Format().setBold().setItalic();
 * worksheet.writeWithFormat(9, 0, "Bold and Italic", format10);
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * # Contents
 *
 * - [Creating and using a Format object](#creating-and-using-a-format-object)
 * - [Format methods and Format
 *   properties](#format-methods-and-format-properties)
 * - [Format Colors](#format-colors)
 * - [Format Defaults](#format-defaults)
 * - [Row and Column Formats](#row-and-column-formats)
 * - [Number Format Categories](#number-format-categories)
 * - [Number Formats in Different
 *   Locales](#number-formats-in-different-locales)
 * - [API](#implementations)
 *
 * # Creating and using a Format object
 *
 * Formats are created by calling the {@link Format | `new Format()`} method and properties as
 * set using the various methods shown is this section of the document. Once
 * the Format has been created it can be passed to one of the worksheet
 * `write_*()` methods. Multiple properties can be set by chaining them
 * together:
 *
 * ```ts
 * // Create a new format and set some properties.
 * const format = new Format().setBold().setItalic().setFontColor("Red");
 *
 * worksheet.writeWithFormat(0, 0, "Hello", format);
 * ```
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_create.png">
 *
 * Formats can be cloned in the usual way:
 *
 * ```ts
 * const format1 = new Format().setBold();
 *
 * // Clone a new format and set some properties.
 * const format2 = format1.clone().setFontColor("Blue");
 *
 * worksheet.writeWithFormat(0, 0, "Hello", format1);
 * worksheet.writeWithFormat(1, 0, "Hello", format2);
 * ```
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_clone.png">
 *
 * You can also merge two formats into a new combined format using the
 * {@link Format#merge} method, as shown in the example below. The example also
 * demonstrates that properties in the primary format take precedence.
 *
 * ```ts
 * // Add some formats.
 * const format1 = new Format().setFontColor("006100").setBold();
 * const format2 = new Format().setFontColor("9C0006").setItalic();
 *
 * // Create new formats based on a merge of two formats.
 * const merged1 = format1.merge(format2);
 * const merged2 = format2.merge(format1);
 *
 * // Write some strings with the formats.
 * worksheet.writeWithFormat(0, 0, "Format 1: green and bold", format1);
 * worksheet.writeWithFormat(1, 0, "Format 2: red and italic", format2);
 * worksheet.writeWithFormat(3, 0, "Merged 2 into 1", merged1);
 * worksheet.writeWithFormat(4, 0, "Merged 1 into 2", merged2);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_merge2.png">
 *
 * # Format methods and Format properties
 *
 * The following table shows the Excel format categories, in the order shown in
 * the Excel "Format Cell" dialog, and the equivalent `wasm-xlsxwriter` Format
 * method:
 *
 * | Category        | Description           |  Method Name                             |
 * | :-------------- | :-------------------- |  :-------------------------------------- |
 * | **Number**      | Numeric format        |  {@link Format#setNumFormat}            |
 * | **Alignment**   | Horizontal align      |  {@link Format#setAlign}                 |
 * |                 | Vertical align        |  {@link Format#setAlign}                 |
 * |                 | Rotation              |  {@link Format#setRotation}              |
 * |                 | Text wrap             |  {@link Format#setTextWrap}             |
 * |                 | Indentation           |  {@link Format#setIndent}                |
 * |                 | Reading direction     |  {@link Format#setReadingDirection}     |
 * |                 | Shrink to fit         |  {@link Format#setShrink}                |
 * | **Font**        | Font type             |  {@link Format#setFontName}             |
 * |                 | Font size             |  {@link Format#setFontSize}             |
 * |                 | Font color            |  {@link Format#setFontColor}            |
 * |                 | Bold                  |  {@link Format#setBold}                  |
 * |                 | Italic                |  {@link Format#setItalic}                |
 * |                 | Underline             |  {@link Format#setUnderline}             |
 * |                 | Strikethrough         |  {@link Format#setFontStrikethrough}    |
 * |                 | Super/Subscript       |  {@link Format#setFontScript}           |
 * | **Border**      | Cell border           |  {@link Format#setBorder}                |
 * |                 | Bottom border         |  {@link Format#setBorderBottom}         |
 * |                 | Top border            |  {@link Format#setBorderTop}            |
 * |                 | Left border           |  {@link Format#setBorderLeft}           |
 * |                 | Right border          |  {@link Format#setBorderRight}          |
 * |                 | Border color          |  {@link Format#setBorderColor}          |
 * |                 | Bottom color          |  {@link Format#setBorderBottomColor}   |
 * |                 | Top color             |  {@link Format#setBorderTopColor}      |
 * |                 | Left color            |  {@link Format#setBorderLeftColor}     |
 * |                 | Right color           |  {@link Format#setBorderRightColor}    |
 * |                 | Diagonal border       |  {@link Format#setBorderDiagonal}       |
 * |                 | Diagonal border color |  {@link Format#setBorderDiagonalColor} |
 * |                 | Diagonal border type  |  {@link Format#setBorderDiagonalType}  |
 * | **Fill**        | Cell pattern          |  {@link Format#setPattern}               |
 * |                 | Background color      |  {@link Format#setBackgroundColor}      |
 * |                 | Foreground color      |  {@link Format#setForegroundColor}      |
 * | **Protection**  | Unlock cells          |  {@link Format#setUnlocked}              |
 * |                 | Hide formulas         |  {@link Format#setHidden}                |
 *
 * # Format Colors
 *
 * Format property colors are specified by using the {@link Color} enum with a Html
 * style RGB integer value or a limited number of defined colors:
 *
 * ```ts
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * const format1 = new Format().setFontColor("Red");
 * const format2 = new Format().setFontColor("Green");
 * const format3 = new Format().setFontColor({ RGB: 0x4F026A });
 * const format4 = new Format().setFontColor({ RGB: 0x73CC5F });
 * const format5 = new Format().setFontColor({ RGB: 0xFFACFF });
 * const format6 = new Format().setFontColor({ RGB: 0xCC7E16 });
 *
 * const worksheet = workbook.addWorksheet();
 * worksheet.writeWithFormat(0, 0, "Red", format1);
 * worksheet.writeWithFormat(1, 0, "Green", format2);
 * worksheet.writeWithFormat(2, 0, "#4F026A", format3);
 * worksheet.writeWithFormat(3, 0, "#73CC5F", format4);
 * worksheet.writeWithFormat(4, 0, "#FFACFF", format5);
 * worksheet.writeWithFormat(5, 0, "#CC7E16", format6);
 * ```
 *
 * <img src="https://rustxlsxwriter.github.io/images/enum_xlsxcolor.png">
 *
 * # Format Defaults
 *
 * The default Excel 365 cell format is a font setting of Calibri size 11 with
 * all other properties turned off.
 *
 * It is occasionally useful to use a default format with a method that
 * requires a format but where you don't actually want to change the
 * formatting.
 *
 * ```ts
 * // Create a new default format.
 * const format = new Format();
 *
 * // These methods calls are equivalent.
 * worksheet.write(0, 0, "Hello");
 * worksheet.writeWithFormat(1, 0, "Hello", format);
 * ```
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_default.png">
 *
 * # Row and Column Formats
 *
 * Formatting can be applied to rows and columns in a worksheet using the
 * {@link Worksheet#setRowFormat} and
 * {@link Worksheet#setColumnFormat}
 * methods. The `wasm-xlsxwriter` library ensures that the row and column
 * formats are applied to any cells in the row or column that contain data but
 * don't have an explicit format. It also ensures that the cell at the
 * intersection of a row and column format inherits the properties of both
 * formats, like in Excel:
 *
 * ```ts
 * // Add some formats.
 * const red = new Format().setFontColor("9C0006");
 * const bold = new Format().setBold();
 *
 * // Set some row and column formats.
 * worksheet.setRowFormat(2, bold);
 * worksheet.setColumnFormat(2, red);
 *
 * // Write some strings without explicit formats.
 * worksheet.write(0, 2, "C1");
 * worksheet.write(2, 0, "A3");
 * worksheet.write(2, 2, "C3");
 * ```
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_merge3.png">
 *
 * It should be noted that the intersection format (in cell C3 in the example
 * above) requires that the row and column formats are set before data is
 * written to the intersection cell. This restriction doesn't apply to
 * non-intersection row and column cells.
 *
 * # Number Format Categories
 *
 * The {@link Format#setNumFormat} method is used to set the number format for
 * numbers used with
 * {@link Worksheet#writeWithFormat}
 * and
 * {@link Worksheet#writeNumberWithFormat}:
 *
 * ```ts
 * import { Format, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet.
 * const worksheet = workbook.addWorksheet();
 *
 * // Add a format.
 * const currencyFormat = new Format().setNumFormat("$#,##0.00");
 *
 * worksheet.writeWithFormat(0, 0, 1234.56, currencyFormat);
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * If the number format you use is the same as one of Excel's built in number
 * formats then it will have a number category other than "General" or
 * "Number". The Excel number categories are:
 *
 * - General
 * - Number
 * - Currency
 * - Accounting
 * - Date
 * - Time
 * - Percentage
 * - Fraction
 * - Scientific
 * - Text
 * - Custom
 *
 * In the case of the example above the formatted output shows up as a Number
 * category:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_currency1.png">
 *
 * If we wanted to have the number format display as a different category, such
 * as Currency, then would need to match the number format string used in the
 * code with the number format used by Excel. The easiest way to do this is to
 * open the Number Formatting dialog in Excel and set the required format:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_currency2.png">
 *
 * Then, while still in the dialog, change to Custom. The format displayed is
 * the format used by Excel.
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_currency3.png">
 *
 * If we put the format that we found (`"[$$-409]#,##0.00"`) into our previous
 * example and rerun it we will get a number format in the Currency category:
 *
 * ```ts
 * const currencyFormat = new Format().setNumFormat("[$$-409]#,##0.00");
 *
 * worksheet.writeWithFormat(0, 0, 1234.56, currencyFormat);
 * ```
 *
 * That give us the following updated output. Note that the number category is
 * now shown as Currency:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_currency4.png">
 *
 * The same process can be used to find format strings for "Date" or
 * "Accountancy" formats.
 *
 * # Number Formats in Different Locales
 *
 * As shown in the previous section the `format.set_num_format()` method is
 * used to set the number format for `wasm-xlsxwriter` formats. A common use
 * case is to set a number format with a "grouping/thousands" separator and a
 * "decimal" point:
 *
 * ```ts
 * import { Format, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet.
 * const worksheet = workbook.addWorksheet();
 *
 * // Add a format.
 * const currencyFormat = new Format().setNumFormat("#,##0.00");
 *
 * worksheet.writeWithFormat(0, 0, 1234.56, currencyFormat);
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * In the US locale (and some others) where the number "grouping/thousands"
 * separator is `","` and the "decimal" point is `"."` which would be shown in
 * Excel as:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_currency5.png">
 *
 * In other locales these values may be reversed or different. They are
 * generally set in the "Region" settings of Windows or Mac OS.  Excel handles
 * this by storing the number format in the file format in the US locale, in
 * this case `#,##0.00`, but renders it according to the regional settings of
 * the host OS. For example, here is the same, unmodified, output file shown
 * above in a German locale:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_currency6.png">
 *
 * And here is the same file in a Russian locale. Note the use of a space as
 * the "grouping/thousands" separator:
 *
 * <img src="https://rustxlsxwriter.github.io/images/format_currency7.png">
 *
 * In order to replicate Excel's behavior all `wasm-xlsxwriter` programs should
 * use US locale formatting which will then be rendered in the settings of your
 * host OS.
 */
export class Format {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Format;
    /**
     * Merge two formats into a new combined Format.
     *
     * The method returns a new Format object that is a combination of two
     * formats.
     *
     * Precedence is given to the properties of the primary format that have
     * been set. The primary format is the calling format. The order of
     * precedence can be reversed by reversing the order of the primary and
     * secondary formats, see the second example below.
     *
     * # Parameters
     *
     * - `other`: A Format object to merge with the primary Format.
     *
     * # Examples
     *
     * The following example demonstrates creating a format that is a
     * combination of two formats.
     *
     * ```ts
     * // Add a format. Green fill with dark green text.
     * const format1 = new Format().setFontColor("006100").setBackgroundColor("C6EFCE");
     *
     * // Add a format. Bold and italic.
     * const format2 = new Format().setBold().setItalic();
     *
     * // Create a new format based on a merge of two formats.
     * const merged = format1.merge(format2);
     *
     * // Write some strings with the formats.
     * worksheet.writeWithFormat(0, 0, "Format 1", format1);
     * worksheet.writeWithFormat(2, 0, "Format 2", format2);
     * worksheet.writeWithFormat(4, 0, "Merged", merged);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_merge1.png">
     *
     * The following example demonstrates creating a format that is a
     * combination of two formats. This example demonstrates that
     * the properties in the primary format take precedence.
     *
     * ```ts
     * // Add some formats.
     * const format1 = new Format().setFontColor("006100").setBold();
     * const format2 = new Format().setFontColor("9C0006").setItalic();
     *
     * // Create new formats based on a merge of two formats.
     * const merged1 = format1.merge(format2);
     * const merged2 = format2.merge(format1);
     *
     * // Write some strings with the formats.
     * worksheet.writeWithFormat(0, 0, "Format 1: green and bold", format1);
     * worksheet.writeWithFormat(1, 0, "Format 2: red and italic", format2);
     * worksheet.writeWithFormat(3, 0, "Merged 2 into 1", merged1);
     * worksheet.writeWithFormat(4, 0, "Merged 1 into 2", merged2);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_merge2.png">
     */
    merge(other: Format): Format;
    /**
     * Create a new Format object.
     *
     * Create a new Format object to use with worksheet formatting.
     *
     * # Examples
     *
     * The following example demonstrates creating a new format.
     *
     * ```ts
     * import { Format } from "wasm-xlsxwriter";
     *
     * const format = new Format();
     * ```
     */
    constructor();
    /**
     * Set the Format alignment properties.
     *
     * This method is used to set the horizontal and vertical data alignment
     * within a cell.
     *
     * # Parameters
     *
     * - `align`: The vertical and or horizontal alignment direction as
     *   defined by the {@link FormatAlign} enum.
     *
     * # Examples
     *
     * The following example demonstrates setting various cell alignment
     * properties.
     *
     * ```ts
     * const format1 = new Format().setAlign("Center");
     *
     * const format2 = new Format().setAlign("Top").setAlign("Left");
     *
     * const format3 = new Format().setAlign("VerticalCenter").setAlign("Center");
     *
     * const format4 = new Format().setAlign("Bottom").setAlign("Right");
     *
     * worksheet.writeWithFormat(0, 0, "Center", format1);
     * worksheet.writeWithFormat(1, 0, "Top - Left", format2);
     * worksheet.writeWithFormat(2, 0, "Center - Center", format3);
     * worksheet.writeWithFormat(3, 0, "Bottom - Right", format4);
     * ```
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_align.png">
     */
    setAlign(align: FormatAlign): Format;
    /**
     * Set the Format pattern background color property.
     *
     * The `set_background_color` method can be used to set the background
     * color of a pattern. Patterns are defined via the [`Format::set_pattern`]
     * method. If a pattern hasn't been defined then a solid fill pattern is
     * used as the default.
     *
     * # Parameters
     *
     * - `color`: The background color property defined by a {@link Color} enum
     *   value or a type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * The following example demonstrates setting the cell background color,
     * with a default solid pattern.
     *
     * ```ts
     * const format1 = new Format().setBackgroundColor("Green");
     *
     * worksheet.writeWithFormat(0, 0, "Rust", format1);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_background_color.png">
     */
    setBackgroundColor(color: Color | number | (string & {})): Format;
    /**
     * Set the bold property for a Format font.
     *
     * # Examples
     *
     * The following example demonstrates setting the bold property for a format.
     *
     * ```ts
     * const format = new Format().setBold();
     *
     * worksheet.writeWithFormat(0, 0, "Hello", format);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_bold.png">
     */
    setBold(): Format;
    /**
     * Set the cell bottom border color.
     *
     * See {@link Format#setBorderColor} for details.
     *
     * # Parameters
     *
     * - `color`: The border color as defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setBorderBottomColor(color: Color | number | (string & {})): Format;
    /**
     * Set the cell bottom border style.
     *
     * See {@link Format#setBorder} for details.
     *
     * # Parameters
     *
     * - `border`: The border property as defined by a {@link FormatBorder} enum
     *   value.
     */
    setBorderBottom(border: FormatBorder): Format;
    /**
     * Set the Format border color property.
     *
     * Set the cell border color. Individual border elements can be configured
     * using the following methods with the same parameters:
     *
     * - {@link Format#setBorderTopColor}
     * - {@link Format#setBorderLeftColor}
     * - {@link Format#setBorderRightColor}
     * - {@link Format#setBorderBottomColor}
     *
     * # Parameters
     *
     * - `color`: The border color as defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * The following example demonstrates setting a cell border and color.
     *
     * ```ts
     * const format1 = new Format().setBorder("Thin").setBorderColor("Blue");
     *
     * const format2 = new Format().setBorder("Dotted").setBorderColor("Red");
     *
     * const format3 = new Format().setBorder("Double").setBorderColor("Green");
     *
     * worksheet.writeBlank(1, 1, format1);
     * worksheet.writeBlank(3, 1, format2);
     * worksheet.writeBlank(5, 1, format3);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_border_color.png">
     */
    setBorderColor(color: Color | number | (string & {})): Format;
    /**
     * Set the cell diagonal border color.
     *
     * See {@link Format#setBorderDiagonal} for details.
     *
     * # Parameters
     *
     * - `color`: The border color as defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setBorderDiagonalColor(color: Color | number | (string & {})): Format;
    /**
     * Set the cell diagonal border direction type.
     *
     * See {@link Format#setBorderDiagonal} for details.
     *
     * # Parameters
     *
     * - `border_type`: The diagonal border type as defined by a
     *   {@link FormatDiagonalBorder} enum value.
     */
    setBorderDiagonalType(border_type: FormatDiagonalBorder): Format;
    /**
     * Set the Format border diagonal property.
     *
     * Set the cell border diagonal line style. This method should be used in
     * conjunction with the {@link Format#setBorderDiagonalType} method to
     * set the diagonal type.
     *
     * # Parameters
     *
     * - `border`: The border property as defined by a {@link FormatBorder} enum
     *   value.
     *
     * # Examples
     *
     * The following example demonstrates setting cell diagonal borders.
     *
     * ```ts
     * const format1 = new Format().setBorderDiagonal("Thin").setBorderDiagonalType("BorderUp");
     *
     * const format2 = new Format().setBorderDiagonal("Thin").setBorderDiagonalType("BorderDown");
     *
     * const format3 = new Format().setBorderDiagonal("Thin").setBorderDiagonalType("BorderUpDown");
     *
     * const format4 = new Format().setBorderDiagonal("Thin").setBorderDiagonalType("BorderUpDown").setBorderDiagonalColor("Red");
     *
     * worksheet.writeBlank(1, 1, format1);
     * worksheet.writeBlank(3, 1, format2);
     * worksheet.writeBlank(5, 1, format3);
     * worksheet.writeBlank(7, 1, format4);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_border_diagonal.png">
     */
    setBorderDiagonal(border: FormatBorder): Format;
    /**
     * Set the cell left border color.
     *
     * See {@link Format#setBorderColor} for details.
     *
     * # Parameters
     *
     * - `color`: The border color as defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setBorderLeftColor(color: Color | number | (string & {})): Format;
    /**
     * Set the cell left border style.
     *
     * See {@link Format#setBorder} for details.
     *
     * # Parameters
     *
     * - `border`: The border property as defined by a {@link FormatBorder} enum
     *   value.
     */
    setBorderLeft(border: FormatBorder): Format;
    /**
     * Set the cell right border color.
     *
     * See {@link Format#setBorderColor} for details.
     *
     * # Parameters
     *
     * - `color`: The border color as defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setBorderRightColor(color: Color | number | (string & {})): Format;
    /**
     * Set the cell right border style.
     *
     * See {@link Format#setBorder} for details.
     *
     * # Parameters
     *
     * - `border`: The border property as defined by a {@link FormatBorder} enum
     *   value.
     */
    setBorderRight(border: FormatBorder): Format;
    /**
     * Set the cell top border color.
     *
     * See {@link Format#setBorderColor} for details.
     *
     * # Parameters
     *
     * - `color`: The border color as defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color}.
     */
    setBorderTopColor(color: Color | number | (string & {})): Format;
    /**
     * Set the cell top border style.
     *
     * See {@link Format#setBorder} for details.
     *
     * # Parameters
     *
     * - `border`: The border property as defined by a {@link FormatBorder} enum
     *   value.
     */
    setBorderTop(border: FormatBorder): Format;
    /**
     * Set the Format border property.
     *
     * Set the cell border style. Individual border elements can be configured
     * using the following methods with the same parameters:
     *
     * - {@link Format#setBorderTop}
     * - {@link Format#setBorderLeft}
     * - {@link Format#setBorderRight}
     * - {@link Format#setBorderColor}
     *
     * # Parameters
     *
     * - `border`: The border property as defined by a {@link FormatBorder} enum
     *   value.
     *
     * # Examples
     *
     * The following example demonstrates setting a cell border.
     *
     * ```ts
     * const format1 = new Format().setBorder("Thin");
     * const format2 = new Format().setBorder("Dotted");
     * const format3 = new Format().setBorder("Double");
     *
     * worksheet.writeBlank(1, 1, format1);
     * worksheet.writeBlank(3, 1, format2);
     * worksheet.writeBlank(5, 1, format3);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_border.png">
     */
    setBorder(border: FormatBorder): Format;
    /**
     * Set the Format property to show a checkbox in a cell.
     *
     * This format property can be used with a cell that contains a boolean
     * value to display it as a checkbox. This property isn't required very
     * often and it is generally easier to create a checkbox using the
     * {@link Worksheet#insertCheckbox}
     * method.
     */
    setCheckbox(): Format;
    /**
     * Set the Format font character set property.
     *
     * Set the font character. This function is implemented for completeness
     * but is rarely used in practice.
     *
     * # Parameters
     *
     * - `font_charset`: The font character set property.
     */
    setFontCharset(font_charset: number): Format;
    /**
     * Set the color property for the Format font.
     *
     * The `setFontColor()` method is used to set the font color in a cell.
     * To set the color of a cell background use the `setBgColor()` and
     * `setPattern()` methods.
     *
     * # Parameters
     *
     * - `color`: The font color property defined by a {@link Color} enum
     *   value.
     *
     * # Examples
     *
     * The following example demonstrates setting the italic property for a
     * format.
     *
     * ```ts
     * const format = new Format().setFontColor("Red");
     *
     * worksheet.writeWithFormat(0, 0, "Wheelbarrow", format);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_font_color.png">
     */
    setFontColor(color: Color | number | (string & {})): Format;
    /**
     * Set the Format font family property.
     *
     * Set the font family. This is usually an integer in the range 1-4. This
     * function is implemented for completeness but is rarely used in practice.
     *
     * # Parameters
     *
     * - `font_family`: The font family property.
     */
    setFontFamily(font_family: number): Format;
    /**
     * Set the Format font name property.
     *
     * Set the font for a cell format.
     *
     * # Parameters
     *
     * - `font_name`: The font name property.
     *
     * # Examples
     *
     * The following example demonstrates setting the font name/type for a
     * format.
     *
     * ```ts
     * const format = new Format().setFontName("Avenir Black Oblique");
     *
     * worksheet.writeWithFormat(0, 0, "Avenir Black Oblique", format);
     * ```
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_font_name.png">
     */
    setFontName(font_name: string): Format;
    /**
     * Set the Format font scheme property.
     *
     * This method can be used to indicate that a font is part of a theme using
     * `"Body"`. The theme must also contain the appropriate font
     * for this to work.
     *
     * This method can also be used to indicate that a font is not part of a
     * theme, for example, if you wished to use a "Calibri" font that is not
     * connected to the theme and which will not change if the theme is
     * changed.
     *
     * See also
     * `Workbook.useCustomTheme()` and
     * {@link Workbook#setDefaultFormat}.
     *
     * # Parameters
     *
     * - `scheme`: The {@link FontScheme} property.
     */
    setFontScheme(scheme: FontScheme): Format;
    /**
     * Set the Format font super/subscript property.
     *
     * This feature is generally only useful when using a font in a "rich"
     * string. See
     * {@link Worksheet#writeRichString}.
     *
     * # Parameters
     *
     * - `font_script`: The font superscript or subscript property via a
     *   {@link FormatScript} enum.
     */
    setFontScript(font_script: FormatScript): Format;
    /**
     * Set the Format font size property.
     *
     * Set the font size of the cell format. The size is generally an integer
     * value but Excel allows x.5 values (hence the property is a f64 or
     * types that can convert `Into` a f64).
     *
     * Excel adjusts the height of a row to accommodate the largest font size
     * in the row.
     *
     * # Parameters
     *
     * - `font_size`: The font size property.
     *
     * # Examples
     *
     * The following example demonstrates setting the font size for a format.
     *
     * ```ts
     * const format = new Format().setFontSize(30);
     *
     * worksheet.writeWithFormat(0, 0, "Font Size 30", format);
     * ```
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_font_size.png">
     */
    setFontSize(font_size: number): Format;
    /**
     * Set the Format font strikethrough property.
     *
     * # Examples
     *
     * The following example demonstrates setting the text strikethrough
     * property for a format.
     *
     * ```ts
     * const format = new Format().setFontStrikethrough();
     *
     * worksheet.writeWithFormat(0, 0, "Strikethrough Text", format);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_font_strikethrough.png">
     */
    setFontStrikethrough(): Format;
    /**
     * Set the Format pattern foreground color property.
     *
     * The `set_foreground_color` method can be used to set the
     * foreground/pattern color of a pattern. Patterns are defined via the
     * [`Format::set_pattern`] method.
     *
     * # Parameters
     *
     * - `color`: The foreground color property defined by a {@link Color} enum
     *   value or a type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * The following example demonstrates setting the foreground/pattern color.
     *
     * ```ts
     * const format1 = new Format().setBackgroundColor("Yellow").setForegroundColor("Red").setPattern("DarkVertical");
     *
     * worksheet.writeBlank(0, 0, format1);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_foreground_color.png">
     */
    setForegroundColor(color: Color | number | (string & {})): Format;
    /**
     * Set the Format property to hide formulas in a cell.
     *
     * This method can be used to hide a formula while still displaying its
     * result. This is generally used to hide complex calculations from end
     * users who are only interested in the result. It only has an effect if
     * the worksheet has been protected using the
     * {@link Worksheet#protect} method.
     *
     * See the example above.
     */
    setHidden(): Format;
    /**
     * Set the hyperlink style.
     *
     * Set the hyperlink style for use with urls. This is usually set
     * automatically when writing urls without a format applied.
     */
    setHyperlink(): Format;
    /**
     * Set the Format indent property.
     *
     * This method can be used to indent text in a cell.
     *
     * Indentation is a horizontal alignment property. It can be used in Excel
     * in conjunction with the `"Left"`, `"Right"`
     * and `"Distributed"` alignments. It will override any other
     * horizontal properties that don't support indentation.
     *
     * # Parameters
     *
     * - `indent`: The indentation level for the cell.
     *
     * # Examples
     *
     * The following example demonstrates setting the indentation level for
     * cell text.
     *
     * ```ts
     * const format1 = new Format().setIndent(1);
     * const format2 = new Format().setIndent(2);
     *
     * worksheet.write(0, 0, "Indent 0");
     * worksheet.writeWithFormat(1, 0, "Indent 1", format1);
     * worksheet.writeWithFormat(2, 0, "Indent 2", format2);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_indent.png">
     */
    setIndent(indent: number): Format;
    /**
     * Set the italic property for the Format font.
     *
     * # Examples
     *
     * The following example demonstrates setting the italic property for a format.
     *
     * ```ts
     * const format = new Format().setItalic();
     *
     * worksheet.writeWithFormat(0, 0, "Hello", format);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_italic.png">
     */
    setItalic(): Format;
    /**
     * Set the locked Format property back to its default "on" state.
     *
     * The opposite of {@link Format#setUnlocked}.
     */
    setLocked(): Format;
    /**
     * Set the number format for a Format using a legacy format index.
     *
     * This method is similar to {@link Format#setNumFormat} except that it
     * uses an index to a limited number of Excel's built-in, and legacy,
     * number formats.
     *
     * Unless you need to specifically access one of Excel's built-in number
     * formats the {@link Format#setNumFormat} method is a better solution.
     * This method is mainly included for backward compatibility and
     * completeness.
     *
     * The Excel built-in number formats as shown in the table below:
     *
     * | Index | Format String                                        |
     * | :---- | :--------------------------------------------------- |
     * | 1     | `0`                                                  |
     * | 2     | `0.00`                                               |
     * | 3     | `#,##0`                                              |
     * | 4     | `#,##0.00`                                           |
     * | 5     | `($#,##0_);($#,##0)`                                 |
     * | 6     | `($#,##0_);[Red]($#,##0)`                            |
     * | 7     | `($#,##0.00_);($#,##0.00)`                           |
     * | 8     | `($#,##0.00_);[Red]($#,##0.00)`                      |
     * | 9     | `0%`                                                 |
     * | 10    | `0.00%`                                              |
     * | 11    | `0.00E+00`                                           |
     * | 12    | `# ?/?`                                              |
     * | 13    | `# ??/??`                                            |
     * | 14    | `m/d/yy`                                             |
     * | 15    | `d-mmm-yy`                                           |
     * | 16    | `d-mmm`                                              |
     * | 17    | `mmm-yy`                                             |
     * | 18    | `h:mm AM/PM`                                         |
     * | 19    | `h:mm:ss AM/PM`                                      |
     * | 20    | `h:mm`                                               |
     * | 21    | `h:mm:ss`                                            |
     * | 22    | `m/d/yy h:mm`                                        |
     * | ...   | ...                                                  |
     * | 37    | `(#,##0_);(#,##0)`                                   |
     * | 38    | `(#,##0_);[Red](#,##0)`                              |
     * | 39    | `(#,##0.00_);(#,##0.00)`                             |
     * | 40    | `(#,##0.00_);[Red](#,##0.00)`                        |
     * | 41    | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)`            |
     * | 42    | `_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)`         |
     * | 43    | `_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)`    |
     * | 44    | `_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)` |
     * | 45    | `mm:ss`                                              |
     * | 46    | `[h]:mm:ss`                                          |
     * | 47    | `mm:ss.0`                                            |
     * | 48    | `##0.0E+0`                                           |
     * | 49    | `@`                                                  |
     *
     * Notes:
     *
     *  - Numeric formats 23 to 36 are not documented by Microsoft and may
     *    differ in international versions. The listed date and currency
     *    formats may also vary depending on system settings.
     *  - The dollar sign in the above format appears as the defined local
     *    currency symbol.
     *  - These formats can also be set via
     *    {@link Format#setNumFormat}.
     *
     * # Parameters
     *
     * - `num_format_index`: The index to one of the inbuilt formats shown in
     *   the table above.
     *
     * # Examples
     *
     * The following example demonstrates setting the bold property for a
     * format.
     *
     * ```ts
     * const format = new Format().setNumFormatIndex(15);
     *
     * worksheet.writeWithFormat(0, 0, 44927.521, format);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_num_format_index.png">
     */
    setNumFormatIndex(num_format_index: number): Format;
    /**
     * Set the number format for a Format.
     *
     * This method is used to define the numerical format of a number in Excel.
     * It controls whether a number is displayed as an integer, a floating-point
     * number, a date, a currency value, or some other user-defined
     * format.
     *
     * See also [Number Format Categories] and [Number Formats in Different
     * Locales].
     *
     * [Number Format Categories]: https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Format.html#number-format-categories
     * [Number Formats in Different Locales]:
     *     https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Format.html#number-formats-in-different-locales
     *
     * # Parameters
     *
     * - `num_format`: The number format property.
     *
     * # Examples
     *
     * The following example demonstrates setting different types of Excel
     * number formatting.
     *
     * ```ts
     * const format1 = new Format().setNumFormat("0.00");
     * const format2 = new Format().setNumFormat("0.000");
     * const format3 = new Format().setNumFormat("#,##0");
     * const format4 = new Format().setNumFormat("#,##0.00");
     * const format5 = new Format().setNumFormat("mm/dd/yy");
     * const format6 = new Format().setNumFormat("mmm d yyyy");
     * const format7 = new Format().setNumFormat("d mmmm yyyy");
     * const format8 = new Format().setNumFormat("dd/mm/yyyy hh:mm AM/PM");
     *
     * worksheet.writeWithFormat(0, 0, 1.23456, format1);
     * worksheet.writeWithFormat(1, 0, 1.23456, format2);
     * worksheet.writeWithFormat(2, 0, 1234.56, format3);
     * worksheet.writeWithFormat(3, 0, 1234.56, format4);
     * worksheet.writeWithFormat(4, 0, 44927.521, format5);
     * worksheet.writeWithFormat(5, 0, 44927.521, format6);
     * worksheet.writeWithFormat(6, 0, 44927.521, format7);
     * worksheet.writeWithFormat(7, 0, 44927.521, format8);
     * ```
     *
     * Note how the numbers above have been displayed by Excel in the output
     * file according to the given number format:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_num_format.png">
     */
    setNumFormat(num_format: string): Format;
    /**
     * Set the Format pattern property.
     *
     * Set the pattern for a cell. The most commonly used pattern is
     * `"Solid"`.
     *
     * To set the pattern colors see {@link Format#setBackgroundColor} and
     * {@link Format#setForegroundColor}.
     *
     * # Parameters
     *
     * - `pattern`: The pattern property defined by a {@link FormatPattern} enum
     *   value.
     *
     * # Examples
     *
     * The following example demonstrates setting the cell pattern (with
     * colors).
     *
     * ```ts
     * const format1 = new Format().setBackgroundColor("Green").setPattern("Solid");
     *
     * const format2 = new Format().setBackgroundColor("Yellow").setForegroundColor("Red").setPattern("DarkVertical");
     *
     * worksheet.writeWithFormat(0, 0, "Rust", format1);
     * worksheet.writeBlank(1, 0, format2);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/format_set_pattern.png">
     */
    setPattern(pattern: FormatPattern): Format;
    /**
     * Set the `quote_prefix` property for a Format.
     *
     * Set the quote prefix property of a format to ensure a string is treated
     * as a string after editing. This is the same as prefixing the string with
     * a single quote in Excel. You don't need to add the quote to the string
     * but you do need to add the format.
     *
     * # Examples
     *
     * The following example demonstrates setting the quote prefix property for a
     * format.
     *
     * ```ts
     * const format = new Format().setQuotePrefix();
     *
     * // If the "=Hello" string was edited in Excel it would change into an
     * // invalid formula and raise an error. The quote prefix adds a virtual quote
     * // to the start of the string and prevents this from happening.
     * worksheet.writeWithFormat(0, 0, "=Hello", format);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_quote_prefix.png">
     */
    setQuotePrefix(): Format;
    /**
     * Set the Format text reading order property.
     *
     * Set the text reading direction. This is useful when creating Arabic,
     * Hebrew or other near or far eastern worksheets. It can be used in
     * conjunction with the Worksheet
     * {@link Worksheet#setRightToLeft} method
     * which changes the cell display direction of the worksheet.
     *
     * # Parameters
     *
     * - `reading_direction`: The reading order property, should be 0, 1, or
     *   2, where these values refer to:
     *
     *   0. The reading direction is determined heuristically by Excel
     *      depending on the text. This is the default option.
     *   1. The text is displayed Left-to-Right, like English.
     *   2. The text is displayed Right-to-Left, like Hebrew or Arabic.
     *
     * # Examples
     *
     * The following example demonstrates setting the text reading direction.
     * This is useful when creating Arabic, Hebrew or other near or far eastern
     * worksheets.
     *
     * ```ts
     * const format1 = new Format().setReadingDirection(1);
     * const format2 = new Format().setReadingDirection(2);
     *
     * worksheet.write(0, 0, "نص عربي / English text");
     * worksheet.writeWithFormat(1, 0, "نص عربي / English text", format1);
     * worksheet.writeWithFormat(2, 0, "نص عربي / English text", format2);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_reading_direction.png">
     */
    setReadingDirection(reading_direction: number): Format;
    /**
     * Set the Format rotation property.
     *
     * Set the rotation angle of the text in a cell. The rotation can be any
     * angle in the range -90 to 90 degrees, or 270 to indicate text where the
     * letters run from top to bottom.
     *
     * # Parameters
     *
     * - `rotation`: The rotation angle.
     *
     * # Examples
     *
     * The following example demonstrates setting text rotation for a cell.
     *
     * ```ts
     * const format1 = new Format().setRotation(30);
     * const format2 = new Format().setRotation(-30);
     * const format3 = new Format().setRotation(270);
     *
     * worksheet.writeWithFormat(0, 0, "Rust", format1);
     * worksheet.writeWithFormat(1, 0, "Rust", format2);
     * worksheet.writeWithFormat(2, 0, "Rust", format3);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_rotation.png">
     */
    setRotation(rotation: number): Format;
    /**
     * Set the Format shrink property.
     *
     * This method can be used to shrink text so that it fits in a cell
     *
     * # Examples
     *
     * The following example demonstrates setting the text shrink format.
     *
     * ```ts
     * const format1 = new Format().setShrink();
     *
     * worksheet.writeWithFormat(0, 0, "Shrink text to fit", format1);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_shrink.png">
     */
    setShrink(): Format;
    /**
     * Set the Format text wrap property.
     *
     * This method is used to turn on automatic text wrapping for text in a
     * cell. If you wish to control where the string is wrapped you can add
     * newlines to the text (see the example below).
     *
     * Excel generally adjusts the height of the cell to fit the wrapped text
     * unless a explicit row height has be set via
     * {@link Worksheet#setRowHeight}.
     *
     * # Examples
     *
     * The following example demonstrates setting an implicit (without newline)
     * text wrap and a user defined text wrap (with newlines).
     *
     * ```ts
     * const format1 = new Format().setTextWrap();
     *
     * worksheet.write(0, 0, "Some text that isn't wrapped");
     * worksheet.writeWithFormat(1, 0, "Some text that is wrapped", format1);
     * worksheet.writeWithFormat(2, 0, "Some text\nthat is\nwrapped\nat newlines", format1);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_text_wrap.png">
     */
    setTextWrap(): Format;
    /**
     * Set the underline properties for a format.
     *
     * The difference between a normal underline and an "accounting" underline
     * is that a normal underline only underlines the text/number in a cell
     * whereas an accounting underline underlines the entire cell width.
     *
     * # Parameters
     *
     * - `underline`: The underline type defined by a {@link FormatUnderline} enum
     *   value.
     *
     * # Examples
     *
     * The following example demonstrates setting underline properties for a
     * format.
     *
     * ```ts
     * const format1 = new Format().setUnderline("None");
     * const format2 = new Format().setUnderline("Single");
     * const format3 = new Format().setUnderline("Double");
     * const format4 = new Format().setUnderline("SingleAccounting");
     * const format5 = new Format().setUnderline("DoubleAccounting");
     *
     * worksheet.writeWithFormat(0, 0, "None", format1);
     * worksheet.writeWithFormat(1, 0, "Single", format2);
     * worksheet.writeWithFormat(2, 0, "Double", format3);
     * worksheet.writeWithFormat(3, 0, "Single Accounting", format4);
     * worksheet.writeWithFormat(4, 0, "Double Accounting", format5);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/format_set_underline.png">
     */
    setUnderline(underline: FormatUnderline): Format;
    /**
     * Set the Format cell unlocked state.
     *
     * This method can be used to allow modification of a cell in a protected
     * worksheet. In Excel, cell locking is turned on by default for all cells.
     * However, it only has an effect if the worksheet has been protected using
     * the {@link Worksheet#protect} method.
     *
     * # Examples
     *
     * Example of cell locking and formula hiding in an Excel worksheet
     * `wasm-xlsxwriter` library.
     *
     * ```ts
     * // Create some format objects.
     * const unlocked = new Format().setUnlocked();
     * const hidden = new Format().setHidden();
     *
     * // Protect the worksheet to turn on cell locking.
     * worksheet.protect();
     *
     * // Examples of cell locking and hiding.
     * worksheet.write(0, 0, "Cell B1 is locked. It cannot be edited.");
     * worksheet.writeFormula(0, 1, "=1+2");
     *
     * worksheet.write(1, 0, "Cell B2 is unlocked. It can be edited.");
     * worksheet.writeFormulaWithFormat(1, 1, "=1+2", unlocked);
     *
     * worksheet.write(2, 0, "Cell B3 is hidden. The formula isn't visible.");
     * worksheet.writeFormulaWithFormat(2, 1, "=1+2", hidden);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_worksheet_protection.png">
     */
    setUnlocked(): Format;
    /**
     * Unset the bold Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setBold}.
     */
    unsetBold(): Format;
    /**
     * Unset the `checkbox` Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setCheckbox}.
     */
    unsetCheckbox(): Format;
    /**
     * Unset the font strikethrough Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setFontStrikethrough}.
     */
    unsetFontStrikethrough(): Format;
    /**
     * Unset the hidden Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setHidden}.
     */
    unsetHidden(): Format;
    /**
     * Unset the hyperlink style. Doesn't reset the other properties.
     */
    unsetHyperlinkStyle(): Format;
    /**
     * Unset the italic Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setItalic}.
     */
    unsetItalic(): Format;
    /**
     * Unset the `quote_prefix` Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setQuotePrefix}.
     */
    unsetQuotePrefix(): Format;
    /**
     * Unset the shrink Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setShrink}.
     */
    unsetShrink(): Format;
    /**
     * Unset the text wrap Format property back to its default "off" state.
     *
     * The opposite of {@link Format#setTextWrap}.
     */
    unsetTextWrap(): Format;
}

/**
 * The `Formula` class is used to define a worksheet formula.
 *
 * The `Formula` class creates a formula type that can be used to write
 * worksheet formulas.
 *
 * In general, you would use the
 * {@link Worksheet#writeFormula} with a
 * string representation of the formula, like this:
 *
 * ```ts
 * worksheet.writeFormula(0, 0, "=10*B1 + C1");
 * ```
 *
 * The formula will then be displayed as expected in Excel:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/working_with_formulas1.png">
 *
 * To differentiate a formula from an ordinary string (for example,
 * when storing it in a data structure), you can also represent the formula with
 * a {@link Formula} class:
 *
 * ```ts
 * worksheet.writeFormula(0, 0, new Formula("=10*B1 + C1"));
 * ```
 *
 * Using a `Formula` class also allows you to write a formula using the
 * generic {@link Worksheet#write} method:
 *
 * ```ts
 * worksheet.write(0, 0, new Formula("=10*B1 + C1"));
 * ```
 *
 * As shown in the examples above, you can write a formula and expect to have
 * the result appear in Excel. However, there are a few potential issues and
 * differences that the user of `wasm-xlsxwriter` should be aware of. These are
 * explained in the sections below.
 *
 * # Formula Results
 *
 * The `wasm-xlsxwriter` library doesn't calculate the result of a formula and
 * instead stores the value "0" as the formula result. It then sets a global
 * flag in the XLSX file to indicate that all formulas and functions should be
 * recalculated when the file is opened.
 *
 * This works fine with Excel and the majority of spreadsheet applications.
 * However, applications that don't have a facility to calculate formulas will
 * only display the "0" result. Examples of such applications are Excel
 * viewers, PDF converters, and some mobile device applications.
 *
 * If required, it is also possible to specify the calculated result of the
 * formula using the {@link Worksheet#setFormulaResult} method or the
 * {@link Formula#setResult} method:
 *
 * ```ts
 * // Using the formula string syntax.
 * worksheet.writeFormula(0, 0, "1+1").setFormulaResult(0, 0, "2");
 *
 * // Or using a Formula type.
 * worksheet.writeFormula(1, 0, new Formula("2+2").setResult("4"));
 * ```
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_set_formula_result.png">
 *
 * One common spreadsheet application where the formula recalculation doesn't
 * work is `LibreOffice` (see the following [issue report]). If you wish to
 * force recalculation in `LibreOffice` you can use the
 * {@link Worksheet#setFormulaResultDefault} method to set the default result
 * to an empty string:
 *
 * ```ts
 * worksheet.setFormulaResultDefault("");
 * ```
 *
 * [issue report]: https://bugs.documentfoundation.org/show_bug.cgi?id=144819
 *
 * # Non US Excel functions and syntax
 *
 * Excel stores formulas in the format of the US English version, regardless of
 * the language or locale of the end-user's version of Excel. Therefore all
 * formula function names written using `wasm-xlsxwriter` must be in English.
 * In addition, formulas must be written with the US style separator/range
 * operator which is a comma (not semi-colon).
 *
 * Some examples of how formulas should and shouldn't be written are shown
 * below:
 *
 * ```ts
 * // OK.
 * worksheet.writeFormula(0, 0, "=SUM(1, 2, 3)");
 *
 * // Semi-colon separator. Causes Excel error on file opening.
 * worksheet.writeFormula(1, 0, "=SUM(1; 2; 3)");
 *
 * // French function name. Causes Excel error on file opening.
 * worksheet.writeFormula(2, 0, "=SOMME(1, 2, 3)");
 * ```
 *
 * If you have a non-English version of Excel you can use the following
 * multi-lingual [Formula Translator](http://en.excel-translator.de/language/)
 * to help you convert the formula. It can also replace semi-colons with
 * commas.
 *
 * # Dynamic Array support
 *
 * In Office 365 Excel introduced the concept of "Dynamic Arrays" and new
 * functions that use them. The new functions are:
 *
 * - `BYCOL`
 * - `BYROW`
 * - `CHOOSECOLS`
 * - `CHOOSEROWS`
 * - `DROP`
 * - `EXPAND`
 * - `GROUPBY`
 * - `FILTER`
 * - `HSTACK`
 * - `IMPORTCSV`
 * - `IMPORTTEXT`
 * - `LAMBDA`
 * - `MAKEARRAY`
 * - `MAP`
 * - `PIVOTBY`
 * - `RANDARRAY`
 * - `REDUCE`
 * - `REGEXEXTRACT`
 * - `SCAN`
 * - `SEQUENCE`
 * - `SORT`
 * - `SORTBY`
 * - `STOCKHISTORY`
 * - `SWITCH`
 * - `TAKE`
 * - `TEXTSPLIT`
 * - `TOCOL`
 * - `TOROW`
 * - `TRIMRANGE`
 * - `UNIQUE`
 * - `VSTACK`
 * - `WRAPCOLS`
 * - `WRAPROWS`
 * - `XLOOKUP`
 *
 * The following special case functions were also added with Dynamic Arrays:
 *
 * - `SINGLE`: Explained below in [The Implicit Intersection Operator
 *   `@`](#the-implicit-intersection-operator-)
 * - `ANCHORARRAY`:  Explained below in [The Spilled Range Operator
 *   `#`](#the-spilled-range-operator-)
 *
 * ## Dynamic Arrays - An introduction
 *
 * Dynamic arrays in Excel are ranges of return values that can change size
 * based on the results. For example, a function such as `FILTER()` returns an
 * array of values that can vary in size depending on the the filter results
 *
 * ```text
 * worksheet.write_dynamic_formula(1, 5, "=FILTER(A1:D17,C1:C17=K2)")?;
 * ```
 *
 * This formula gives the results shown in the image below. The dynamic range
 * here is "F2:I5" but it can vary based on the filter criteria.
 *
 * <img src="https://rustxlsxwriter.github.io/images/dynamic_arrays02.png">
 *
 * It is also possible to get dynamic array behavior with older Excel
 * functions. For example, the Excel function `"=LEN(A1)"` applies to a single
 * cell and returns a single value but it can also apply to a range of cells
 * and return a range of values using an array formula like `"{=LEN(A1:A3)}"`.
 * This type of "static" array behavior is referred to as a CSE
 * (Ctrl+Shift+Enter) formula and has existed in Excel since early versions. In
 * Office 365 Excel updated and extended this behavior to create the concept of
 * dynamic arrays. In Excel 365 you can now write the previous LEN function as
 * `"=LEN(A1:A3)"` and get a dynamic range of return values:
 *
 * <img src="https://rustxlsxwriter.github.io/images/intersection03.png">
 *
 * The difference between the two types of array functions is explained in the
 * Microsoft documentation on [Dynamic array formulas vs. legacy CSE array
 * formulas].
 *
 * In `wasm-xlsxwriter` you can use the {@link Worksheet#writeArrayFormula}
 * function to get a static/CSE range and
 * {@link Worksheet#writeDynamicArrayFormula} or
 * {@link Worksheet#writeDynamicFormula} to get a dynamic range.
 *
 * [Dynamic array formulas in Excel]:
 *     https://exceljet.net/dynamic-array-formulas-in-excel
 * [Dynamic array formulas vs. legacy CSE array formulas]:
 *     https://support.microsoft.com/en-us/office/dynamic-array-formulas-vs-legacy-cse-array-formulas-ca421f1b-fbb2-4c99-9924-df571bd4f1b4
 *
 * The `worksheet.write_dynamic_array_formula()` function takes a `(first_row,
 * first_col, last_row, last_col)` cell range to define the area that the
 * formula applies to. However, since the range is dynamic this generally won't
 * be known in advance in which case you can specify the range with the same
 * start and end cell. The following range is "F2:F2":
 *
 * ```text
 *     worksheet.write_dynamic_array_formula(1, 5, 1, 5, "=FILTER(A1:D17,C1:C17=K2)")?;
 * ```
 * As a syntactic shortcut you can use the `worksheet.write_dynamic_formula()`
 * function which only requires the start cell:
 *
 * ```text
 *    worksheet.write_dynamic_formula(1, 5, "=FILTER(A1:D17,C1:C17=K2)")?;
 * ```
 *
 * For a wider and more general introduction to dynamic arrays see the
 * following: [Dynamic array formulas in Excel].
 *
 * ## The Implicit Intersection Operator "@"
 *
 * The Implicit Intersection Operator, "@", is used by Excel 365 to indicate a
 * position in a formula that is implicitly returning a single value when a
 * range or an array could be returned.
 *
 * We can see how this operator works in practice by considering the formula we
 * used in the last section: `=LEN(A1:A3)`. In Excel versions without support
 * for dynamic arrays, i.e. prior to Excel 365, this formula would operate on a
 * single value from the input range and return a single value, like the
 * following in Excel 2011:
 *
 * <img src="https://rustxlsxwriter.github.io/images/intersection01.png">
 *
 * There is an implicit conversion here of the range of input values, "A1:A3",
 * to a single value "A1". Since this was the default behavior of older
 * versions of Excel this conversion isn't highlighted in any way. But if you
 * open the same file in Excel 365 it will appear as follows:
 *
 * <img src="https://rustxlsxwriter.github.io/images/intersection02.png">
 *
 * The result of the formula is the same (this is important to note) and it
 * still operates on, and returns, a single value. However the formula now
 * contains a "@" operator to show that it is implicitly using a single value
 * from the given range.
 *
 * In Excel 365, and with {@link Worksheet#writeDynamicFormula} in
 * `wasm-xlsxwriter`, it would operate on the entire range and return an array
 * of values:
 *
 * <img src="https://rustxlsxwriter.github.io/images/intersection03.png">
 *
 * If you are encountering the Implicit Intersection Operator "@" for the first
 * time then it is probably from a point of view of "why is Excel or
 * `wasm-xlsxwriter` putting @s in my formulas". In practical terms if you
 * encounter this operator, and you don't intend it to be there, then you
 * should probably write the formula as a CSE or dynamic array function using
 * {@link Worksheet#writeArrayFormula} or
 * {@link Worksheet#writeDynamicArrayFormula}
 *
 * A full explanation of this operator is given in the Microsoft documentation
 * on the [Implicit intersection operator: @].
 *
 * [Implicit intersection operator: @]:
 *     https://support.microsoft.com/en-us/office/implicit-intersection-operator-ce3be07b-0101-4450-a24e-c1c999be2b34?ui=en-us&rs=en-us&ad=us>
 *
 * One important thing to note is that the "@" operator isn't stored with the
 * formula. It is just displayed by Excel 365 when reading "legacy" formulas.
 * However, it is possible to write it to a formula, if necessary, using
 * `SINGLE()`. The rare cases where this may be necessary are shown in the
 * linked document in the previous paragraph.
 *
 * ## The Spilled Range Operator "#"
 *
 * In the sections above we saw that dynamic array formulas can return variable
 * sized ranges of results. The Excel documentation refers to this as a
 * "Spilled" range/array from the idea that the results spill into the required
 * number of cells. This is explained in the Microsoft documentation on
 * [Dynamic array formulas and spilled array behavior].
 *
 * [Dynamic array formulas and spilled array behavior]:
 *     https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531
 *
 * Since a spilled range is variable in size a new operator is required to
 * refer to the range. This operator is the [Spilled range operator] and it is
 * represented by "#". For example, the range `F2#` in the image below is used
 * to refer to a dynamic array returned by `UNIQUE()` in the cell `F2`:
 *
 * [Spilled range operator]:
 *     https://support.microsoft.com/en-us/office/spilled-range-operator-3dd5899f-bca2-4b9d-a172-3eae9ac22efd
 *
 * <img src="https://rustxlsxwriter.github.io/images/spill01.png">
 *
 * Unfortunately, Excel doesn't store the operator in the formula like this and
 * in `wasm-xlsxwriter` you need to use the explicit function `ANCHORARRAY()`
 * to refer to a spilled range. The example in the image above was generated
 * using the following formula:
 *
 * ```text
 *     worksheet.write_dynamic_formula(1, 9, "=COUNTA(ANCHORARRAY(F2))")?;
 * ```
 *
 * ## The Trim Range Operators
 *
 * Excel 365 has trim range operators that remove leading and/or trailing
 * blank cells from a range, like the [`TRIMRANGE()` function]:
 *
 * - `A1:.A10` - Trim trailing blank cells.
 * - `A1.:A10` - Trim leading blank cells.
 * - `A1.:.A10` - Trim leading and trailing blank cells.
 *
 * [`TRIMRANGE()` function]:
 *     https://support.microsoft.com/en-us/excel/functions/trimrange-function
 *
 * Excel doesn't store the formula like this. Instead it converts the
 * operators to hidden functions such as `_xlfn._TRO_TRAILING(A1:A10)`.
 * `wasm-xlsxwriter` does this conversion automatically, so you can use the
 * operators in formulas as you would in Excel:
 *
 * ```text
 *     worksheet.write_formula(0, 2, "=A1:.A10")?;
 *     worksheet.write_formula(0, 3, "=SUM($A$1.:.$A$10)")?;
 * ```
 *
 * The range references must be in upper case. Formulas that contain a trim
 * range are written as dynamic array formulas.
 *
 * ## The Excel 365 `LAMBDA()` function
 *
 * Recent versions of Excel 365 have introduced a powerful new function/feature
 * called `LAMBDA()`. This is similar to closure expressions in Rust or [lambda
 * expressions] in C++ (and other languages).
 *
 * [lambda expressions]:
 *     https://docs.microsoft.com/en-us/cpp/cpp/lambda-expressions-in-cpp?view=msvc-160
 *
 * Consider the following Excel example which converts the variable `temp` from
 * Fahrenheit to Celsius:
 *
 * ```text
 *     LAMBDA(temp, (5/9) * (temp-32))
 * ```
 *
 * This could be called in Excel with an argument:
 *
 * ```text
 *     =LAMBDA(temp, (5/9) * (temp-32))(212)
 * ```
 *
 * Or assigned to a defined name and called as a user defined function:
 *
 * ```text
 *     =ToCelsius(212)
 * ```
 *
 * A `wasm-xlsxwriter` example that replicates the described Excel
 * functionality is shown below:
 *
 * ```ts
 * import { Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Write a Lambda function to convert Fahrenheit to Celsius to a cell as a
 * // defined name and use that to calculate a value.
 * //
 * // Note that the formula name is prefixed with "_xlfn." (this is normally
 * // converted automatically by write_formula*() but isn't for defined names)
 * // and note that the lambda function parameters are prefixed with "_xlpm.".
 * // These prefixes won't show up in Excel.
 * workbook.defineName("ToCelsius", "=_xlfn.LAMBDA(_xlpm.temp, (5/9) * (_xlpm.temp-32))");
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Write the same Lambda function as a cell formula.
 * //
 * // Note that the lambda function parameters must be prefixed with "_xlpm.".
 * // These prefixes won't show up in Excel.
 * worksheet.writeFormula(0, 0, "=LAMBDA(_xlpm.temp, (5/9) * (_xlpm.temp-32))(32)");
 *
 * // The user defined name needs to be written explicitly as a dynamic array
 * // formula.
 * worksheet.writeDynamicFormula(1, 0, "=ToCelsius(212)");
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Note, that the formula name must have a `_xlfn.` prefix and the parameters
 * in the `LAMBDA()` function must have a `_xlpm.`  prefix for compatibility
 * with how the formulas are stored in Excel. These prefixes won't show up in
 * the formula, as shown in the image below.
 *
 * <img src="https://rustxlsxwriter.github.io/images/app_lambda.png">
 *
 * The `LET()` function is often used in conjunction with `LAMBDA()` to assign
 * names to calculation results.
 *
 * Functions such as `GROUPBY()`, `PIVOTBY()` and `BYROW()` can also take the
 * name of a function like `SUM` as an argument. In this case the function
 * name must have a `_xleta.` prefix, for compatibility with how the formulas
 * are stored in Excel:
 *
 * ```text
 * =GROUPBY(A1:A10, B1:B10, _xleta.SUM)
 * ```
 *
 * As with `_xlpm.`, the prefix won't show up in the formula in Excel.
 *
 * # Formulas added in Excel 2010 and later
 *
 * Excel 2010 and later versions added functions which weren't defined in the
 * original file specification. These functions are referred to by Microsoft as
 * "Future Functions". Examples of these functions are `ACOT`, `CHISQ.DIST.RT`
 * , `CONFIDENCE.NORM`, `STDEV.P`, `STDEV.S` and `WORKDAY.INTL`.
 *
 * Although these formulas are displayed as normal in Excel they are stored
 * with a prefix. For example `STDEV.S(B1:B5)` is stored in the Excel file as
 * `xlfn.STDEV.S(B1:B5)`. The `wasm-xlsxwriter` library makes these changes
 * automatically so in general you don't have to worry about this unless you
 * are dealing with features such as Lambda functions, see above. However, if
 * required you can manually prefix any required function with the `_xlfn.`
 * prefix.
 *
 * For completeness the following is a list of future functions based on the
 * [MS XLSX extensions documentation on future functions] and the more recent
 * [MS XLSX formulas grammar], plus newer functions verified against files
 * created by Excel.
 *
 * [MS XLSX extensions documentation on future functions]:
 *     https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf
 * [MS XLSX formulas grammar]:
 *     https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/3d025add-118d-4413-9856-ab65712ec1b0
 *
 * Note, the Python in Excel functions aren't simple functions and aren't
 * supported.
 *
 * | Future Functions                 |
 * | -------------------------------- |
 * | `_xlfn.ACOTH`                    |
 * | `_xlfn.ACOT`                     |
 * | `_xlfn.AGGREGATE`                |
 * | `_xlfn.ARABIC`                   |
 * | `_xlfn.ARRAYTOTEXT`              |
 * | `_xlfn.BASE`                     |
 * | `_xlfn.BETA.DIST`                |
 * | `_xlfn.BETA.INV`                 |
 * | `_xlfn.BINOM.DIST.RANGE`         |
 * | `_xlfn.BINOM.DIST`               |
 * | `_xlfn.BINOM.INV`                |
 * | `_xlfn.BITAND`                   |
 * | `_xlfn.BITLSHIFT`                |
 * | `_xlfn.BITOR`                    |
 * | `_xlfn.BITRSHIFT`                |
 * | `_xlfn.BITXOR`                   |
 * | `_xlfn.CEILING.MATH`             |
 * | `_xlfn.CEILING.PRECISE`          |
 * | `_xlfn.CHISQ.DIST.RT`            |
 * | `_xlfn.CHISQ.DIST`               |
 * | `_xlfn.CHISQ.INV.RT`             |
 * | `_xlfn.CHISQ.INV`                |
 * | `_xlfn.CHISQ.TEST`               |
 * | `_xlfn.COMBINA`                  |
 * | `_xlfn.CONCAT`                   |
 * | `_xlfn.CONFIDENCE.NORM`          |
 * | `_xlfn.CONFIDENCE.T`             |
 * | `_xlfn.COTH`                     |
 * | `_xlfn.COT`                      |
 * | `_xlfn.COVARIANCE.P`             |
 * | `_xlfn.COVARIANCE.S`             |
 * | `_xlfn.CSCH`                     |
 * | `_xlfn.CSC`                      |
 * | `_xlfn.DAYS`                     |
 * | `_xlfn.DECIMAL`                  |
 * | `_xlfn.DETECTLANGUAGE`           |
 * | `ECMA.CEILING`                   |
 * | `_xlfn.ENCODEURL`                |
 * | `_xlfn.ERF.PRECISE`              |
 * | `_xlfn.ERFC.PRECISE`             |
 * | `_xlfn.EXPON.DIST`               |
 * | `_xlfn.F.DIST.RT`                |
 * | `_xlfn.F.DIST`                   |
 * | `_xlfn.F.INV.RT`                 |
 * | `_xlfn.F.INV`                    |
 * | `_xlfn.F.TEST`                   |
 * | `_xlfn.FIELDVALUE`               |
 * | `_xlfn.FILTERXML`                |
 * | `_xlfn.FLOOR.MATH`               |
 * | `_xlfn.FLOOR.PRECISE`            |
 * | `_xlfn.FORECAST.ETS.CONFINT`     |
 * | `_xlfn.FORECAST.ETS.SEASONALITY` |
 * | `_xlfn.FORECAST.ETS.STAT`        |
 * | `_xlfn.FORECAST.ETS`             |
 * | `_xlfn.FORECAST.LINEAR`          |
 * | `_xlfn.FORMULATEXT`              |
 * | `_xlfn.GAMMA.DIST`               |
 * | `_xlfn.GAMMA.INV`                |
 * | `_xlfn.GAMMALN.PRECISE`          |
 * | `_xlfn.GAMMA`                    |
 * | `_xlfn.GAUSS`                    |
 * | `_xlfn.HYPGEOM.DIST`             |
 * | `_xlfn.IFNA`                     |
 * | `_xlfn.IFS`                      |
 * | `_xlfn.IMAGE`                    |
 * | `_xlfn.IMCOSH`                   |
 * | `_xlfn.IMCOT`                    |
 * | `_xlfn.IMCSCH`                   |
 * | `_xlfn.IMCSC`                    |
 * | `_xlfn.IMSECH`                   |
 * | `_xlfn.IMSEC`                    |
 * | `_xlfn.IMSINH`                   |
 * | `_xlfn.IMTAN`                    |
 * | `_xlfn.ISFORMULA`                |
 * | `ISO.CEILING`                    |
 * | `_xlfn.ISOMITTED`                |
 * | `_xlfn.ISOWEEKNUM`               |
 * | `_xlfn.LET`                      |
 * | `_xlfn.LOGNORM.DIST`             |
 * | `_xlfn.LOGNORM.INV`              |
 * | `_xlfn.MAXIFS`                   |
 * | `_xlfn.MINIFS`                   |
 * | `_xlfn.MODE.MULT`                |
 * | `_xlfn.MODE.SNGL`                |
 * | `_xlfn.MUNIT`                    |
 * | `_xlfn.NEGBINOM.DIST`            |
 * | `NETWORKDAYS.INTL`               |
 * | `_xlfn.NORM.DIST`                |
 * | `_xlfn.NORM.INV`                 |
 * | `_xlfn.NORM.S.DIST`              |
 * | `_xlfn.NORM.S.INV`               |
 * | `_xlfn.NUMBERVALUE`              |
 * | `_xlfn.PDURATION`                |
 * | `_xlfn.PERCENTOF`                |
 * | `_xlfn.PERCENTILE.EXC`           |
 * | `_xlfn.PERCENTILE.INC`           |
 * | `_xlfn.PERCENTRANK.EXC`          |
 * | `_xlfn.PERCENTRANK.INC`          |
 * | `_xlfn.PERMUTATIONA`             |
 * | `_xlfn.PHI`                      |
 * | `_xlfn.POISSON.DIST`             |
 * | `_xlfn.PQSOURCE`                 |
 * | `_xlfn.PYTHON_STR`               |
 * | `_xlfn.PYTHON_TYPE`              |
 * | `_xlfn.PYTHON_TYPENAME`          |
 * | `_xlfn.QUARTILE.EXC`             |
 * | `_xlfn.QUARTILE.INC`             |
 * | `_xlfn.QUERYSTRING`              |
 * | `_xlfn.RANK.AVG`                 |
 * | `_xlfn.RANK.EQ`                  |
 * | `_xlfn.REGEXREPLACE`             |
 * | `_xlfn.REGEXTEST`                |
 * | `_xlfn.RRI`                      |
 * | `_xlfn.SECH`                     |
 * | `_xlfn.SEC`                      |
 * | `_xlfn.SHEETS`                   |
 * | `_xlfn.SHEET`                    |
 * | `_xlfn.SKEW.P`                   |
 * | `_xlfn.STDEV.P`                  |
 * | `_xlfn.STDEV.S`                  |
 * | `_xlfn.T.DIST.2T`                |
 * | `_xlfn.T.DIST.RT`                |
 * | `_xlfn.T.DIST`                   |
 * | `_xlfn.T.INV.2T`                 |
 * | `_xlfn.T.INV`                    |
 * | `_xlfn.T.TEST`                   |
 * | `_xlfn.TEXTAFTER`                |
 * | `_xlfn.TEXTBEFORE`               |
 * | `_xlfn.TEXTJOIN`                 |
 * | `_xlfn.TRANSLATE`                |
 * | `_xlfn.UNICHAR`                  |
 * | `_xlfn.UNICODE`                  |
 * | `_xlfn.VALUETOTEXT`              |
 * | `_xlfn.VAR.P`                    |
 * | `_xlfn.VAR.S`                    |
 * | `_xlfn.WEBSERVICE`               |
 * | `_xlfn.WEIBULL.DIST`             |
 * | `WORKDAY.INTL`                   |
 * | `_xlfn.XMATCH`                   |
 * | `_xlfn.XOR`                      |
 * | `_xlfn.Z.TEST`                   |
 *
 * The dynamic array functions shown in the [Dynamic Array
 * support](#dynamic-array-support) section are also future functions:
 *
 * | Dynamic Array Functions          |
 * | -------------------------------- |
 * | `_xlfn.ANCHORARRAY`              |
 * | `_xlfn.BYCOL`                    |
 * | `_xlfn.BYROW`                    |
 * | `_xlfn.CHOOSECOLS`               |
 * | `_xlfn.CHOOSEROWS`               |
 * | `_xlfn.DROP`                     |
 * | `_xlfn.EXPAND`                   |
 * | `_xlfn.GROUPBY`                  |
 * | `_xlfn._xlws.FILTER`             |
 * | `_xlfn.HSTACK`                   |
 * | `_xlfn.IMPORTCSV`                |
 * | `_xlfn.IMPORTTEXT`               |
 * | `_xlfn.LAMBDA`                   |
 * | `_xlfn.MAKEARRAY`                |
 * | `_xlfn.MAP`                      |
 * | `_xlfn.PIVOTBY`                  |
 * | `_xlfn._xlws.PY`                 |
 * | `_xlfn.RANDARRAY`                |
 * | `_xlfn.REDUCE`                   |
 * | `_xlfn.REGEXEXTRACT`             |
 * | `_xlfn.SCAN`                     |
 * | `_xlfn.SINGLE`                   |
 * | `_xlfn.SEQUENCE`                 |
 * | `_xlfn._xlws.SORT`               |
 * | `_xlfn.SORTBY`                   |
 * | `_xlfn.STOCKHISTORY`             |
 * | `_xlfn.SWITCH`                   |
 * | `_xlfn.TAKE`                     |
 * | `_xlfn.TEXTSPLIT`                |
 * | `_xlfn.TOCOL`                    |
 * | `_xlfn.TOROW`                    |
 * | `_xlfn.TRIMRANGE`                |
 * | `_xlfn.UNIQUE`                   |
 * | `_xlfn.VSTACK`                   |
 * | `_xlfn.WRAPCOLS`                 |
 * | `_xlfn.WRAPROWS`                 |
 * | `_xlfn.XLOOKUP`                  |
 *
 * # Dealing with formula errors
 *
 * If there is an error in the syntax of a formula it is usually displayed in
 * Excel as `#NAME?`. Alternatively you may get a warning from Excel when the
 * file is loaded. If you encounter an error like this you can debug it using
 * the following steps:
 *
 * 1. Ensure the formula is valid in Excel by copying and pasting it into a
 *    cell. Note, this should be done in Excel and **not** other applications
 *    such as `OpenOffice` or `LibreOffice` since they may have slightly
 *    different syntax.
 *
 * 2. Ensure the formula is using comma separators instead of semi-colons, see
 *    [Non US Excel functions and syntax](#non-us-excel-functions-and-syntax).
 *
 * 3. Ensure the formula is in English, see [Non US Excel functions and
 *    syntax](#non-us-excel-functions-and-syntax).
 *
 * 4. Ensure that the formula doesn't contain an Excel 2010+ future function,
 *    see [Formulas added in Excel 2010 and
 *    later](#formulas-added-in-excel-2010-and-later). If it does then ensure
 *    that the correct prefix is used.
 *
 * 5. If the function loads in Excel but appears with one or more `@` symbols
 *    added then it is probably an array function and should be written using
 *    {@link Worksheet#writeArrayFormula} or
 *    {@link Worksheet#writeDynamicArrayFormula} (see also [Dynamic Array
 *    support](#dynamic-array-support)).
 *
 * Finally if you have completed all the previous steps and still get a
 * `#NAME?` error you can examine a valid Excel file to see what the correct
 * syntax should be. To do this you should create a valid formula in Excel and
 * save the file. You can then examine the XML in the unzipped file.
 *
 * The following shows how to do that using Linux `unzip` and libxml's
 * [xmllint](http://xmlsoft.org/xmllint.html) to format the XML for clarity:
 */
export class Formula {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Formula;
    /**
     * Create a new `Formula` class instance.
     *
     * # Parameters
     *
     * `formula` - A string like type representing an Excel formula.
     */
    constructor(formula: string);
    /**
     * Specify the result of a formula.
     *
     * As explained above in the section on [Formula
     * Results](#formula-results) it is occasionally necessary to specify the
     * result of a formula. This can be done using the `setResult()` method.
     *
     * # Parameters
     *
     * `result` - The formula result, as a string or string like type.
     *
     * # Examples
     *
     * The following example demonstrates manually setting the result of a
     * formula. Note, this is only required for non-Excel applications that
     * don't calculate formula results.
     *
     * ```ts
     * // Using string syntax.
     * worksheet.writeFormula(0, 0, "1+1").setFormulaResult(0, 0, "2");
     *
     * // Or using a Formula type.
     * worksheet.writeFormula(1, 0, new Formula("2+2").setResult("4"));
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_formula_result.png">
     */
    setResult(result: string): Formula;
}

/**
 * The `Image` class is used to create an object to represent an image that
 * can be inserted into a worksheet.
 *
 * ```ts
 * import { readFileSync } from "node:fs";
 * import { Image, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Create a new image object.
 * const image = new Image(readFileSync("examples/rust_logo.png"));
 *
 * // Insert the image.
 * worksheet.insertImage(1, 2, image);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/image_intro.png">
 */
export class Image {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Image;
    /**
     * Get the height/vertical DPI of the image used for the size calculations
     * in Excel. See the example above.
     *
     * Excel assumes a default image DPI of 96.0 and scales all other DPIs
     * relative to that.
     */
    heightDpi(): number;
    /**
     * Get the height of the image used for the size calculations in Excel. See
     * the example above.
     *
     * Note, this gets the actual pixel height of the image and not the
     * logical/scaled height set via {@link Image#setHeight}.
     */
    height(): number;
    /**
     * Create an `Image` object from a `number` buffer. The image can then be inserted
     * into a worksheet.
     *
     * This method is similar to [`Image::new`], see above, except the image
     * data can be in a buffer instead of a file path.
     *
     * # Parameters
     *
     * - `buffer`: The image data as a `number` array or vector.
     *
     * # Errors
     *
     * - `"UnknownImageType"` - Unknown image type. The supported
     *   image formats are PNG, JPG, GIF, and BMP.
     * - `"ImageDimensionError"` - The image has 0 width or height, or
     *   the dimensions couldn't be read.
     *
     * # Examples
     *
     * This example shows how to create an image object from a u8 buffer.
     *
     * ```ts
     * // Create a new image object from a u8 buffer.
     * const image = new Image(buf);
     *
     * // Insert the image.
     * worksheet.insertImage(1, 2, image);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/image_new_from_buffer.png">
     */
    constructor(buffer: Uint8Array | number[]);
    /**
     * Set the alt text for the image.
     *
     * Set the alt text for the image to help accessibility. The alt text is
     * used with screen readers to help people with visual disabilities.
     *
     * See the following Microsoft documentation on [Everything you need to
     * know to write effective alt
     * text](https://support.microsoft.com/en-us/office/everything-you-need-to-know-to-write-effective-alt-text-df98f884-ca3d-456c-807b-1a1fa82f5dc2).
     *
     * # Parameters
     *
     * - `alt_text`: The alt text string to add to the image.
     *
     * # Examples
     *
     * This example shows how to create an image object and set the alternative
     * text to help accessibility.
     *
     * ```ts
     * // Create a new image object and set the alternative text.
     * const image = new Image(readFileSync("examples/rust_logo.png")).setAltText("A circular logo with gear teeth on the outside and a large letter R on the inside.\n\nThe logo of the Rust programming language.");
     * ```
     *
     * Alt text dialog in Excel:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/image_set_alt_text.png">
     */
    setAltText(alt_text: string): Image;
    /**
     * Mark an image as decorative.
     *
     * Not all images need an alt text description. Some images may contain
     * little or no useful visual information, for example a simple shape with
     * color used to divide sections. Such images can be marked as "decorative"
     * so that screen readers can inform the users that they don't contain
     * important information.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * This example shows how to create an image object and set the decorative
     * property to indicate the it doesn't contain useful visual information.
     * This is used to improve the accessibility of visual elements.
     *
     * ```ts
     * // Create a new image object.
     * const image = new Image(readFileSync("examples/rust_logo.png")).setDecorative(true);
     * ```
     *
     * Alt text dialog in Excel:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/image_set_decorative.png">
     */
    setDecorative(enable: boolean): Image;
    /**
     * Set the height of the image.
     *
     * Set the displayed height of the image in pixels. As with Excel this sets
     * a logical size for the image, it doesn't rescale the actual image. This
     * allows the user to get back the original unscaled image. See the example
     * above.
     *
     * # Parameters
     *
     * - `height`: The logical image height in pixels.
     */
    setHeight(height: number): Image;
    /**
     * Set the object movement options for a worksheet image.
     *
     * Set the option to define how an image will behave in Excel if the cells
     * under the image are moved, deleted, or have their size changed. In Excel
     * the options are:
     *
     * 1. Move and size with cells.
     * 2. Move but don't size with cells.
     * 3. Don't move or size with cells.
     *
     * <img src="https://rustxlsxwriter.github.io/images/object_movement.png">
     *
     * These values are defined in the {@link ObjectMovement} enum.
     *
     * The {@link ObjectMovement} enum also provides an additional option to
     * "Move and size with cells - after the image is inserted" to allow images
     * to be hidden in rows or columns. In Excel this equates to option 1 above
     * but the internal image position calculations are handled differently.
     *
     * # Parameters
     *
     * - `option`: An image/object positioning behavior defined by the
     *   {@link ObjectMovement} enum.
     *
     * # Examples
     *
     * This example shows how to create an image object and set the option to
     * control how it behaves when the cells underneath it are changed.
     *
     * ```ts
     * // Create a new image and set the object movement/positioning options.
     * const image = new Image(readFileSync("examples/rust_logo.png")).setObjectMovement("MoveButDontSizeWithCells");
     *
     * // Insert the image.
     * worksheet.insertImage(1, 2, image);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/image_set_object_movement.png">
     */
    setObjectMovement(option: ObjectMovement): Image;
    /**
     * Set the height scale for the image.
     *
     * Set the height scale for the image relative to 1.0 (i.e. 100%). As with Excel
     * this sets a logical scale for the image, it doesn't rescale the actual
     * image. This allows the user to get back the original unscaled image.
     *
     * **Note for macOS Excel users**: the scale shown on Excel for macOS is
     * different from the scale on Windows. This is an Excel issue and not a
     * `wasm-xlsxwriter` issue. See this [Microsoft support article].
     *
     * [Microsoft support article]: https://learn.microsoft.com/en-us/answers/questions/4938947/size-of-images-changes-(mac-windows)?forum=msoffice-all&referrer=answers
     *
     * # Parameters
     *
     * - `scale`: The scale ratio.
     *
     * # Examples
     *
     * This example shows how to create an image object and use it to insert
     * the image into a worksheet. The image in this case is scaled.
     *
     * ```ts
     * // Create a new image object and set the image scale.
     * const image = new Image(readFileSync("examples/rust_logo.png")).setScaleHeight(0.75).setScaleWidth(0.75);
     *
     * // Insert the image.
     * worksheet.insertImage(1, 2, image);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/image_set_scale_width.png">
     */
    setScaleHeight(scale: number): Image;
    /**
     * Set the width and height scale to achieve a specific size.
     *
     * Calculate and set the horizontal and vertical scales for an image in
     * order to display it at a fixed width and height in a worksheet. This is
     * most commonly used to scale an image so that it fits within a cell or a
     * specific region in a worksheet. The scaling calculation takes into
     * account the DPI of the image in the same way that Excel does.
     *
     * There are two options, which are controlled by the `keep_aspect_ratio`
     * parameter. The image can be scaled vertically and horizontally to give
     * the specified with and height or the aspect ratio of the image can be
     * maintained so that the image is scaled to the lesser of the horizontal
     * or vertical sizes. See the example below.
     *
     * See also the
     * {@link Worksheet#insertImageFitToCell}
     * method.
     *
     * # Parameters
     *
     * - `width`: The target width in pixels to scale the image to.
     * - `height`: The target height in pixels to scale the image to.
     * - `keep_aspect_ratio`: Boolean value to maintain the aspect ratio of
     *   the image if `true` or scale independently in the horizontal and
     *   vertical directions if `false`.
     *
     * Note: the `width` and `height` can mainly be considered as pixel sizes.
     * However, f64 values are allowed for cases where a fractional size is
     * required
     *
     * # Examples
     *
     * An example of scaling images to a fixed width and height. See also the
     * `worksheet.insert_image_fit_to_cell()` method.
     *
     * ```ts
     * // Widen the first column to make the text clearer.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Set larger cells to accommodate the images.
     * worksheet.setColumnWidthPixels(1, 200);
     * worksheet.setRowHeightPixels(0, 140);
     * worksheet.setRowHeightPixels(2, 140);
     * worksheet.setRowHeightPixels(4, 140);
     *
     * // Create a new image object.
     * let image = new Image(readFileSync("examples/rust_logo.png"));
     *
     * // Insert the image as standard, without scaling.
     * worksheet.writeWithFormat(0, 0, "Unscaled image inserted into cell:", center);
     * worksheet.insertImage(0, 1, image);
     *
     * // Scale the image to fit the entire cell.
     * image = image.setScaleToSize(200, 140, false);
     * worksheet.writeWithFormat(2, 0, "Image scaled to fit cell:", center);
     * worksheet.insertImage(2, 1, image);
     *
     * // Scale the image to fit the defined size region while maintaining the
     * // aspect ratio. In this case it is scaled to the smaller of the width or
     * // height scales.
     * image = image.setScaleToSize(200, 140, true);
     * worksheet.writeWithFormat(4, 0, "Image scaled with a fixed aspect ratio:", center);
     * worksheet.insertImage(4, 1, image);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/image_set_scale_to_size.png">
     */
    setScaleToSize(width: number, height: number, keep_aspect_ratio: boolean): Image;
    /**
     * Set the width scale for the image.
     *
     * Set the width scale for the image relative to 1.0 (i.e. 100%). See the
     * {@link Image#setScaleHeight} method for details.
     *
     * **Note for macOS Excel users**: the scale shown on Excel for macOS is
     * different from the scale on Windows. This is an Excel issue and not a
     * `wasm-xlsxwriter` issue. See this [Microsoft support article].
     *
     * [Microsoft support article]: https://learn.microsoft.com/en-us/answers/questions/4938947/size-of-images-changes-(mac-windows)?forum=msoffice-all&referrer=answers
     *
     * # Parameters
     *
     * - `scale`: The scale ratio.
     */
    setScaleWidth(scale: number): Image;
    /**
     * Set a Url/Hyperlink for an image.
     *
     * Set a Url/Hyperlink for an image so that when the user clicks on it they
     * are redirected to an internal or external location.
     *
     * See {@link Url} for an explanation of the URIs supported by Excel and for
     * other options that can be set.
     *
     * # Parameters
     *
     * - `link`: The url/hyperlink associate with the image as a string or
     *   {@link Url}.
     *
     * # Errors
     *
     * - `"MaxUrlLengthExceeded"` - URL string or anchor exceeds
     *   Excel's limit of 2080 characters.
     * - `"UnknownUrlType"` - The URL has an unknown URI type. See
     *   {@link Worksheet#writeUrl}.
     * - `"ParameterError"` - URL mouseover tool tip exceeds Excel's
     *   limit of 255 characters.
     */
    setUrl(link: string | Url): Image;
    /**
     * Set the width of the chart.
     *
     * Set the displayed width of the image in pixels. As with Excel this sets
     * a logical size for the image, it doesn't rescale the actual image. This
     * allows the user to get back the original unscaled image.
     *
     * **Note for macOS Excel users**: the width shown on Excel for macOS can
     * be different from the width on Windows. This is an Excel issue and not a
     * `wasm-xlsxwriter` issue. See this [Microsoft support article].
     *
     * [Microsoft support article]: https://learn.microsoft.com/en-us/answers/questions/4938947/size-of-images-changes-(mac-windows)?forum=msoffice-all&referrer=answers
     *
     * # Parameters
     *
     * - `width`: The logical image width in pixels.
     *
     * # Examples
     *
     * This example shows how to create an image object and use it to insert
     * the image into a worksheet. The image in this case is scaled by setting
     * the height and width.
     *
     * ```ts
     * // Create a new image object and set the image logical sizes.
     * const image = new Image(readFileSync("examples/rust_logo.png")).setHeight(80).setWidth(80);
     *
     * // Insert the image.
     * worksheet.insertImage(1, 2, image);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/image_set_scale_width.png">
     */
    setWidth(width: number): Image;
    /**
     * Get the width/horizontal DPI of the image used for the size calculations
     * in Excel. See the example above.
     *
     * Excel assumes a default image DPI of 96.0 and scales all other DPIs
     * relative to that.
     */
    widthDpi(): number;
    /**
     * Get the width of the image used for the size calculations in Excel.
     *
     * Note, this gets the actual pixel width of the image and not the
     * logical/scaled width set via {@link Image#setWidth}.
     *
     * # Examples
     *
     * This example shows how to get some of the properties of an Image that
     * will be used in an Excel worksheet.
     *
     * ```ts
     * const image = new Image(readFileSync("examples/rust_logo.png"));
     *
     * console.assert(106.0 === image.width());
     * console.assert(106.0 === image.height());
     * console.assert(96.0 === image.widthDpi());
     * console.assert(96.0 === image.heightDpi());
     * ```
     */
    width(): number;
}

/**
 * The `Note` class represents a worksheet note object.
 *
 * A Note is a post-it style message that is revealed when the user hovers over
 * a worksheet cell. The presence of a Note is indicated by a small red
 * triangle in the upper right-hand corner of the cell.
 *
 * <img src="https://rustxlsxwriter.github.io/images/app_notes.png">
 *
 * The above file was created using the following code:
 *
 * ```ts
 * import { Note, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Widen the first column for clarity.
 * worksheet.setColumnWidth(0, 16);
 *
 * // Write some data.
 * const partyItems = ["Invitations", "Doors", "Flowers", "Champagne", "Menu", "Peter"];
 * worksheet.writeColumn(0, 0, partyItems);
 *
 * // Create a new worksheet Note.
 * const note = new Note("I will get the flowers myself").setAuthor("Clarissa Dalloway");
 *
 * // Add the note to a cell.
 * worksheet.insertNote(2, 0, note);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Notes are used in conjunction with the
 * {@link Worksheet#insertNote} method.
 *
 * In versions of Excel prior to Office 365, Notes were referred to as
 * "Comments". The name "Comment" is now used for a newer style threaded comment,
 * and "Note" is used for the older non-threaded version. See the Microsoft docs
 * on [The difference between threaded comments and notes].
 *
 * [The difference between threaded comments and notes]:
 *     https://support.microsoft.com/en-us/office/the-difference-between-threaded-comments-and-notes-75a51eec-4092-42ab-abf8-7669077b7be3
 *
 * Note, the newer Threaded Comments are unlikely to be added to
 * `wasm-xlsxwriter` due to the fact that the feature relies on company
 * specific metadata to identify the comment author.
 */
export class Note {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Prefix the note text with the author name.
     *
     * By default Excel, and `wasm-xlsxwriter`, prefixes the author name to the
     * note text (see the previous examples). If you prefer to have the note
     * text without the author name you can use this option to turn it off.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     *
     * # Examples
     *
     * The following example demonstrates adding a note to a worksheet cell.
     * This example turns off the author name in the note.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note").addAuthorPrefix(false).setAuthor("Rust");
     *
     * // Add the note to a worksheet cell.
     * worksheet.insertNote(2, 0, note);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/note_add_author_prefix.png">
     */
    addAuthorPrefix(enable: boolean): Note;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Note;
    /**
     * Create a new Note object to represent an Excel cell note.
     *
     * The text of the Note is added in the constructor.
     *
     * # Parameters
     *
     * - `text`: The text that will appear in the note.
     *
     * # Examples
     *
     * The following example demonstrates adding a note to a worksheet cell.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note");
     *
     * // Add the note to a worksheet cell.
     * worksheet.insertNote(2, 0, note);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/note_new.png">
     */
    constructor(text: string);
    /**
     * Reset the text in the note.
     *
     * In general, the text of the note is set in the {@link Note | `new Note()`}
     * constructor, but if required, you can use the `resetText()` method to
     * reset the text for a note. This allows a single `Note` instance to be
     * used multiple times and avoids the small overhead of creating a new
     * instance each time.
     *
     * # Parameters
     *
     * - `text`: The text for the note.
     *
     * # Examples
     *
     * The following example demonstrates adding a note to a worksheet cell.
     * This example reuses the Note object and resets the text.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note");
     *
     * // Add the note to a worksheet cell.
     * worksheet.insertNote(2, 0, note);
     *
     * // Reuse the Note with different text.
     * note.resetText("Some other text");
     *
     * // Add the note to another worksheet cell.
     * worksheet.insertNote(4, 0, note);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/note_reset_text.png">
     */
    resetText(text: string): Note;
    /**
     * Set the alt text for the note to help accessibility.
     *
     * The alt text is used with screen readers to help people with visual
     * disabilities.
     *
     * See the following Microsoft documentation on [Everything you need to
     * know to write effective alt
     * text](https://support.microsoft.com/en-us/office/everything-you-need-to-know-to-write-effective-alt-text-df98f884-ca3d-456c-807b-1a1fa82f5dc2).
     *
     * # Parameters
     *
     * - `alt_text`: The alt text string to add to the note.
     */
    setAltText(alt_text: string): Note;
    /**
     * Set the note author name.
     *
     * The author name appears in two places: at the start of the note text in
     * bold and at the bottom of the worksheet in the status bar.
     *
     * If no name is specified, the default name "Author" will be applied to the
     * note.
     *
     * You can also set the default author name for all notes in a worksheet
     * via the
     * {@link Worksheet#setDefaultNoteAuthor}
     * method.
     *
     * # Parameters
     *
     * - `name`: The note author name. Must be less than or equal to the Excel
     *   limit of 52 characters.
     *
     * # Examples
     *
     * The following example demonstrates adding a note to a worksheet cell.
     * This example also sets the author name.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note").setAuthor("Rust");
     *
     * // Add the note to a worksheet cell.
     * worksheet.insertNote(2, 0, note);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/note_set_author.png">
     */
    setAuthor(name: string): Note;
    /**
     * Set the background color for the note.
     *
     * The default background color for a Note is `#FFFFE1`. If required this
     * method can be used to set it to a different RGB color.
     *
     * # Parameters
     *
     * - `color`: The background color property defined by a
     *   {@link Color} enum value or a type that can convert `Into`
     *   a {@link Color}. Only the `Color::Name` and `Color::RGB()` variants are
     *   supported. Theme style colors aren't support by Excel for Notes.
     *
     * # Examples
     *
     * The following example demonstrates adding a note to a worksheet cell.
     * This example also sets the background color.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note").setBackgroundColor("#80ff80");
     *
     * // Add the note to a worksheet cell.
     * worksheet.insertNote(2, 0, note);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/note_set_background_color.png">
     */
    setBackgroundColor(color: Color | number | (string & {})): Note;
    /**
     * Set the font name for the note.
     *
     * Set the font for a cell note. Excel can only display fonts that are
     * installed on the system that it is running on. Therefore it is generally
     * best to use standard Excel fonts.
     *
     * # Parameters
     *
     * - `font_name`: The font name for the note.
     */
    setFontName(font_name: string): Note;
    /**
     * Set the font size for the note.
     *
     * Set the font size of the cell format. The size is generally an integer
     * value but Excel allows x.5 values (hence the property is a f64 or
     * types that can convert `Into` a f64).
     *
     * # Parameters
     *
     * - `font_size`: The font size for the note.
     */
    setFontSize(font_size: number): Note;
    /**
     * Set the height of the note in pixels.
     *
     * The default height of an Excel note is 74 pixels. See the example above.
     *
     * # Parameters
     *
     * - `height`: The note height in pixels.
     */
    setHeight(height: number): Note;
    /**
     * Set the object movement options for a worksheet note.
     *
     * Set the option to define how an note will behave in Excel if the cells
     * under the note are moved, deleted, or have their size changed. In
     * Excel the options are:
     *
     * 1. Move and size with cells.
     * 2. Move but don't size with cells.
     * 3. Don't move or size with cells.
     *
     * <img src="https://rustxlsxwriter.github.io/images/object_movement.png">
     *
     * These values are defined in the {@link ObjectMovement} enum.
     *
     * The {@link ObjectMovement} enum also provides an additional option to "Move
     * and size with cells - after the note is inserted" to allow notes to
     * be hidden in rows or columns. In Excel this equates to option 1 above
     * but the internal note position calculations are handled differently.
     *
     * # Parameters
     *
     * - `option`: An note/object positioning behavior defined by the
     *   {@link ObjectMovement} enum.
     */
    setObjectMovement(option: ObjectMovement): Note;
    /**
     * Make the note visible when the file loads.
     *
     * By default Excel hides cell notes until the user mouses over the parent
     * cell. However, if required you can make the note visible without
     * requiring an interaction from the user.
     *
     * You can also make all notes in a worksheet visible via the
     * {@link Worksheet#showAllNotes}
     * method.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates adding a note to a worksheet cell.
     * This example makes the note visible by default.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note").setVisible(true);
     *
     * // Add the note to a worksheet cell.
     * worksheet.insertNote(2, 0, note);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/note_set_visible.png">
     */
    setVisible(enable: boolean): Note;
    /**
     * Set the width of the note in pixels.
     *
     * The default width of an Excel note is 128 pixels.
     *
     * # Parameters
     *
     * - `width`: The note width in pixels.
     *
     * # Examples
     *
     * The following example demonstrates adding a note to a worksheet cell. This
     * example also changes the note dimensions.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note").setWidth(200).setHeight(200);
     *
     * // Add the note to a worksheet cell.
     * worksheet.insertNote(2, 0, note);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/note_set_width.png">
     */
    setWidth(width: number): Note;
}

/**
 * The `PivotTable` class represents a worksheet pivot table.
 *
 * Pivot tables in Excel are a way of summarizing, grouping and analyzing a
 * range of source data. The unique values of the source data fields can be
 * arranged as row and column labels, and the numeric fields are summarized,
 * for example as a sum or an average, for each label. Pivot tables can also
 * have filter fields, different layouts and formatting styles.
 *
 * <img src="https://rustxlsxwriter.github.io/images/pivot_table_demo.png">
 *
 * A pivot table is added to a worksheet via the
 * {@link Worksheet#addPivotTable} method.
 * The source data range and fields of a pivot table are configured via a
 * `PivotTable` class, but the source data is added using standard
 * {@link Worksheet#write} methods. Here is an example
 * that generates the pivot table shown above.
 *
 * ```ts
 * import { PivotTable, PivotTableValueField, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet for the source data.
 * let worksheet = workbook.addWorksheet().setName("Data");
 *
 * // Some sample data to summarize.
 * const data: [string, string, number, string][] = [["East", "Apple", 9000, "July"], ["West", "Pear", 5000, "July"], ["North", "Apple", 3000, "August"], ["East", "Grape", 8000, "August"], ["West", "Apple", 6000, "September"], ["North", "Pear", 4000, "September"], ["East", "Pear", 7000, "October"], ["South", "Grape", 2000, "October"]];
 *
 * // Write the header row and the data.
 * worksheet.writeRow(0, 0, ["Region", "Item", "Volume", "Month"]);
 * for (const [row, [region, item, volume, month]] of data.entries()) {
 *   const row_1 = row + 1;
 *   worksheet.write(row_1, 0, region);
 *   worksheet.write(row_1, 1, item);
 *   worksheet.write(row_1, 2, volume);
 *   worksheet.write(row_1, 3, month);
 * }
 *
 * // Create a pivot table that summarizes the "Volume" by "Region" and "Item",
 * // with a filter on "Month".
 * const pivotTable = new PivotTable().setDataSource("Data!A1:D9").addRowField("Region").addColumnField("Item").addFilterField("Month").addValueField(new PivotTableValueField("Volume").setFunction("Sum").setCustomName("Total Volume").setNumFormat("#,##0")).setStyle("Medium4").setLayout("Tabular");
 *
 * // Add a worksheet for the pivot table and add the pivot table to it.
 * worksheet = workbook.addWorksheet().setName("Pivot");
 * worksheet.addPivotTable(2, 0, pivotTable);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * For more information on pivot tables see the Microsoft documentation on
 * [Overview of PivotTables and PivotCharts].
 *
 * [Overview of PivotTables and PivotCharts]:
 *     https://support.microsoft.com/en-us/excel/overview-of-pivottables-and-pivotcharts
 *
 * # Limitations
 *
 * Pivot tables in Excel use a cache of the source data. This data is filtered
 * and summarized to create the pivot table. The `wasm-xlsxwriter` library
 * doesn't store the cached data, so the pivot table is written without its
 * data. When Excel opens the file, it will build the cache and the pivot table
 * from the source data. This leads to the following limitations:
 *
 * - Applications that don't refresh pivot tables when the file is opened will
 *   show an empty pivot table. This also applies to pivot tables on protected
 *   worksheets.
 * - Excel will ask the end user to save the file even if no visible changes
 *   were made.
 * - The size of the pivot table isn't known until Excel builds it, so only
 *   the top left cells of the pivot table are checked for overlaps with
 *   worksheet tables, merged ranges, other pivot tables and the source data.
 *   Excel will show an error if the full pivot table overlaps them.
 *
 * The overall limitation can't easily be fixed without replicating most of the
 * logic of the Excel Pivot Table engine.
 */
export class PivotTable {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Add a column field to the pivot table.
     *
     * The unique values of a column field are shown as labels across the top
     * of the pivot table, and any value fields are summarized for each label.
     * More than one column field can be added to create a hierarchy, with
     * each field nested under the previous one.
     *
     * A field can only be used once in the row, column and filter fields.
     *
     * # Parameters
     *
     * - `name`: The name of the field. This must match a header in the first
     *   row of the source data.
     *
     * # Examples
     *
     * Example of creating a pivot table with a row field and a column field.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region" in the rows and
     * // by "Item" in the columns.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addColumnField("Item").addValueField(new PivotTableValueField("Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_add_column_field.png">
     */
    addColumnField(name: string): PivotTable;
    /**
     * Add a filter field to the pivot table.
     *
     * A filter field is shown as a dropdown list above the pivot table that
     * can be used to filter the data by the values of the field.
     *
     * The filter fields are displayed above the pivot table, with a blank row
     * between them and the pivot table body. The position set in
     * {@link Worksheet#addPivotTable} is
     * the top left cell of the filter fields.
     *
     * A field can only be used once in the row, column and filter fields.
     *
     * # Parameters
     *
     * - `name`: The name of the field. This must match a header in the first
     *   row of the source data.
     *
     * # Examples
     *
     * Example of creating a pivot table with a filter field.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region", with a filter
     * // on "Month".
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addFilterField("Month").addValueField(new PivotTableValueField("Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_add_filter_field.png">
     */
    addFilterField(name: string): PivotTable;
    /**
     * Add a row field to the pivot table.
     *
     * The unique values of a row field are shown as labels down the left side
     * of the pivot table, and any value fields are summarized for each label.
     * More than one row field can be added to create a hierarchy, with each
     * field nested under the previous one.
     *
     * A field can only be used once in the row, column and filter fields.
     *
     * # Parameters
     *
     * - `name`: The name of the field. This must match a header in the first
     *   row of the source data.
     *
     * # Examples
     *
     * Example of creating a pivot table with a single row field.
     *
     * ```ts
     * // Create a pivot table with a single row field and no other fields.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region");
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/pivot_table_add_row_field1.png">
     *
     * Example of creating a pivot table with two row fields. The second row
     * field is nested under the first.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region" and by "Item"
     * // within each region.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addRowField("Item").addValueField(new PivotTableValueField("Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/pivot_table_add_row_field2.png">
     */
    addRowField(name: string): PivotTable;
    /**
     * Add a value field to the pivot table.
     *
     * A value field is the source data that is summarized in the body of the
     * pivot table, for each of the row and column labels. The default
     * summary is a sum. The function, name and number format of the value
     * field can be set with {@link PivotTableValueField}.
     *
     * More than one value field can be added and each one is shown in a
     * separate column. The same source field can be used more than once with
     * different functions.
     *
     * # Parameters
     *
     * - `value_field`: A {@link PivotTableValueField} class reference.
     *
     * # Examples
     *
     * Example of creating a pivot table with a single value field.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region".
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addValueField(new PivotTableValueField("Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_add_value_field1.png">
     *
     * Example of creating a pivot table with two value fields. The values are
     * shown in separate columns.
     *
     * ```ts
     * // Create a pivot table that shows the sum and the average of the "Volume"
     * // by "Region".
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addValueField(new PivotTableValueField("Volume")).addValueField(new PivotTableValueField("Volume").setFunction("Average"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_add_value_field2.png">
     */
    addValueField(value_field: PivotTableValueField): PivotTable;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): PivotTable;
    /**
     * Create a new `PivotTable` class instance.
     */
    constructor();
    /**
     * Turn on/off the grand totals for the pivot table columns.
     *
     * The column grand totals are displayed in a "Grand Total" row at the
     * bottom of the pivot table. They are on by default.
     *
     * In Excel this is the "Columns" part of the "Grand Totals" options, such
     * as "On for Columns Only". The row grand totals are set with
     * {@link PivotTable#setRowGrandTotals}, see the example there.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    setColumnGrandTotals(enable: boolean): PivotTable;
    /**
     * Set the worksheet range of the source data for the pivot table.
     *
     * The first row of the range should contain the field names. The data
     * source is required since you can't create a pivot table without it. All
     * of the other pivot table settings are optional.
     *
     * The range is checked when the pivot table is added to a worksheet with
     * {@link Worksheet#addPivotTable}. The
     * sheet name and header row are checked when the file is saved.
     *
     * # Parameters
     *
     * - `source`: The source data range. This can be a string like
     *   `"Sheet1!A1:D9"` or a tuple like `("Sheet1", 0, 0, 8, 3)`. See
     *   `IntoPivotTableSource` for details.
     *
     * # Examples
     *
     * Example of creating a simple pivot table and setting the data source.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region". Set the data
     * // source to point to the data on the first worksheet.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addValueField(new PivotTableValueField("Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_set_data_source.png">
     *
     * The data source can also be specified as a tuple. This will generate the
     * same results as the previous example.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region". Set the data
     * // source to point to the data on the first worksheet, using a tuple.
     * const pivotTable = new PivotTable().setDataSource(["Sheet1", 0, 0, 8, 3]).addRowField("Region").addValueField(new PivotTableValueField("Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     */
    setDataSource(source: string | [string, number, number, number, number]): PivotTable;
    /**
     * Set the field names of the pivot table source data.
     *
     * The field names of a pivot table are the header names of the columns in
     * the source data. These are normally read automatically from the top row
     * of the area defined by {@link PivotTable#setDataSource}.
     *
     * However, if the data source is on a worksheet in [constant or low memory
     * mode](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/performance/index.html#constant-memory-mode) the header row isn't
     * retained in memory, and the field names must be set explicitly with
     * this method.
     *
     * Note: the field names must match the header row of the source data.
     *
     * # Parameters
     *
     * - `field_names`: The field names of the source data columns, in column
     *   order.
     *
     * # Examples
     *
     * Example of creating a pivot table and setting the field names explicitly.
     * This is generally only required when the data source is on a worksheet in
     * constant or low memory mode.
     *
     * ```ts
     * // Create a pivot table and set the field names explicitly.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").setFieldNames(["Region", "Item", "Volume", "Month"]).addRowField("Region").addValueField(new PivotTableValueField("Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_set_field_names.png">
     */
    setFieldNames(field_names: string[]): PivotTable;
    /**
     * Set the report layout of the pivot table.
     *
     * The layout mainly affects how the row fields are arranged when there is
     * more than one row field. The available options are:
     *
     * - `"Compact"`, which shows the pivot table in compact
     *   form, with the row fields in one column. This is the default.
     * - `"Outline"`, which shows the pivot table in outline
     *   form, with each row field in its own column and the items of the next
     *   field below the item in the current field.
     * - `"Tabular"`, which shows the pivot table in tabular
     *   form, with each row field in its own column and the items of the next
     *   field starting on the same row as the item in the current field.
     *
     * # Parameters
     *
     * - `layout`: A {@link PivotTableLayout} enum value.
     *
     * # Examples
     *
     * Example of creating a pivot table with the Outline layout. Each row
     * field is in its own column and the items of the next field are below the
     * item in the current field.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region" and by "Item"
     * // within each region, using the Outline layout.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addRowField("Item").addValueField(new PivotTableValueField("Volume")).setLayout("Outline");
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/pivot_table_set_layout1.png">
     *
     * Example of creating a pivot table with the Tabular layout. Each row
     * field is in its own column.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region" and by "Item"
     * // within each region, using the Tabular layout.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addRowField("Item").addValueField(new PivotTableValueField("Volume")).setLayout("Tabular");
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/pivot_table_set_layout2.png">
     */
    setLayout(layout: PivotTableLayout): PivotTable;
    /**
     * Turn on/off the grand totals for the pivot table rows.
     *
     * The row grand totals are displayed in a "Grand Total" column to the
     * right of the pivot table. They are on by default.
     *
     * In Excel this is the "Rows" part of the "Grand Totals" options, such as
     * "On for Rows Only". The column grand totals are set with
     * {@link PivotTable#setColumnGrandTotals}.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     *
     * # Examples
     *
     * Example of creating a pivot table and turning off the row and column grand
     * totals.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region" and "Item", and
     * // turn off the row and column grand totals.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addColumnField("Item").addValueField(new PivotTableValueField("Volume")).setRowGrandTotals(false).setColumnGrandTotals(false);
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_set_grand_totals.png">
     */
    setRowGrandTotals(enable: boolean): PivotTable;
    /**
     * Set the style of the pivot table.
     *
     * The style can be any of the built-in styles in the Excel "Pivot Table
     * Styles" gallery. The default style is `"Light16"`.
     * Use `"None"` to turn off the style.
     *
     * # Parameters
     *
     * - `style`: A {@link PivotTableStyle} enum value.
     *
     * # Examples
     *
     * Example of creating a pivot table and setting its style.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region" and "Item", and
     * // set the pivot table style.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addColumnField("Item").addValueField(new PivotTableValueField("Volume")).setStyle("Dark18");
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_set_style.png">
     */
    setStyle(style: PivotTableStyle): PivotTable;
}

/**
 * The `PivotTableValueField` class represents a value field in a pivot table.
 *
 * It is passed as a parameter to the {@link PivotTable#addValueField} method.
 *
 * # Examples
 *
 * Example of creating a pivot table with three value fields. The values are
 * shown in separate columns.
 *
 * ```ts
 * // Create a pivot table that shows the sum, the average and the maximum of
 * // the "Volume" by "Region".
 * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addValueField(new PivotTableValueField("Volume")).addValueField(new PivotTableValueField("Volume").setFunction("Average")).addValueField(new PivotTableValueField("Volume").setFunction("Max"));
 * ```
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/pivot_table_add_value_field3.png">
 */
export class PivotTableValueField {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): PivotTableValueField;
    /**
     * Create a new `PivotTableValueField` class instance.
     *
     * # Parameters
     *
     * - `field`: The name of the source data field to summarize. This must
     *   match a header in the first row of the source data.
     */
    constructor(field: string);
    /**
     * Set a custom name for the value field.
     *
     * The default name is the function and field name, such as "Sum of
     * Volume".
     *
     * Note: Excel doesn't allow the custom name to be the same as a header in
     * the source data, or as another value field name, ignoring case.
     *
     * # Parameters
     *
     * - `name`: The custom name of the value field.
     *
     * # Examples
     *
     * Example of creating a pivot table and setting a custom name for a value
     * field.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region", with a custom
     * // name for the value field.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addValueField(new PivotTableValueField("Volume").setCustomName("Total Volume"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/pivot_table_value_field_set_custom_name.png">
     */
    setCustomName(name: string): PivotTableValueField;
    /**
     * Set the function used to summarize the value field.
     *
     * The available functions are the options in the Excel "Summarize value
     * field by" list, such as Sum, Count, Average, Max and Min. See
     * {@link PivotTableFunction} for the full list. The default function is
     * `"Sum"`.
     *
     * # Parameters
     *
     * - `function`: A {@link PivotTableFunction} enum value.
     *
     * # Examples
     *
     * Example of creating a pivot table and setting the function used to
     * summarize a value field.
     *
     * ```ts
     * // Create a pivot table that shows the average of the "Volume" by "Region".
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addValueField(new PivotTableValueField("Volume").setFunction("Average"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/pivot_table_value_field_set_function.png">
     */
    setFunction(_function: PivotTableFunction): PivotTableValueField;
    /**
     * Set the number format for the value field.
     *
     * # Parameters
     *
     * - `num_format`: The number format string, such as `"$#,##0"`. See
     *   {@link Format#setNumFormat}.
     *
     * # Examples
     *
     * Example of creating a pivot table and setting the number format of a
     * value field.
     *
     * ```ts
     * // Create a pivot table that sums the "Volume" by "Region", with a currency
     * // number format for the value field.
     * const pivotTable = new PivotTable().setDataSource("Sheet1!A1:D9").addRowField("Region").addValueField(new PivotTableValueField("Volume").setNumFormat("$#,##0"));
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * const worksheet = workbook.addWorksheet();
     * worksheet.addPivotTable(2, 0, pivotTable);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/pivot_table_value_field_set_num_format.png">
     */
    setNumFormat(num_format: string): PivotTableValueField;
}

/**
 * The `ProtectionOptions` class is used to set protected elements in a worksheet.
 *
 * You can specify which worksheet elements should be protected or unprotected via
 * the `ProtectionOptions` members. The corresponding Excel options with
 * their default states are shown below:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_protect_with_options1.png">
 *
 * # Examples
 *
 * The following example demonstrates setting the worksheet properties to be
 * protected in a worksheet. In this case, we protect the overall
 * worksheet but allow columns and rows to be inserted.
 *
 * ```ts
 * import { ProtectionOptions, Workbook } from "wasm-xlsxwriter";
 *
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Set some of the options and use the defaults for everything else.
 * const options = Object.assign(new ProtectionOptions(), { insertColumns: true, insertRows: true });
 *
 * // Set the protection options.
 * worksheet.protectWithOptions(options);
 *
 * worksheet.writeString(0, 0, "Unlock the worksheet to edit the cell");
 *
 * workbook.saveToBufferSync();
 * ```
 *
 * Excel dialog for the output file. Compare this with the default image above:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_protect_with_options2.png">
 */
export class ProtectionOptions {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ProtectionOptions;
    /**
     * Create a new {@link ProtectionOptions} object to use with the
     * {@link Worksheet#protectWithOptions} method.
     */
    constructor();
    /**
     * When `true` (the default), the user can edit the contents of a protected
     * chartsheet. Applies to chartsheets only.
     */
    contents: boolean;
    /**
     * When `false` (the default), the user cannot delete columns in a protected
     * worksheet.
     */
    deleteColumns: boolean;
    /**
     * When `false` (the default), the user cannot delete rows in a protected
     * worksheet.
     */
    deleteRows: boolean;
    /**
     * When `false` (the default), the user cannot edit objects such as images,
     * charts, or textboxes in a protected worksheet.
     */
    editObjects: boolean;
    /**
     * When `false` (the default), the user cannot edit scenarios in a protected
     * worksheet.
     */
    editScenarios: boolean;
    /**
     * When `false` (the default), the user cannot format cells in a protected
     * worksheet.
     */
    formatCells: boolean;
    /**
     * When `false` (the default), the user cannot format columns in a protected
     * worksheet.
     */
    formatColumns: boolean;
    /**
     * When `false` (the default), the user cannot format rows in a protected
     * worksheet.
     */
    formatRows: boolean;
    /**
     * When `false` (the default), the user cannot insert new columns in a
     * protected worksheet.
     */
    insertColumns: boolean;
    /**
     * When `false` (the default), the user cannot insert hyperlinks/URLs in a
     * protected worksheet.
     */
    insertLinks: boolean;
    /**
     * When `false` (the default), the user cannot insert new rows in a
     * protected worksheet.
     */
    insertRows: boolean;
    /**
     * When `true` (the default), the user can select locked cells in a
     * protected worksheet.
     */
    selectLockedCells: boolean;
    /**
     * When `true` (the default), the user can select unlocked cells in a
     * protected worksheet.
     */
    selectUnlockedCells: boolean;
    /**
     * When `false` (the default), the user cannot sort data in a protected
     * worksheet.
     */
    sort: boolean;
    /**
     * When `false` (the default), the user cannot use autofilters in a
     * protected worksheet.
     */
    useAutofilter: boolean;
    /**
     * When `false` (the default), the user cannot use pivot tables or pivot
     * charts in a protected worksheet.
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
     * Create a copy that does not share state with this object.
     */
    clone(): RichString;
    /**
     * Create a new RichString struct.
     */
    constructor();
}

/**
 * The `Shape` class represents a worksheet shape object.
 *
 * Currently, the only Excel shape type that is implemented is the `Textbox`
 * shape:
 *
 * ```ts
 * import { Shape, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Some text to add to the text box.
 * const text = "This is an example of adding a textbox with some text in it";
 *
 * // Create a textbox shape and add the text.
 * const textbox = Shape.textbox().setText(text);
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/app_textbox.png">
 *
 * See also the {@link Worksheet#insertShape}
 * and
 * {@link Worksheet#insertShapeWithOffset}
 * methods. Note that it isn't possible to insert textboxes into other
 * `wasm-xlsxwriter` objects such as {@link Chart}.
 *
 * ## Support for other Excel shape types
 *
 * Currently, the only Excel shape type that is supported is the `Textbox`
 * shape.
 *
 * The internal structure of {@link Shape} and the associated XML-generating code
 * is structured to support other shape types, but none are currently
 * implemented. The rationale for this is:
 *
 * - Unlike applications like `PowerPoint`, the shape object is not widely used
 *   in Excel.
 * - The most common shape used in Excel is the Textbox/Rectangle.
 * - Alternative ways of displaying information, such as {@link Image}
 *   or {@link Note}, are already supported.
 * - Each shape or connector type requires a significant number of test cases
 *   to verify their functionality and interaction.
 *
 * The last is the main reason that I don't wish to support other shape types.
 * The implementation burden is small, but the test and maintenance burden is
 * large. As such, I won't accept Pull Requests to add more shape types.
 * However, I will leave the door open for feature requests that provide a
 * justification.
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
     * Set the alt text for the shape to help accessibility.
     *
     * The alt text is used with screen readers to help people with visual
     * disabilities.
     *
     * See the following Microsoft documentation on [Everything you need to
     * know to write effective alt
     * text](https://support.microsoft.com/en-us/office/everything-you-need-to-know-to-write-effective-alt-text-df98f884-ca3d-456c-807b-1a1fa82f5dc2).
     *
     * # Parameters
     *
     * - `alt_text`: The alt text string to add to the shape.
     */
    setAltText(alt_text: string): Shape;
    /**
     * Set the font properties of of the shape.
     *
     * Set the font properties of a shape text using a {@link ShapeFont} reference.
     * Example font properties that can be set are:
     *
     * - {@link ShapeFont#setBold}
     * - {@link ShapeFont#setItalic}
     * - {@link ShapeFont#setColor}
     * - {@link ShapeFont#setName}
     * - {@link ShapeFont#setSize}
     * - {@link ShapeFont#setUnderline}
     * - {@link ShapeFont#setStrikethrough}
     * - {@link ShapeFont#setRightToLeft}
     *
     * See {@link ShapeFont} for full details.
     *
     * # Parameters
     *
     * `font`: A {@link ShapeFont} class reference to represent the font
     * properties.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * font properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFont(new ShapeFont().setBold().setItalic().setName("American Typewriter").setColor("#0000FF").setSize(15));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_set_font.png">
     */
    setFont(font: ShapeFont): Shape;
    /**
     * Set the formatting properties for a shape.
     *
     * Set the formatting properties for a shape via a {@link ShapeFormat}
     * object or a sub-struct that implements `IntoShapeFormat`.
     *
     * The formatting that can be applied via a {@link ShapeFormat} object are:
     *
     * - {@link ShapeFormat#setSolidFill}: Set the {@link ShapeSolidFill} properties.
     * - {@link ShapeFormat#setPatternFill}: Set the {@link ShapePatternFill} properties.
     * - {@link ShapeFormat#setGradientFill}: Set the {@link ShapeGradientFill} properties.
     * - {@link ShapeFormat#setNoFill}: Turn off the fill for the shape object.
     * - {@link ShapeFormat#setLine}: Set the {@link ShapeLine} properties.
     *   A synonym for {@link ShapeLine} depending on context.
     * - {@link ShapeFormat#setNoLine}: Turn off the line for the shape object.
     *
     * # Parameters
     *
     * `format`: A {@link ShapeFormat} class reference or a sub-struct that will
     * convert into a `ShapeFormat` instance. See the docs for
     * `IntoShapeFormat` for details.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of its
     * properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeFormat().setSolidFill(new ShapeSolidFill().setColor("#8ED154").setTransparency(50)).setLine(new ShapeLine().setColor("#FF0000").setDashType("DashDot")));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_format.png">
     */
    setFormat(format: ShapeFormat | ShapeLine | ShapeSolidFill | ShapePatternFill | ShapeGradientFill): Shape;
    /**
     * Set the height of the shape in pixels.
     *
     * The default height for an Excel shape created by `wasm-xlsxwriter` is
     * 120 pixels.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `height`: The shape height in pixels. Values less than 5 pixels are
     *   ignored.
     */
    setHeight(height: number): Shape;
    /**
     * Set the object movement options for a worksheet shape.
     *
     * Set the option to define how an shape will behave in Excel if the cells
     * under the shape are moved, deleted, or have their size changed. In
     * Excel the options are:
     *
     * 1. Move and size with cells.
     * 2. Move but don't size with cells.
     * 3. Don't move or size with cells.
     *
     * <img src="https://rustxlsxwriter.github.io/images/object_movement.png">
     *
     * These values are defined in the {@link ObjectMovement} enum.
     *
     * The {@link ObjectMovement} enum also provides an additional option to "Move
     * and size with cells - after the shape is inserted" to allow shapes to
     * be hidden in rows or columns. In Excel this equates to option 1 above
     * but the internal shape position calculations are handled differently.
     *
     * # Parameters
     *
     * - `option`: An shape/object positioning behavior defined by the
     *   {@link ObjectMovement} enum.
     */
    setObjectMovement(option: ObjectMovement): Shape;
    /**
     * Set the text in the shape from a worksheet cell.
     *
     * Set the textbox text from a link to a worksheet cell like `=A1` or
     * `=Sheet2!A1`.
     *
     * This only applies to shapes that have a textbox option.
     *
     * # Parameters
     *
     * - `cell`: The cell from which the text is linked. Should be a simple
     *   string or a {@link Formula}.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape with text from a cell
     * to a worksheet.
     *
     * ```ts
     * // Write some text to a cell.
     * worksheet.write(1, 5, "This is some text");
     *
     * // Create a textbox shape and add some text from a cell.
     * const textbox = Shape.textbox().setTextLink("=F2");
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/shape_set_text_link.png">
     */
    setTextLink(cell: string | Formula): Shape;
    /**
     * Set the text option properties of of the shape.
     *
     * # Parameters
     *
     * - `text_options`: The {@link ShapeText} options.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * text option properties.
     *
     * ```ts
     * // Create a textbox shape and add some text.
     * const textbox = Shape.textbox().setText("古池や\n蛙飛び込む\n水の音").setTextOptions(new ShapeText().setDirection("Rotate90EastAsian"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_text_options_set_direction.png">
     */
    setTextOptions(text_options: ShapeText): Shape;
    /**
     * Set the text in the shape.
     *
     * This only applies to shapes that have a textbox option.
     *
     * See also {@link Shape#setFont} and {@link Shape#setTextOptions} for
     * formatting options for text.
     *
     * # Parameters
     *
     * - `text`: The text for the shape.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape with text to a worksheet.
     *
     * ```ts
     * // Create a textbox shape and add some text.
     * const textbox = Shape.textbox().setText("This is some text");
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_set_text.png">
     */
    setText(text: string): Shape;
    /**
     * Set a Url/Hyperlink for a shape.
     *
     * Set a Url/Hyperlink for an shape so that when the user clicks on it they
     * are redirected to an internal or external location.
     *
     * See {@link Url} for an explanation of the URIs supported by Excel and for
     * other options that can be set.
     *
     * # Parameters
     *
     * - `link`: The url/hyperlink associate with the shape as a string or
     *   {@link Url}.
     *
     * # Errors
     *
     * - `"MaxUrlLengthExceeded"` - URL string or anchor exceeds
     *   Excel's limit of 2080 characters.
     * - `"UnknownUrlType"` - The URL has an unknown URI type. See
     *   {@link Worksheet#writeUrl}.
     * - `"ParameterError"` - URL mouseover tool tip exceeds Excel's
     *   limit of 255 characters.
     */
    setUrl(link: string | Url): Shape;
    /**
     * Set the width of the shape in pixels.
     *
     * The default width for an Excel shape created by `wasm-xlsxwriter` is 192
     * pixels.
     *
     * # Parameters
     *
     * - `width`: The shape width in pixels. Values less than 5 pixels are
     *   ignored.
     *
     * # Examples
     *
     * This example demonstrates adding a resized Textbox shape to a worksheet.
     *
     * ```ts
     * const textbox = Shape.textbox().setText("This is some text").setWidth(100).setHeight(100);
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_set_width.png">
     */
    setWidth(width: number): Shape;
    /**
     * Create a new Shape object to represent an Excel Textbox shape.
     *
     * See also the
     * {@link Worksheet#insertShape} and
     * {@link Worksheet#insertShapeWithOffset}
     * methods. Note, it isn't possible to insert textboxes into other
     * `wasm-xlsxwriter` objects such as {@link Chart}.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * text option properties.
     *
     * ```ts
     * // Create a textbox shape and add some text.
     * const textbox = Shape.textbox().setText("古池や\n蛙飛び込む\n水の音").setTextOptions(new ShapeText().setDirection("Rotate90EastAsian"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_text_options_set_direction.png">
     */
    static textbox(): Shape;
}

/**
 * The `ShapeFont` class represents the font format for shape objects.
 *
 * Excel uses a standard font dialog for text elements of a shape such as the
 * shape title or axes data labels. It looks like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/chart_font_dialog.png">
 *
 * The {@link ShapeFont} class represents many of these font options such as font
 * type, size, color and properties such as bold and italic. It is used in
 * conjunction with the {@link Shape#setFont} method.
 *
 * It is used in conjunction with the {@link Shape} class.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of the
 * font properties.
 *
 * ```ts
 * // Create a textbox shape with formatting.
 * const textbox = Shape.textbox().setText("This is some text").setFont(new ShapeFont().setBold().setItalic().setName("American Typewriter").setColor("#0000FF").setSize(15));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_set_font.png">
 */
export class ShapeFont {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeFont;
    /**
     * Create a new `ShapeFont` object to represent a Shape font.
     */
    constructor();
    /**
     * Set the bold property for the font of a shape element.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * font properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFont(new ShapeFont().setBold());
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_font_set_bold.png">
     */
    setBold(): ShapeFont;
    /**
     * Set the character set property for the font of a shape element.
     *
     * Set the font character set. This function is implemented for
     * completeness but is rarely required in practice.
     *
     * # Parameters
     *
     * - `character_set`: The font character set property.
     */
    setCharacterSet(character_set: number): ShapeFont;
    /**
     * Set the color property for the font of a shape element.
     *
     * # Parameters
     *
     * - `color`: The font color property defined by a {@link Color} enum
     *   value.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * font properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFont(new ShapeFont().setColor("#FF0000"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_font_set_color.png">
     */
    setColor(color: Color | number | (string & {})): ShapeFont;
    /**
     * Set the italic property for the font of a shape element.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * font properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFont(new ShapeFont().setItalic());
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_font_set_italic.png">
     */
    setItalic(): ShapeFont;
    /**
     * Set the shape font name property.
     *
     * Set the name/type of a font for a shape element.
     *
     * # Parameters
     *
     * - `font_name`: The font name property.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * font properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFont(new ShapeFont().setName("American Typewriter"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_font_set_name.png">
     */
    setName(font_name: string): ShapeFont;
    /**
     * Set the pitch family property for the font of a shape element.
     *
     * This function is implemented for completeness but is rarely used in
     * practice.
     *
     * # Parameters
     *
     * - `family`: The font family property.
     */
    setPitchFamily(family: number): ShapeFont;
    /**
     * Display the shape font from right to left for some language support.
     *
     * See
     * {@link Worksheet#setRightToLeft}
     * for details.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setRightToLeft(enable: boolean): ShapeFont;
    /**
     * Set the size property for the font of a shape element.
     *
     * # Parameters
     *
     * - `font_size`: The font size property.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * font properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFont(new ShapeFont().setSize(20));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_font_set_size.png">
     */
    setSize(font_size: number): ShapeFont;
    /**
     * Set the strikethrough property for the font of a shape element.
     */
    setStrikethrough(): ShapeFont;
    /**
     * Set the underline property for the font of a shape element.
     *
     * The default underline type is the only type supported.
     */
    setUnderline(): ShapeFont;
    /**
     * Unset the bold property for a font.
     *
     * Some shape elements such as titles have a default bold property in
     * Excel. This method can be used to turn it off.
     */
    unsetBold(): ShapeFont;
}

/**
 * The `ShapeFormat` class represents formatting for various shape objects.
 *
 * Excel uses a standard formatting dialog for the shape elements which
 * generally looks like this:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_format_dialog.png">
 *
 * The {@link ShapeFormat} class represents many of these format options and just
 * like Excel it offers a similar formatting interface for a number of the
 * shape sub-elements supported by `wasm-xlsxwriter`.
 *
 * It is used in conjunction with the {@link Shape} class.
 *
 * The {@link ShapeFormat} class is generally passed to the `setFormat()` method
 * of a shape element. It supports several shape formatting elements such as:
 *
 * - {@link ShapeFormat#setSolidFill}: Set the {@link ShapeSolidFill} properties.
 * - {@link ShapeFormat#setPatternFill}: Set the {@link ShapePatternFill}
 *   properties.
 * - {@link ShapeFormat#setGradientFill}: Set the {@link ShapeGradientFill}
 *   properties.
 * - {@link ShapeFormat#setNoFill}: Turn off the fill for the shape object.
 * - {@link ShapeFormat#setLine}: Set the {@link ShapeLine} properties.
 * - {@link ShapeFormat#setNoLine}: Turn off the line for the shape object.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of its
 * properties.
 *
 * ```ts
 * // Create a textbox shape with formatting.
 * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeFormat().setSolidFill(new ShapeSolidFill().setColor("#8ED154").setTransparency(50)).setLine(new ShapeLine().setColor("#FF0000").setDashType("DashDot")));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_format.png">
 */
export class ShapeFormat {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeFormat;
    /**
     * Create a new `ShapeFormat` instance to set formatting for a shape element.
     */
    constructor();
    /**
     * Set the gradient fill formatting for a shape element.
     *
     * See the {@link ShapeGradientFill} class for details on the gradient fill
     * properties that can be set.
     *
     * # Parameters
     *
     * - `fill`: A {@link ShapeGradientFill} class reference.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of its
     * properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeFormat().setGradientFill(new ShapeGradientFill().setGradientStops([new ShapeGradientStop("#F1DCDB", 0), new ShapeGradientStop("#963735", 100)])));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_format_set_gradient_fill.png">
     */
    setGradientFill(fill: ShapeGradientFill): ShapeFormat;
    /**
     * Set the line formatting for a shape element.
     *
     * See the {@link ShapeLine} class for details on the line properties that can
     * be set.
     *
     * # Parameters
     *
     * - `line`: A {@link ShapeLine} class reference.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * line properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeFormat().setLine(new ShapeLine().setColor("#FF0000").setDashType("DashDot")));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_line.png">
     */
    setLine(line: ShapeLine): ShapeFormat;
    /**
     * Turn off the fill property for a shape element.
     *
     * The fill property for a shape element can be turned off if you wish to
     * hide it and display only the border line.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and turning off its
     * border.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeFormat().setNoFill());
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_format_set_no_fill.png">
     */
    setNoFill(): ShapeFormat;
    /**
     * Turn off the line property for a shape element.
     *
     * The line property for a shape element can be turned off if you wish to
     * hide it.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and turning off its
     * border.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeFormat().setNoLine());
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_line_set_hidden.png">
     */
    setNoLine(): ShapeFormat;
    /**
     * Set the pattern fill formatting for a shape element.
     *
     * See the {@link ShapePatternFill} class for details on the pattern fill
     * properties that can be set.
     *
     * # Parameters
     *
     * - `fill`: A {@link ShapePatternFill} class reference.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * pattern fill properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapePatternFill().setPattern("Dotted20Percent").setBackgroundColor("Yellow").setForegroundColor("Red"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_pattern_fill.png">
     */
    setPatternFill(fill: ShapePatternFill): ShapeFormat;
    /**
     * Set the solid fill formatting for a shape element.
     *
     * See the {@link ShapeSolidFill} class for details on the solid fill
     * properties that can be set.
     *
     * # Parameters
     *
     * - `fill`: A {@link ShapeSolidFill} class reference.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * solid fill properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeSolidFill().setColor("#8ED154").setTransparency(50));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_solid_fill_set_transparency.png">
     */
    setSolidFill(fill: ShapeSolidFill): ShapeFormat;
}

/**
 * The `ShapeGradientFill` class represents a gradient fill for a shape
 * element.
 *
 * The {@link ShapeGradientFill} class represents the formatting properties for
 * the gradient fill of a Shape element. In Excel a gradient fill is comprised
 * of two or more colors that are blended gradually along a gradient.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/gradient_fill_options.png">
 *
 * `ShapeGradientFill` is a sub property of the {@link ShapeFormat} class and is
 * used with the {@link ShapeFormat#setGradientFill} method.
 *
 * It is used in conjunction with the {@link Shape} class.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of the
 * gradient fill properties.
 *
 * ```ts
 * import { Shape, ShapeGradientFill, ShapeGradientStop, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Create a textbox shape with formatting.
 * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeGradientFill().setGradientStops([new ShapeGradientStop("#F1DCDB", 0), new ShapeGradientStop("#963735", 100)]));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_gradient_fill.png">
 */
export class ShapeGradientFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeGradientFill;
    /**
     * Create a new `ShapeGradientFill` object to represent a Shape gradient fill.
     */
    constructor();
    /**
     * Set the angle of the linear gradient fill type.
     *
     * # Parameters
     *
     * - `angle`: The angle of the linear gradient fill in the range `0 <=
     *   angle < 360`. The default angle is 90 degrees.
     */
    setAngle(angle: number): ShapeGradientFill;
    /**
     * Set the gradient stops (data points) for a shape gradient fill.
     *
     * A gradient stop, encapsulated by the {@link ShapeGradientStop} class,
     * represents the properties of a data point that is used to generate a
     * gradient fill.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/gradient_fill_options.png">
     *
     * Excel supports between 2 and 10 gradient stops which define the a color
     * and its position in the gradient as a percentage. These colors and
     * positions are used to interpolate a gradient fill.
     *
     * # Parameters
     *
     * `gradient_stops`: A slice ref of {@link ShapeGradientStop} values. As in
     * Excel there must be between 2 and 10 valid gradient stops.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * gradient fill properties.
     *
     * ```ts
     * // Set the properties of the gradient stops.
     * const gradientStops = [new ShapeGradientStop("#DDEBCF", 0), new ShapeGradientStop("#9CB86E", 50), new ShapeGradientStop("#156B13", 100)];
     *
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeGradientFill().setGradientStops(gradientStops));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_gradient_fill_set_gradient_stops.png">
     */
    setGradientStops(gradient_stops: ShapeGradientStop[]): ShapeGradientFill;
    /**
     * Set the type of the gradient fill.
     *
     * Change the default type of the gradient fill to one of the styles
     * supported by Excel.
     *
     * The four gradient types supported by Excel are:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_gradient_fill_types.png">
     *
     * # Parameters
     *
     * `gradient_type`: a {@link ShapeGradientFillType} enum value.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * gradient fill properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeGradientFill().setType("Rectangular").setGradientStops([new ShapeGradientStop("#963735", 0), new ShapeGradientStop("#F1DCDB", 100)]));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_gradient_fill_set_type.png">
     */
    setType(gradient_type: ShapeGradientFillType): ShapeGradientFill;
}

/**
 * The `ShapeGradientStop` class represents a gradient fill data point.
 *
 * The {@link ShapeGradientStop} class represents the properties of a data point
 * (a stop) that is used to generate a gradient fill.
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/gradient_fill_options.png">
 *
 * Excel supports between 2 and 10 gradient stops which define the a color and
 * its position in the gradient as a percentage. These colors and positions
 * are used to interpolate a gradient fill.
 *
 * Gradient formats are generally used with the
 * {@link ShapeGradientFill#setGradientStops} method and
 * {@link ShapeGradientFill}.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of the
 * gradient fill properties.
 *
 * ```ts
 * // Set the properties of the gradient stops.
 * const gradientStops = [new ShapeGradientStop("#DDEBCF", 0), new ShapeGradientStop("#9CB86E", 50), new ShapeGradientStop("#156B13", 100)];
 *
 * // Create a textbox shape with formatting.
 * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeGradientFill().setGradientStops(gradientStops));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_gradient_fill_set_gradient_stops.png">
 */
export class ShapeGradientStop {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeGradientStop;
    /**
     * Create a new `ShapeGradientStop` object to represent a Shape gradient fill stop.
     *
     * # Parameters
     *
     * - `color`: The gradient stop color property defined by a {@link Color} enum
     *   value.
     * - `position`: The gradient stop position in the range 0-100.
     *
     * # Examples
     *
     * An example of creating gradient stops for a gradient fill for a shape element.
     *
     * ```ts
     * const gradientStops = [new ShapeGradientStop("#156B13", 0), new ShapeGradientStop("#9CB86E", 50), new ShapeGradientStop("#DDEBCF", 100)];
     * ```
     */
    constructor(color: Color | number | (string & {}), position: number);
}

/**
 * The `ShapeLine` class represents a shape line/border.
 *
 * The {@link ShapeLine} class represents the formatting properties for the line
 * of a Shape element. It is a sub property of the {@link ShapeFormat} class and
 * is used with the {@link ShapeFormat#setLine} method.
 *
 * For 2D shapes the line property usually represents the border.
 *
 * It is used in conjunction with the {@link Shape} class.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of the
 * line properties.
 *
 * ```ts
 * import { Shape, ShapeLine, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Create a textbox shape with formatting.
 * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeLine().setColor("#FF0000").setDashType("DashDot"));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_line.png">
 */
export class ShapeLine {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeLine;
    /**
     * Create a new `ShapeLine` object to represent a Shape line/border.
     */
    constructor();
    /**
     * Set the color of a line/border.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as html like string.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * line properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeLine().setColor("#FF0000"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/shape_line_set_color.png">
     */
    setColor(color: Color | number | (string & {})): ShapeLine;
    /**
     * Set the dash type of the line or border.
     *
     * # Parameters
     *
     * - `dash_type`: A {@link ShapeLineDashType} enum value.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * line properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeLine().setDashType("DashDot"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_line_set_dash_type.png">
     */
    setDashType(dash_type: ShapeLineDashType): ShapeLine;
    /**
     * Set the shape line as hidden.
     *
     * The method is sometimes required to turn off a default line type in
     * order to highlight some other part of the line. This can also be
     * achieved more succinctly using the {@link ShapeFormat#setNoLine}
     * method.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off (not hidden) by default.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * line properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeLine().setHidden(true));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/shape_line_set_hidden.png">
     */
    setHidden(enable: boolean): ShapeLine;
    /**
     * Set the transparency of a line/border.
     *
     * Set the transparency of a line/border for a Shape element. You must also
     * specify a line color in order for the transparency to be applied.
     *
     * # Parameters
     *
     * - `transparency`: The color transparency in the range 0 <= transparency
     *   <= 100. The default value is 0.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * line properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeLine().setColor("#FF9900").setTransparency(50));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_line_set_transparency.png">
     */
    setTransparency(transparency: number): ShapeLine;
    /**
     * Set the width of the line or border.
     *
     * # Parameters
     *
     * - `width`: The width should be specified in increments of 0.25 of a
     *   point as in Excel. The width can be an number type that convert
     *   `Into` `number`. The default width is 0.75.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * line properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeLine().setWidth(10));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_line_set_width.png">
     */
    setWidth(width: number): ShapeLine;
}

/**
 * The `ShapePatternFill` class represents a the pattern fill for a shape
 * element.
 *
 * The {@link ShapePatternFill} class represents the formatting properties for the
 * pattern fill of a Shape element. In Excel a pattern fill is comprised of a
 * simple pixelated pattern and background and foreground colors
 *
 * `ShapePatternFill` is a sub property of the {@link ShapeFormat} class and is
 * used with the {@link ShapeFormat#setPatternFill} method.
 *
 * It is used in conjunction with the {@link Shape} class.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of the
 * pattern fill properties.
 *
 * ```ts
 * import { Shape, ShapePatternFill, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Create a textbox shape with formatting.
 * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapePatternFill().setPattern("Dotted20Percent").setBackgroundColor("Yellow").setForegroundColor("Red"));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_pattern_fill.png">
 */
export class ShapePatternFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapePatternFill;
    /**
     * Create a new `ShapePatternFill` object to represent a Shape pattern fill.
     */
    constructor();
    /**
     * Set the background color of a Shape pattern fill element.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     */
    setBackgroundColor(color: Color | number | (string & {})): ShapePatternFill;
    /**
     * Set the foreground color of a Shape pattern fill element.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     */
    setForegroundColor(color: Color | number | (string & {})): ShapePatternFill;
    /**
     * Set the pattern of a Shape pattern fill element.
     *
     * See the example above.
     *
     * # Parameters
     *
     * - `pattern`: The pattern property defined by a {@link ShapePatternFillType} enum value.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * pattern fill properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapePatternFill().setPattern("Dotted20Percent").setBackgroundColor("Yellow").setForegroundColor("Red"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_pattern_fill.png">
     */
    setPattern(pattern: ShapePatternFillType): ShapePatternFill;
}

/**
 * The `ShapeSolidFill` class represents a the solid fill for a shape element.
 *
 * The {@link ShapeSolidFill} class represents the formatting properties for the
 * solid fill of a Shape element. In Excel a solid fill is a single color fill
 * without a pattern or gradient.
 *
 * `ShapeSolidFill` is a sub property of the {@link ShapeFormat} class and is used
 * with the {@link ShapeFormat#setSolidFill} method.
 *
 * It is used in conjunction with the {@link Shape} class.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of the
 * solid fill properties.
 *
 * ```ts
 * // Create a textbox shape with formatting.
 * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeSolidFill().setColor("#8ED154").setTransparency(50));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_solid_fill_set_transparency.png">
 */
export class ShapeSolidFill {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeSolidFill;
    /**
     * Create a new `ShapeSolidFill` object to represent a Shape solid fill.
     */
    constructor();
    /**
     * Set the color of a solid fill.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or
     *   a type that can convert `Into` a {@link Color}.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * solid fill properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeSolidFill().setColor("#8ED154"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_solid_fill_set_color.png">
     */
    setColor(color: Color | number | (string & {})): ShapeSolidFill;
    /**
     * Set the transparency of a solid fill.
     *
     * Set the transparency of a solid fill color for a Shape element. You must
     * also specify a line color in order for the transparency to be applied.
     *
     * # Parameters
     *
     * - `transparency`: The color transparency in the range 0 <= transparency
     *   <= 100. The default value is 0.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * solid fill properties.
     *
     * ```ts
     * // Create a textbox shape with formatting.
     * const textbox = Shape.textbox().setText("This is some text").setFormat(new ShapeSolidFill().setColor("#8ED154").setTransparency(50));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_solid_fill_set_transparency.png">
     */
    setTransparency(transparency: number): ShapeSolidFill;
}

/**
 * The `ShapeText` class represents the text options for a shape element.
 *
 * The {@link ShapeText} class represents the text option properties for a Shape
 *  element:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/shape_text_options_dialog.png">
 *
 * Currently only the vertical, horizontal and text direction properties are
 * supported.
 *
 * `ShapeText` is a sub property of the {@link ShapeFormat} class and is used with
 * the {@link Shape#setTextOptions} method. See also {@link ShapeFont}.
 *
 * It is used in conjunction with the {@link Shape} class.
 *
 * # Examples
 *
 * This example demonstrates adding a Textbox shape and setting some of the
 * text option properties.
 *
 * ```ts
 * // Create a textbox shape and add some text.
 * const textbox = Shape.textbox().setText("古池や\n蛙飛び込む\n水の音").setTextOptions(new ShapeText().setDirection("Rotate90EastAsian"));
 *
 * // Insert a textbox in a cell.
 * worksheet.insertShape(1, 1, textbox);
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/shape_text_options_set_direction.png">
 */
export class ShapeText {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): ShapeText;
    /**
     * Create a new `ShapeText` object to represent the text options for a
     * Shape element.
     */
    constructor();
    /**
     * Set the text direction of the text in the text box.
     *
     * This is useful for languages that display text vertically.
     *
     * # Parameters
     *
     * - `direction`: The {@link ShapeTextDirection} of the text.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * text option properties.
     *
     * ```ts
     * // Create a textbox shape and add some text.
     * const textbox = Shape.textbox().setText("古池や\n蛙飛び込む\n水の音").setTextOptions(new ShapeText().setDirection("Rotate90EastAsian"));
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/shape_text_options_set_direction.png">
     */
    setDirection(direction: ShapeTextDirection): ShapeText;
    /**
     * Set the horizontal alignment for the text in a shape textbox.
     *
     * This method sets the horizontal alignment for the text in a shape while
     * {@link ShapeText#setVerticalAlignment} sets the alignment for the text
     * bounding box. See the example below.
     *
     * # Parameters
     *
     * - `alignment`: A {@link ShapeTextHorizontalAlignment} enum value.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape and setting some of the
     * text option properties. This highlights the difference between
     * horizontal and vertical centering.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.ShapeText.html#method.set_horizontal_alignment).
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/shape_text_set_horizontal_alignment.png">
     */
    setHorizontalAlignment(alignment: ShapeTextHorizontalAlignment): ShapeText;
    /**
     * Set the vertical alignment for the textbox in a shape.
     *
     * This method sets the vertical alignment of the textbox in a shape while
     * {@link ShapeText#setHorizontalAlignment} sets the alignment for the
     * text within the textbox. See the example above.
     *
     * # Parameters
     *
     * - `alignment`: A {@link ShapeTextVerticalAlignment} enum value.
     */
    setVerticalAlignment(alignment: ShapeTextVerticalAlignment): ShapeText;
}

/**
 * The `Sparkline` class is used to create an object to represent a sparkline
 * that can be inserted into a worksheet.
 *
 * Sparklines are a feature of Excel 2010+ which allows you to add small charts
 * to worksheet cells. These are useful for showing data trends in a compact
 * visual format.
 *
 * <img src="https://rustxlsxwriter.github.io/images/sparklines1.png">
 *
 * The following example was used to generate the above file.
 *
 * ```ts
 * import { Sparkline, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Some sample data to plot.
 * const data = [[-2, 2, 3, -1, 0], [30, 20, 33, 20, 15], [1, -1, -1, 1, -1]];
 *
 * worksheet.writeRowMatrix(0, 0, data);
 *
 * // Add a line sparkline (the default) with markers.
 * const sparkline1 = new Sparkline().setRange(["Sheet1", 0, 0, 0, 4]).showMarkers(true);
 *
 * worksheet.addSparkline(0, 5, sparkline1);
 *
 * // Add a column sparkline with non-default style.
 * const sparkline2 = new Sparkline().setRange(["Sheet1", 1, 0, 1, 4]).setType("Column").setStyle(12);
 *
 * worksheet.addSparkline(1, 5, sparkline2);
 *
 * // Add a win/loss sparkline with negative values highlighted.
 * const sparkline3 = new Sparkline().setRange(["Sheet1", 2, 0, 2, 4]).setType("WinLose").showNegativePoints(true);
 *
 * worksheet.addSparkline(2, 5, sparkline3);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * In Excel sparklines can be added as a single entity in a cell that refers to
 * a 1D data range or as a "group" sparkline that is applied across a 1D range
 * and refers to data in a 2D range. A grouped sparkline uses one sparkline for
 * the specified range and any changes to it are applied to the entire
 * sparkline group.
 *
 * The {@link Worksheet#addSparkline} method
 * shown allows you to add a sparkline to a single cell that displays data from
 * a 1D range of cells whereas the
 * {@link Worksheet#addSparklineGroup}
 * method applies the group sparkline to a range.
 */
export class Sparkline {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Sparkline;
    /**
     * Create a new Sparkline object.
     */
    constructor();
    /**
     * Change the data range order for 2D data ranges in grouped sparklines.
     *
     * When creating grouped sparklines via the
     * {@link Worksheet#addSparklineGroup}
     * method, the data range that the sparkline is applied to is in row-major
     * order, i.e., row by row. If required, you can change this to column-major
     * order using this method.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setColumnOrder(enable: boolean): Sparkline;
    /**
     * Set the maximum vertical value for a sparkline.
     *
     * Set the maximum bound to be displayed for the vertical axis of a
     * sparkline.
     *
     * # Parameters
     *
     * `max` - The maximum bound for the axes.
     */
    setCustomMax(max: number): Sparkline;
    /**
     * Set the minimum vertical value for a sparkline.
     *
     * Set the minimum bound to be displayed for the vertical axis of a
     * sparkline.
     *
     * # Parameters
     *
     * `min` - The minimum bound for the axes.
     */
    setCustomMin(min: number): Sparkline;
    /**
     * Set the an optional date axis for the sparkline data.
     *
     * In general Excel graphs sparklines at equally spaced X intervals.
     * However, it is also possible to specify an optional range of dates that
     * can be used as the X values `setDateRange()`.
     *
     * # Parameters
     *
     * - `range`: A 1D range that contains the dates used to plot the
     *   sparkline. This can be specified in different ways; see
     *   `IntoChartRange` for details.
     */
    setDateRange(range: ChartRangeLike): Sparkline;
    /**
     * Turn on and set the color the sparkline first point marker.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as a html string.
     */
    setFirstPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * Set the maximum vertical value for a group of sparklines.
     *
     * Set the maximum vertical value for a group of sparklines based on the
     * maximum value of the group.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setGroupMax(enable: boolean): Sparkline;
    /**
     * Set the minimum vertical value for a group of sparklines.
     *
     * Set the minimum vertical value for a group of sparklines based on the
     * minimum value of the group.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setGroupMin(enable: boolean): Sparkline;
    /**
     * Turn on and set the color the sparkline highest point marker.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as a html string.
     */
    setHighPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * Turn on and set the color the sparkline last point marker.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as a html string.
     */
    setLastPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * Set the weight/width of the sparkline line.
     *
     * # Parameters
     *
     * - `weight`: The weight/width of the sparkline line. The width can be an
     *   number type that convert `Into` `number`. The default is 0.75.
     */
    setLineWeight(weight: number): Sparkline;
    /**
     * Turn on and set the color the sparkline lowest point marker.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as a html string.
     */
    setLowPointColor(color: Color | number | (string & {})): Sparkline;
    /**
     * Turn on and set the color the sparkline point markers.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as a html string.
     */
    setMarkersColor(color: Color | number | (string & {})): Sparkline;
    /**
     * Turn on and set the color the sparkline negative point markers.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as a html string.
     */
    setNegativePointsColor(color: Color | number | (string & {})): Sparkline;
    /**
     * Set the range of the sparkline data.
     *
     * This method is used to set the location of the data from which the
     * sparkline will be plotted. This constitutes the Y values of the
     * sparkline.
     *
     * By default the X values of the sparkline are taken as evenly spaced
     * increments. However, it is also possible to specify date values for the
     * X axis using the
     * {@link Sparkline#setDateRange} method.
     *
     * The range can either be a 1D range when used with
     * {@link Worksheet#addSparkline} or a
     * 2D range with used with
     * {@link Worksheet#addSparklineGroup}.
     *
     * # Parameters
     *
     * - `range`: A 1D or 2D range that contains the data that will be plotted
     *   in the sparkline. This can specified in different ways, see
     *   `IntoChartRange` for details.
     */
    setRange(range: ChartRangeLike): Sparkline;
    /**
     * Display the sparkline in right to left, reversed order.
     *
     * Change the default direction of the sparkline so that it is plotted from
     * right to left instead of the default left to right.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setRightToLeft(enable: boolean): Sparkline;
    /**
     * Set the color of a sparkline.
     *
     * # Parameters
     *
     * - `color`: The color property defined by a {@link Color} enum value or a
     *   type that can convert `Into` a {@link Color} such as a html string.
     *
     * # Examples
     *
     * The following example demonstrates adding a sparkline to a worksheet.
     *
     * ```ts
     * // Create a default line sparkline and set its color.
     * const sparkline = new Sparkline().setRange(["Sheet1", 0, 0, 0, 4]).setSparklineColor("#CF6348");
     *
     * // Add it to the worksheet.
     * worksheet.addSparkline(0, 5, sparkline);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_set_sparkline_color.png">
     */
    setSparklineColor(color: Color | number | (string & {})): Sparkline;
    /**
     * Set the sparkline style type.
     *
     * The `setStyle()` method is used to set the style of the sparkline to
     * one of 36 built-in styles. The default style is 1. The image below shows
     * the 36 default styles. The index is counted from the top left and then
     * in column-row order.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_styles.png">
     *
     * # Parameters
     *
     * - `style`: An integer value in the range 1-36.
     */
    setStyle(style: number): Sparkline;
    /**
     * Set the type of sparkline.
     *
     * The type of the sparkline can be one of the following:
     *
     * - `"Line"`: A line style sparkline. This is the default.
     *
     *   <img src="https://rustxlsxwriter.github.io/images/sparkline_type_line.png">
     *
     * - `"Column"`: A histogram style sparkline.
     *
     *   <img src="https://rustxlsxwriter.github.io/images/sparkline_type_column.png">
     *
     * - `"WinLose"`: A positive/negative style sparkline. It
     *   looks similar to a histogram but all the bars are the same height,
     *
     *   <img src="https://rustxlsxwriter.github.io/images/sparkline_type_winlose.png">
     *
     * # Parameters
     *
     * - `sparkline_type`: A {@link SparklineType} value.
     */
    setType(sparkline_type: SparklineType): Sparkline;
    /**
     * Display the horizontal axis for a sparkline.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_axis.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showAxis(enable: boolean): Sparkline;
    /**
     * Set the option for displaying empty cells in a sparkline.
     *
     * The options are:
     *
     * - `"Gaps"`: Show empty cells in the chart as gaps. The
     *   default.
     * - `"Zero"`: Show empty cells in the chart as zeroes.
     * - `"Connected"`: Show empty cells in the chart
     *   connected by a line to the previous point.
     *
     * # Parameters
     *
     * `option` - A {@link ChartEmptyCells} enum value.
     */
    showEmptyCellsAs(option: ChartEmptyCells): Sparkline;
    /**
     * Display the first point in a sparkline with a marker.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_first_point.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showFirstPoint(enable: boolean): Sparkline;
    /**
     * Display data from hidden rows or columns in a sparkline.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showHiddenData(enable: boolean): Sparkline;
    /**
     * Display the highest point(s) in a sparkline with a marker.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_high_point.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showHighPoint(enable: boolean): Sparkline;
    /**
     * Display the last point in a sparkline with a marker.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_last_point.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showLastPoint(enable: boolean): Sparkline;
    /**
     * Display the lowest point(s) in a sparkline with a marker.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_low_point.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showLowPoint(enable: boolean): Sparkline;
    /**
     * Display markers for all points in the sparkline.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_markers.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showMarkers(enable: boolean): Sparkline;
    /**
     * Display the negative points in a sparkline with markers.
     *
     * <img src="https://rustxlsxwriter.github.io/images/sparkline_negative_points.png">
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    showNegativePoints(enable: boolean): Sparkline;
}

/**
 * The `Table` class represents a worksheet table.
 *
 * Tables in Excel are a way of grouping a range of cells into a single entity
 * that has common formatting or that can be referenced in formulas. Tables
 * can have column headers, autofilters, total rows, column formulas, and
 * different formatting styles.
 *
 * The image below shows a default table in Excel with the default properties
 * displayed in the ribbon bar.
 *
 * <img src="https://rustxlsxwriter.github.io/images/table_intro.png">
 *
 * A table is added to a worksheet via the
 * {@link Worksheet#addTable} method. The headers
 * and total row of a table should be configured via a `Table` class, but the
 * table data can be added using standard
 * {@link Worksheet#write} methods:
 *
 * ```ts
 * import { Table, TableColumn, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Some sample data for the table.
 * const items = ["Apples", "Pears", "Bananas", "Oranges"];
 * const data = [[10000, 5000, 8000, 6000], [2000, 3000, 4000, 5000], [6000, 6000, 6500, 6000], [500, 300, 200, 700]];
 *
 * // Write the table data.
 * worksheet.writeColumn(3, 1, items);
 * worksheet.writeRowMatrix(3, 2, data);
 *
 * // Set the column widths for clarity.
 * worksheet.setColumnRangeWidth(1, 6, 12);
 *
 * // Create a new table and configure it.
 * const columns = [new TableColumn().setHeader("Product").setTotalLabel("Totals"), new TableColumn().setHeader("Quarter 1").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 2").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 3").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 4").setTotalFunction("Sum"), new TableColumn().setHeader("Year").setTotalFunction("Sum").setFormula("SUM(Table1[@[Quarter 1]:[Quarter 4]])")];
 *
 * const table = new Table().setColumns(columns).setTotalRow(true);
 *
 * // Add the table to the worksheet.
 * worksheet.addTable(2, 1, 7, 6, table);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/table_set_columns.png">
 *
 * For more information on tables see the Microsoft documentation on [Overview
 * of Excel tables].
 *
 * [Overview of Excel tables]:
 *     https://support.microsoft.com/en-us/office/overview-of-excel-tables-7ab0bb7d-3a9e-4b56-a3c9-6c94334e492c
 */
export class Table {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Table;
    /**
     * Create a new Table object instance.
     *
     * Create a table that can be added to a data range of a worksheet. The
     * headers, totals, formulas, and other properties can be set via the
     * `Table::*` methods shown below. The data should be added to the table
     * region using the standard
     * {@link Worksheet#write} methods.
     *
     * # Examples
     *
     * Example of creating a new table and adding it to a worksheet.
     *
     * ```ts
     * import { Table, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Some sample data for the table.
     * const items = ["Apples", "Pears", "Bananas", "Oranges"];
     * const data = [[10000, 5000, 8000, 6000], [2000, 3000, 4000, 5000], [6000, 6000, 6500, 6000], [500, 300, 200, 700]];
     *
     * // Write the table data.
     * worksheet.writeColumn(3, 1, items);
     * worksheet.writeRowMatrix(3, 2, data);
     *
     * // Set the column widths for clarity.
     * worksheet.setColumnRangeWidth(1, 6, 12);
     *
     * // Create a new table.
     * const table = new Table();
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     *
     * // Save the file to disk.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_header_row2.png">
     */
    constructor();
    /**
     * Set the alt text title for the table to help accessibility.
     *
     * The alt text title is used in conjunction with the alt text, and the
     * {@link Table#setAltText} method, to provide context for the table. It
     * is only displayed as a title in Excel for Windows.
     *
     * # Parameters
     *
     * - `title`: The alt text title string to add to the table.
     */
    setAltTextTitle(title: string): Table;
    /**
     * Set the alt text for the table to help accessibility.
     *
     * The alt text is used with screen readers to help people with visual
     * disabilities.
     *
     * See the following Microsoft documentation on [Everything you need to
     * know to write effective alt
     * text](https://support.microsoft.com/en-us/office/everything-you-need-to-know-to-write-effective-alt-text-df98f884-ca3d-456c-807b-1a1fa82f5dc2).
     *
     * # Parameters
     *
     * - `alt_text`: The alt text string to add to the table.
     *
     * # Examples
     *
     * Example of adding a worksheet table with alt text.
     *
     * ```ts
     * // Create a new table with alt text.
     * const table = new Table().setAltText("Table with volume data for fruit sales.");
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/table_set_alt_text.png">
     */
    setAltText(alt_text: string): Table;
    /**
     * Turn on/off the autofilter for a table.
     *
     * By default, Excel adds an autofilter to the header of a table. This
     * method can be used to turn it off if necessary.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     *
     * # Examples
     *
     * Example of turning off the autofilter in a worksheet table.
     *
     * ```ts
     * // Create a new table and configure the autofilter.
     * const table = new Table().setAutofilter(false);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/table_set_autofilter.png">
     */
    setAutofilter(enable: boolean): Table;
    /**
     * Turn on/off banded columns for a table.
     *
     * By default, Excel uses the same format color for each data column in a
     * table but alternates the color of rows. If you wish, you can set "banded"
     * columns of alternating colors in a table to distinguish each data column.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of turning on the banded columns property in a worksheet table. These
     * are normally off by default,
     *
     * ```ts
     * // Create a new table and configure the banded columns (but turn off banded
     * // rows for clarity).
     * const table = new Table().setBandedColumns(true).setBandedRows(false);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/table_set_banded_columns.png">
     */
    setBandedColumns(enable: boolean): Table;
    /**
     * Turn on/off banded rows for a table.
     *
     * By default, Excel uses "banded" rows of alternating colors in a table to
     * distinguish each data row, like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_header_row2.png">
     *
     * If you prefer not to have this type of formatting, you can turn it off,
     * see the example below.
     *
     * Note, you can also select a table style without banded rows using the
     * {@link Table#setStyle} method.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     * # Examples
     *
     * Example of turning off the banded rows property in a worksheet table.
     *
     * ```ts
     * // Create a new table and configure the banded rows.
     * const table = new Table().setBandedRows(false);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_banded_rows.png">
     */
    setBandedRows(enable: boolean): Table;
    /**
     * Set properties for the columns in a table.
     *
     * Set the properties for columns in a worksheet table via an array of
     * {@link TableColumn} structs. This can be used to set the following
     * properties of a table column:
     *
     * - The header caption.
     * - The total row caption.
     * - The total row subtotal function.
     * - A formula for the column.
     *
     * # Parameters
     *
     * - `columns`: An array reference of {@link TableColumn} structs. Use
     *   {@link TableColumn | `new TableColumn()`} to get default values.
     *
     * # Examples
     *
     * Example of creating a worksheet table.
     *
     * ```ts
     * // Create a new table and configure it.
     * const columns = [new TableColumn().setHeader("Product").setTotalLabel("Totals"), new TableColumn().setHeader("Quarter 1").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 2").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 3").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 4").setTotalFunction("Sum"), new TableColumn().setHeader("Year").setTotalFunction("Sum").setFormula("SUM(Table1[@[Quarter 1]:[Quarter 4]])")];
     *
     * const table = new Table().setColumns(columns).setTotalRow(true);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 7, 6, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_columns.png">
     */
    setColumns(columns: TableColumn[]): Table;
    /**
     * Turn on/off the first column highlighting for a table.
     *
     * The first column of a worksheet table is often used for a list of items,
     * whereas the other columns are more commonly used for data. In these
     * cases, it is sometimes desirable to highlight the first column differently.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of turning on the first column highlighting property in a
     * worksheet table. This is normally off by default,
     *
     * ```ts
     * // Create a new table and configure the first column highlighting.
     * const table = new Table().setFirstColumn(true);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_first_column.png">
     */
    setFirstColumn(enable: boolean): Table;
    /**
     * Turn on/off the header row for a table.
     *
     * Turn on or off the header row in the table. The header row displays the
     * column names and, unless it is turned off, an autofilter. It is on by
     * default.
     *
     * The header row will display default captions such as `Column 1`, `Column
     * 2`, etc. These captions can be overridden using the
     * {@link Table#setColumns} method, see the examples below. They shouldn't
     * be written or overwritten using standard
     * {@link Worksheet#write} methods since that will
     * cause a warning when the file is loaded in Excel.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     *
     * # Examples
     *
     * Example of adding a worksheet table with a default header.
     *
     * ```ts
     * // Create a new table.
     * const table = new Table();
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_header_row2.png">
     *
     * Example of turning off the default header on a worksheet table. Note,
     * that the table range has been adjusted in relation to the previous
     * example to account for the missing header.
     *
     * ```ts
     * // Create a new table and configure the header.
     * const table = new Table().setHeaderRow(false);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 5, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_header_row.png">
     *
     * Example of adding a worksheet table with a user defined header captions.
     *
     * ```ts
     * // Set the captions for the header row.
     * const columns = [new TableColumn().setHeader("Product"), new TableColumn().setHeader("Quarter 1"), new TableColumn().setHeader("Quarter 2"), new TableColumn().setHeader("Quarter 3"), new TableColumn().setHeader("Quarter 4")];
     *
     * // Create a new table and configure the column headers.
     * const table = new Table().setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_header_row3.png">
     */
    setHeaderRow(enable: boolean): Table;
    /**
     * Turn on/off the last column highlighting for a table.
     *
     * The last column of a worksheet table is often used for a `SUM()` or
     * other formula operating on the data in the other columns. In these
     * cases, it is sometimes required to highlight the last column differently.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of turning on the last column highlighting property in a
     * worksheet table. This is normally off by default,
     *
     * ```ts
     * // Add a structured reference formula to the last column and set the header
     * // caption. The last column in `addTable()` should be extended to account
     * // for this extra column.
     * const columns = [new TableColumn(), new TableColumn(), new TableColumn(), new TableColumn(), new TableColumn(), new TableColumn().setHeader("Totals").setFormula("SUM(Table1[@[Column2]:[Column5]])")];
     *
     * // Create a new table and configure the last column highlighting.
     * const table = new Table().setLastColumn(true).setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 6, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_last_column.png">
     */
    setLastColumn(enable: boolean): Table;
    /**
     * Set the name for a table.
     *
     * The name of a worksheet table in Excel is similar to a defined name
     * representing a data region, and it can be used in structured reference
     * formulas.
     *
     * By default, Excel and `wasm-xlsxwriter` use a `Table1` .. `TableN`
     * naming convention for tables in a workbook. If required, you can set an
     * alternative user-defined name using this function. The name must follow
     * the Excel naming rules described in `"NameError"`. It is best
     * to keep the name to simple words with alphabetic characters and
     * non-leading digits. If in doubt test the name in Excel. The name is
     * validated when the table is added with
     * {@link Worksheet#addTable}.
     *
     * The name must also be unique across the workbook and cannot conflict
     * with a Defined name. Duplicate names are validated when the workbook is
     * saved.
     *
     * # Parameters
     *
     * - `name`: The name of the table. It must be unique across the workbook.
     *
     * # Examples
     *
     * Example of setting the name of a worksheet table.
     *
     * ```ts
     * // Create a new table and set the name.
     * const table = new Table().setName("ProduceSales");
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/table_set_name.png">
     */
    setName(name: string): Table;
    /**
     * Set the style for a table.
     *
     * Excel supports 61 different styles for tables divided into Light, Medium,
     * and Dark categories.
     *
     * <img src="https://rustxlsxwriter.github.io/images/table_styles.png">
     *
     * You can set one of these styles using a {@link TableStyle} enum value. The
     * default table style in Excel is equivalent to `"Medium9"`.
     *
     * # Parameters
     *
     * - `style`: a {@link TableStyle} enum value.
     *
     * # Examples
     *
     * Example of setting the style of a worksheet table.
     *
     * ```ts
     * // Create a new table and set the style.
     * const table = new Table().setStyle("Medium10");
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/table_set_style.png">
     */
    setStyle(style: TableStyle): Table;
    /**
     * Turn on a totals row for a table.
     *
     * The `setTotalRow()` method can be used to turn on the total row in the
     * last row of a table. The total row is distinguished from the other rows
     * by a different formatting and with dropdown `SUBTOTAL()` functions.
     *
     * Note, you will need to use {@link TableColumn} methods to populate this row.
     * Overwriting the total row cells with `worksheet.write()` calls will
     * cause Excel to warn that the table is corrupt when loading the file.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * Example of turning on the "totals" row at the bottom of a worksheet
     * table. Note, this just turns on the total run it doesn't add captions or
     * subtotal functions. See the next example below.
     *
     * ```ts
     * // Create a new table and configure the total row.
     * const table = new Table().setTotalRow(true);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 7, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_total_row.png">
     *
     * Example of turning on the "totals" row at the bottom of a worksheet
     * table with captions and subtotal functions.
     *
     * ```ts
     * // Set the caption and subtotal in the total row.
     * const columns = [new TableColumn().setTotalLabel("Totals"), new TableColumn().setTotalFunction("Sum"), new TableColumn().setTotalFunction("Sum"), new TableColumn().setTotalFunction("Sum"), new TableColumn().setTotalFunction({ Custom: new Formula("SUM([Column5])") })];
     *
     * // Create a new table and configure the total row.
     * const table = new Table().setTotalRow(true).setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 7, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_total_row2.png">
     */
    setTotalRow(enable: boolean): Table;
}

/**
 * The `TableColumn` class represents a table column.
 *
 * The `TableColumn` class is used to set the properties for columns in a
 * worksheet {@link Table}. This can be used to set the following properties of a
 * table column:
 *
 * - The header caption.
 * - The total row caption.
 * - The total row subtotal function.
 * - A formula for the column.
 *
 * This object is used in conjunction with the {@link Table#setColumns} method.
 *
 * # Examples
 *
 * Example of creating a worksheet table.
 *
 * ```ts
 * import { Table, TableColumn, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Some sample data for the table.
 * const items = ["Apples", "Pears", "Bananas", "Oranges"];
 * const data = [[10000, 5000, 8000, 6000], [2000, 3000, 4000, 5000], [6000, 6000, 6500, 6000], [500, 300, 200, 700]];
 *
 * // Write the table data.
 * worksheet.writeColumn(3, 1, items);
 * worksheet.writeRowMatrix(3, 2, data);
 *
 * // Set the column widths for clarity.
 * worksheet.setColumnRangeWidth(1, 6, 12);
 *
 * // Create a new table and configure it.
 * const columns = [new TableColumn().setHeader("Product").setTotalLabel("Totals"), new TableColumn().setHeader("Quarter 1").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 2").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 3").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 4").setTotalFunction("Sum"), new TableColumn().setHeader("Year").setTotalFunction("Sum").setFormula("SUM(Table1[@[Quarter 1]:[Quarter 4]])")];
 *
 * const table = new Table().setColumns(columns).setTotalRow(true);
 *
 * // Add the table to the worksheet.
 * worksheet.addTable(2, 1, 7, 6, table);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/table_set_columns.png">
 */
export class TableColumn {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): TableColumn;
    /**
     * Create a new `TableColumn` to configure a Table column.
     */
    constructor();
    /**
     * Set the format for a table column.
     *
     * It is sometimes required to format the data in the columns of a table.
     * This can be done using the standard
     * {@link Worksheet#writeWithFormat} method,
     * but the format can also be applied separately using
     * `TableColumn.set_format()`.
     *
     * The most common format property to set for a table column is the {@link Format#setNumFormat | number
     * format}, see the example below.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the data cells in the column.
     *
     * # Examples
     *
     * Example of adding a format to a column in a worksheet table.
     *
     * ```ts
     * // Create a number format for number columns in the table.
     * const format = new Format().setNumFormat("$#,##0.00");
     *
     * // Add a format to the number/currency columns.
     * const columns = [new TableColumn().setHeader("Product"), new TableColumn().setHeader("Q1").setFormat(format), new TableColumn().setHeader("Q2").setFormat(format), new TableColumn().setHeader("Q3").setFormat(format), new TableColumn().setHeader("Q4").setFormat(format)];
     *
     * // Create a new table and configure the columns.
     * const table = new Table().setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/tablecolumn_set_format.png">
     */
    setFormat(format: string | Format): TableColumn;
    /**
     * Set the formula for a table column.
     *
     * It is a common use case to add a summation column as the last column in a
     * table. These are constructed with a special class of Excel formulas
     * called [Structured References], which can refer to an entire table or
     * rows or columns of data within the table. For example, to sum the data
     * for several columns in a single row, you might use a formula like
     * this: `SUM(Table1[@[Quarter 1]:[Quarter 4]])`.
     *
     * [Structured References]:
     *     https://support.microsoft.com/en-us/office/using-structured-references-with-excel-tables-f5ed2452-2337-4f71-bed3-c8ae6d2b276e
     *
     * # Parameters
     *
     * - `formula`: The formula to be applied to the column as a string or
     *   {@link Formula}.
     *
     * # Examples
     *
     * Example of adding a formula to a column in a worksheet table.
     *
     * ```ts
     * // Add a structured reference formula to the last column and set the header
     * // caption.
     * const columns = [new TableColumn().setHeader("Product"), new TableColumn().setHeader("Quarter 1"), new TableColumn().setHeader("Quarter 2"), new TableColumn().setHeader("Quarter 3"), new TableColumn().setHeader("Quarter 4"), new TableColumn().setHeader("Totals").setFormula("SUM(Table1[@[Quarter 1]:[Quarter 4]])")];
     *
     * // Create a new table and configure the columns.
     * const table = new Table().setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 6, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/tablecolumn_set_formula.png">
     */
    setFormula(formula: string | Formula): TableColumn;
    /**
     * Set the format for the header of the table column.
     *
     * The `set_header_format` method can be used to set the format for the
     * column header in a worksheet table.
     *
     * # Parameters
     *
     * - `format`: The {@link Format} property for the column header.
     *
     * # Examples
     *
     * Example of adding a header format to a column in a worksheet table.
     *
     * ```ts
     * const format1 = new Format().setFontColor("#FF0000");
     * const format2 = new Format().setFontColor("#00FF00");
     * const format3 = new Format().setFontColor("#0000FF");
     * const format4 = new Format().setFontColor("#FFFF00");
     *
     * // Add a format to the columns headers.
     * const columns = [new TableColumn().setHeader("Product"), new TableColumn().setHeader("Quarter 1").setHeaderFormat(format1), new TableColumn().setHeader("Quarter 2").setHeaderFormat(format2), new TableColumn().setHeader("Quarter 3").setHeaderFormat(format3), new TableColumn().setHeader("Quarter 4").setHeaderFormat(format4)];
     *
     * // Create a new table and configure the columns.
     * const table = new Table().setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/tablecolumn_set_header_format.png">
     */
    setHeaderFormat(format: string | Format): TableColumn;
    /**
     * Set the header caption for a table column.
     *
     * Excel uses default captions such as `Column 1`, `Column 2`, etc., for
     * the headers on a worksheet table. These can be set to a user-defined
     * value using the `setHeader()` method.
     *
     * The column header names in a table must be different from each other
     * and must be 255 characters or less. Names that don't meet these rules
     * will raise a validation error when using
     * {@link Worksheet#addTable}.
     *
     * # Parameters
     *
     * - `caption`: The caption/name of the column header. It must be unique
     *   for the table and 255 characters or less.
     *
     * # Examples
     *
     * Example of adding a worksheet table with a user defined header captions.
     *
     * ```ts
     * // Set the captions for the header row.
     * const columns = [new TableColumn().setHeader("Product"), new TableColumn().setHeader("Quarter 1"), new TableColumn().setHeader("Quarter 2"), new TableColumn().setHeader("Quarter 3"), new TableColumn().setHeader("Quarter 4")];
     *
     * // Create a new table and configure the column headers.
     * const table = new Table().setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 6, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_header_row3.png">
     */
    setHeader(caption: string): TableColumn;
    /**
     * Set the total function for the total row of a table column.
     *
     * Set the `SUBTOTAL()` function for the "totals" row of a table column.
     *
     * The standard Excel subtotal functions are available via the
     * {@link TableFunction} enum values. The Excel functions are:
     *
     * - Average
     * - Count
     * - Count Numbers
     * - Maximum
     * - Minimum
     * - Sum
     * - Standard Deviation
     * - Variance
     * - Custom - User-defined function or formula
     *
     * Note, overwriting the total row cells with `worksheet.write()` calls
     * will cause Excel to warn that the table is corrupt when loading the
     * file.
     *
     * # Parameters
     *
     * - `function`: A {@link TableFunction} enum value equivalent to one of the
     *   available Excel `SUBTOTAL()` options.
     *
     * # Examples
     *
     * Example of turning on the "totals" row at the bottom of a worksheet
     * table with captions and subtotal functions.
     *
     * ```ts
     * // Set the caption and subtotal in the total row.
     * const columns = [new TableColumn().setTotalLabel("Totals"), new TableColumn().setTotalFunction("Sum"), new TableColumn().setTotalFunction("Sum"), new TableColumn().setTotalFunction("Sum"), new TableColumn().setTotalFunction({ Custom: new Formula("SUM([Column5])") })];
     *
     * // Create a new table and configure the total row.
     * const table = new Table().setTotalRow(true).setColumns(columns);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 7, 5, table);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_total_row2.png">
     */
    setTotalFunction(_function: TableFunction): TableColumn;
    /**
     * Set a label for the total row of a table column.
     *
     * It is possible to set a label for the totals row of a column instead of
     * a subtotal function. This is most often used to set a caption like
     * "Totals," as in the example above.
     *
     * Note, overwriting the total row cells with `worksheet.write()` calls
     * will cause Excel to warn that the table is corrupt when loading the
     * file.
     *
     * # Parameters
     *
     * - `label`: The label/caption of the total row of the column.
     */
    setTotalLabel(label: string): TableColumn;
}

/**
 * The `Url` class is used to define a worksheet URL.
 *
 * The `Url` class creates a URL type that can be used to write worksheet
 * URLs.
 *
 * In general, you would use the
 * {@link Worksheet#writeUrl} with a string
 * representation of the URL, like this:
 *
 * ```ts
 * worksheet.writeUrl(0, 0, "https://www.rust-lang.org");
 * ```
 *
 * The URL will then be displayed as expected in Excel:
 *
 * <img src="https://rustxlsxwriter.github.io/images/url_intro1.png">
 *
 * To differentiate a URL from an ordinary string (for example, when storing it
 * in a data structure), you can also represent the URL with a {@link Url} class:
 *
 * ```ts
 * worksheet.writeUrl(0, 0, new Url("https://www.rust-lang.org"));
 * ```
 *
 * Using a `Url` class also allows you to write a URL using the generic
 * {@link Worksheet#write} method:
 *
 * ```ts
 * worksheet.write(0, 0, new Url("https://www.rust-lang.org"));
 * ```
 *
 * There are three types of URLs/links supported by Excel and the
 * `wasm-xlsxwriter` library:
 *
 * 1. Web-based URIs like:
 *
 *    * `http://`, `https://`, `ftp://`, `ftps://`, `mailto:` and custom user
 *      links like `protocol://domain`.
 *
 * 2. Local file links using the `file://` URI.
 *
 *    * `file:///Book2.xlsx`
 *    * `file:///..\Sales\Book2.xlsx`
 *    * `file:///C:\Temp\Book1.xlsx`
 *    * `file:///Book2.xlsx#Sheet1!A1`
 *    * `file:///Book2.xlsx#'Sales Data'!A1:G5`
 *
 *    Most paths will be relative to the root folder, following the Windows
 *    convention, so most paths should start with `file:///`. For links to
 *    other Excel files, the URL string can include a sheet and cell reference
 *    after the `"#"` anchor, as shown in the last two examples above. When
 *    using Windows paths, like in the examples above, it is best to use a Rust
 *    raw string to avoid issues with the backslashes:
 *    `r"file:///C:\Temp\Book1.xlsx"`.
 *
 * 3. Internal links to a cell or range of cells in the workbook using the
 *    pseudo-URI `internal:`:
 *
 *    * `internal:Sheet2!A1`
 *    * `internal:Sheet2!A1:G5`
 *    * `internal:'Sales Data'!A1`
 *
 *    Worksheet references are typically of the form `Sheet1!A1`, where a
 *    worksheet and target cell should be specified. You can also link to a
 *    worksheet range using the standard Excel range notation like
 *    `Sheet1!A1:B2`. Excel requires that worksheet names containing spaces or
 *    non-alphanumeric characters are single-quoted as follows: `'Sales
 *    Data'!A1`.
 *
 * The library will escape the following characters in URLs as required by
 * Excel: ``\s " < > \ [ ] ` ^ { }``, unless the URL already contains `%xx`
 * style escapes. In that case, it is assumed that the URL was escaped
 * correctly by the user and will be passed directly to Excel.
 *
 * Excel has a limit of around 2080 characters in the URL string. URLs beyond
 * this limit will raise an error when written.
 *
 * # Examples
 *
 * An example of some of the features of URLs/hyperlinks.
 *
 * ```ts
 * import { Format, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Create a format to use in the worksheet.
 * const linkFormat = new Format().setFontColor("Red").setUnderline("Single");
 *
 * // Add a worksheet to the workbook.
 * const worksheet1 = workbook.addWorksheet();
 *
 * // Set the column width for clarity.
 * worksheet1.setColumnWidth(0, 26);
 *
 * // Write some URL links.
 * worksheet1.writeUrl(0, 0, "https://www.rust-lang.org");
 * worksheet1.writeUrlWithText(1, 0, "https://www.rust-lang.org", "Learn Rust");
 * worksheet1.writeUrlWithFormat(2, 0, "https://www.rust-lang.org", linkFormat);
 *
 * // Write some internal links.
 * worksheet1.writeUrl(4, 0, "internal:Sheet1!A1");
 * worksheet1.writeUrl(5, 0, "internal:Sheet2!C4");
 *
 * // Write some external links.
 * worksheet1.writeUrl(7, 0, "file:///C:\\Temp\\Book1.xlsx");
 * worksheet1.writeUrl(8, 0, "file:///C:\\Temp\\Book1.xlsx#Sheet1!C4");
 *
 * // Add another sheet to link to.
 * const worksheet2 = workbook.addWorksheet();
 * worksheet2.writeString(3, 2, "Here I am");
 * worksheet2.writeUrlWithText(4, 2, "internal:Sheet1!A6", "Go back");
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 *
 * Output file:
 *
 * <img src="https://rustxlsxwriter.github.io/images/app_hyperlinks.png">
 *
 * This is an example of creating a "Table of Contents" worksheet with links to
 * other worksheets in the workbook.
 *
 * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Url.html).
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/app_table_of_contents.png">
 */
export class Url {
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Create a copy that does not share state with this object.
     */
    clone(): Url;
    /**
     * Create a new Url object.
     *
     * # Parameters
     *
     * `link` - A string like type representing a URL.
     */
    constructor(link: string);
    /**
     * Set the alternative text for the URL.
     *
     * Set an alternative, user friendly, text for the URL.
     *
     * # Parameters
     *
     * `text` - The alternative text, as a string or string like type.
     *
     * # Examples
     *
     * The following example demonstrates writing a URL to a worksheet with
     * alternative text.
     *
     * ```ts
     * worksheet.write(0, 0, new Url("https://www.rust-lang.org").setText("Learn Rust"));
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/url_set_text.png">
     */
    setText(text: string): Url;
    /**
     * Set the screen tip for the URL.
     *
     * Set a screen tip when the user does a mouseover of the URL.
     *
     * # Parameters
     *
     * `tip` - The URL tip, as a string or string like type.
     */
    setTip(tip: string): Url;
}

/**
 * The `Workbook` class represents an Excel file in its entirety. It is the
 * starting point for creating a new Excel xlsx file.
 *
 * <img src="https://rustxlsxwriter.github.io/images/demo.png">
 *
 * # Examples
 *
 * Sample code to generate the Excel file shown above.
 *
 * ```ts
 * import { readFileSync } from "node:fs";
 * import { ExcelDateTime, Format, Formula, Image, Url, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Create some formats to use in the worksheet.
 * const boldFormat = new Format().setBold();
 * const decimalFormat = new Format().setNumFormat("0.000");
 * const dateFormat = new Format().setNumFormat("yyyy-mm-dd");
 * const mergeFormat = new Format().setBorder("Thin").setAlign("Center");
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Set the column width for clarity.
 * worksheet.setColumnWidth(0, 22);
 *
 * // Write a string without formatting.
 * worksheet.write(0, 0, "Hello");
 *
 * // Write a string with the bold format defined above.
 * worksheet.writeWithFormat(1, 0, "World", boldFormat);
 *
 * // Write some numbers.
 * worksheet.write(2, 0, 1);
 * worksheet.write(3, 0, 2.34);
 *
 * // Write a number with formatting.
 * worksheet.writeWithFormat(4, 0, 3.00, decimalFormat);
 *
 * // Write a formula.
 * worksheet.write(5, 0, new Formula("=SIN(PI()/4)"));
 *
 * // Write a date.
 * const date = ExcelDateTime.fromYmd(2023, 1, 25);
 * worksheet.writeWithFormat(6, 0, date, dateFormat);
 *
 * // Write some links.
 * worksheet.write(7, 0, new Url("https://www.rust-lang.org"));
 * worksheet.write(8, 0, new Url("https://www.rust-lang.org").setText("Rust"));
 *
 * // Write some merged cells.
 * worksheet.mergeRange(9, 0, 9, 1, "Merged cells", mergeFormat);
 *
 * // Insert an image.
 * const image = new Image(readFileSync("examples/rust_logo.png"));
 * worksheet.insertImage(1, 2, image);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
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
     * Create a defined name in the workbook to use as a variable.
     *
     * The `defineName()` method is used to define a variable name that can be
     * used to represent a value, a single cell, or a range of cells in a
     * workbook. These are sometimes referred to as "Named Ranges."
     *
     * Defined names are generally used to simplify or clarify formulas by
     * using descriptive variable names. For example:
     *
     * ```text
     *     // Global workbook name.
     *     workbook.define_name("Exchange_rate", "=0.96")?;
     *     worksheet.write_formula(0, 0, "=Exchange_rate")?;
     * ```
     *
     * A name defined like this is "global" to the workbook and can be used in
     * any worksheet in the workbook.  It is also possible to define a
     * local/worksheet name by prefixing it with the sheet name using the
     * syntax `"sheetname!defined_name"`:
     *
     * ```text
     *     // Local worksheet name.
     *     workbook.define_name('Sheet2!Sales', '=Sheet2!$G$1:$G$10')?;
     * ```
     *
     * See the full example below.
     *
     * Note, Excel has limitations on names used in defined names. See
     * `"NameError"` for details. It is best to keep the name to
     * simple words with alphabetic characters and non-leading digits. If in
     * doubt test the name in Excel.
     *
     * For local defined names sheet name must exist (at the time of saving)
     * and if the sheet name contains spaces or special characters you must
     * follow the Excel convention and enclose it in single quotes:
     *
     * ```text
     *     workbook.define_name("'New Data'!Sales", ""=Sheet2!$G$1:$G$10")?;
     * ```
     *
     * The rules for names in Excel are explained in the Microsoft Office
     * documentation on how to [Define and use names in
     * formulas](https://support.microsoft.com/en-us/office/define-and-use-names-in-formulas-4d0f13ac-53b7-422e-afd2-abd7ff379c64)
     * and subsections.
     *
     * # Parameters
     *
     * - `name`: The variable name to define.
     * - `formula`: The formula, value or range that the name defines..
     *
     * # Errors
     *
     * - `"NameError"` - The name doesn't meet one of Excel's
     *   criteria for defined names.
     *
     * # Examples
     *
     * Example of how to create defined names using the `wasm-xlsxwriter`
     * library.
     *
     * This functionality is used to define user friendly variable names to
     * represent a value, a single cell,  or a range of cells in a workbook.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Workbook.html#method.define_name).
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_defined_name1.png">
     *
     * Here is the output in the Excel Name Manager. Note that there is a
     * Global/Workbook "Sales" variable name and a Local/Worksheet version.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_defined_name2.png">
     */
    defineName(name: string, formula: string): Workbook;
    /**
     * Create a new Workbook object to represent an Excel spreadsheet file.
     *
     * The {@link Workbook | `new Workbook()`} constructor is used to create a new Excel workbook
     * object. This is used to create worksheets and add data prior to saving
     * everything to an xlsx file with `Workbook.save()`, or
     * `Workbook.saveToBuffer()`.
     *
     * **Note**: `wasm-xlsxwriter` can only create new files. It cannot read or
     * modify existing files.
     *
     * # Examples
     *
     * The following example demonstrates creating a simple workbook, with one
     * unused worksheet.
     *
     * ```ts
     * const workbook = new Workbook();
     *
     * const worksheet = workbook.addWorksheet();
     *
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/workbook_new.png">
     */
    constructor();
    /**
     * Add a recommendation to open the file in “read-only” mode.
     *
     * This method can be used to set the Excel “Read-only Recommended” option
     * that is available when saving a file. This presents the user of the file
     * with an option to open it in "read-only" mode. This means that any
     * changes to the file can’t be saved back to the same file and must be
     * saved to a new file.
     *
     * # Examples
     *
     * The following example demonstrates creating a simple workbook which opens
     * with a recommendation that the file should be opened in read only mode.
     *
     * ```ts
     * const workbook = new Workbook();
     *
     * const worksheet = workbook.addWorksheet();
     *
     * workbook.readOnlyRecommended();
     *
     * workbook.saveToBufferSync();
     * ```
     *
     * Alert when you open the output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/workbook_read_only_recommended.png">
     */
    readOnlyRecommended(): Workbook;
    /**
     * Save the workbook as an xlsx file and return its bytes.
     */
    saveToBufferSync(): Uint8Array;
    /**
     * Set the calculation mode for formulas in the workbook.
     *
     * By default Excel recalculates all the formulas in a `wasm-xlsxwriter`
     * file when it is opened, and then whenever a value that a formula depends
     * on changes. The `setCalculationMode()` method can be used to change
     * this behavior. See {@link CalculationMode} for the available modes.
     *
     * `"Manual"` is mainly of use for large workbooks with
     * slow formulas, where the user can trigger the calculation manually,
     * generally by pressing F9. In this mode Excel doesn't recalculate the
     * formulas when the file is opened, so it displays the formula results
     * stored in the file. Since `wasm-xlsxwriter` doesn't calculate formulas
     * these results will be 0 unless they have been set with
     * {@link Worksheet#setFormulaResult}
     * or {@link Formula#setResult}.
     *
     * # Parameters
     *
     * - `mode`: A {@link CalculationMode} enum value.
     *
     * # Examples
     *
     * The following example demonstrates setting the calculation mode of a
     * workbook to manual, so that Excel displays the stored formula result
     * when the file is opened instead of recalculating it.
     *
     * Note, that Excel has added a strike-through to the cell with the
     * calculation to indicate that the calculated value is stale.
     *
     * ```ts
     * const workbook = new Workbook();
     *
     * const worksheet = workbook.addWorksheet();
     *
     * // Write a formula and its result.
     * worksheet.writeFormula(0, 0, "=SUM(A2:A3)");
     * worksheet.setFormulaResult(0, 0, "30");
     * worksheet.writeNumber(1, 0, 10);
     * worksheet.writeNumber(2, 0, 20);
     *
     * // Only recalculate formulas when the user requests it.
     * workbook.setCalculationMode("Manual");
     *
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/workbook_set_calculation_mode.png">
     */
    setCalculationMode(mode: CalculationMode): Workbook;
    /**
     * Set the default cell format for a workbook.
     *
     * The `wasm-xlsxwriter` library uses the Excel 2007 default cell format of
     * "Calibri 11" for all worksheets. If required, it is possible to change
     * the default format, mainly the font properties, to something like the
     * more recent Excel default of "Aptos Narrow 11", the older "Arial 10", or
     * an international font such as "ＭＳ Ｐゴシック".
     *
     * Changing the default format, and font, changes the default column width
     * and row height for a worksheet and as a result it changes the
     * positioning and scaling of objects such as images and charts. As such,
     * it is also necessary to set the default column pixel width and row pixel
     * height when changing the default format/font. These dimensions can be
     * obtained by clicking on the row and column gridlines in a sample
     * worksheet in Excel. See the example below for a "Aptos Narrow 11"
     * workbook where the required height and width dimensions would be 20 and
     * 64:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/workbook_aptos_narrow.png">
     *
     * These dimensions should be obtained from a Windows version of Excel
     * since the macOS versions use non-standard dimensions.
     *
     * Only fonts that have the following column pixel width are currently
     * supported: 56, 64, 72, 80, 96, 104 and 120. However, this should cover
     * the most common fonts that Excel uses. If you need to support a
     * different font/width combination please open a feature request in the
     * GitHub repository with a sample blank workbook.
     *
     * This method must be called before adding any worksheets to the workbook
     * so that the default format can be shared with new worksheets.
     *
     * This method doesn't currently adapt the {@link Worksheet#autofit} method
     * for the new format font but this will hopefully be added in a future
     * release.
     *
     * # Parameters
     *
     * - `format`: The new default {@link Format} property for the workbook.
     * - `row_height`: The default row height in pixels.
     * - `col_width`: The default column width in pixels.
     *
     * # Errors
     *
     * - `"DefaultFormatError"` - This error occurs if you try to
     *   set the default format after a worksheet has been added to the
     *   workbook, or if the pixel column width is not one of the supported
     *   values shown above.
     *
     * # Examples
     *
     * The following example demonstrates changing the default format for a
     * workbook.
     *
     * ```ts
     * // Create a new default format for the workbook.
     * const format = new Format().setFontName("Aptos Narrow").setFontSize(11);
     *
     * // Set the default format for the workbook.
     * workbook.setDefaultFormat(format, 20, 64);
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some text to demonstrate the changed default format.
     * worksheet.write(0, 0, "Hello");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/workbook_set_default_format1.png">
     *
     * Here is another example:
     *
     * ```ts
     * // Create a new default format for the workbook.
     * const format = new Format().setFontName("ＭＳ Ｐゴシック").setFontSize(11).setFontCharset(128).setAlign("VerticalCenter");
     *
     * // Set the default format for the workbook.
     * workbook.setDefaultFormat(format, 18, 72);
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some text to demonstrate the changed default format.
     * worksheet.write(0, 0, "結局きたよ");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/workbook_set_default_format2.png">
     */
    setDefaultFormat(format: Format, row_height: number, col_width: number): Workbook;
    /**
     * Set the Excel document metadata properties.
     *
     * Set various Excel document metadata properties such as Author or
     * Creation Date. It is used in conjunction with the {@link DocProperties}
     * object.
     *
     * # Parameters
     *
     * - `properties`: A reference to a {@link DocProperties} object.
     *
     * # Examples
     *
     * An example of setting workbook document properties for a file created
     * using the `wasm-xlsxwriter` library.
     *
     * ```ts
     * const properties = new DocProperties().setTitle("This is an example spreadsheet").setSubject("That demonstrates document properties").setAuthor("A. Rust User").setManager("J. Alfred Prufrock").setCompany("Rust Solutions Inc").setCategory("Sample spreadsheets").setKeywords("Sample, Example, Properties").setComment("Created with Rust and rust_xlsxwriter");
     *
     * workbook.setProperties(properties);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_doc_properties.png">
     *
     * The document properties can also be used to set a constant creation date
     * so that a file generated by a `wasm-xlsxwriter` program will have the
     * same checksum no matter when it is created.
     *
     * ```ts
     * import { DocProperties, ExcelDateTime, Workbook } from "wasm-xlsxwriter";
     *
     * const workbook = new Workbook();
     *
     * // Create a file creation date for the file.
     * const date = ExcelDateTime.fromYmd(2023, 1, 1);
     *
     * // Add it to the document metadata.
     * const properties = new DocProperties().setCreationDatetime(date);
     * workbook.setProperties(properties);
     *
     * const worksheet = workbook.addWorksheet();
     * worksheet.writeString(0, 0, "Hello");
     *
     * workbook.saveToBufferSync();
     * ```
     *
     *  See also [Checksum of a saved
     *  file](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/workbook/index.html#checksum-of-a-saved-file).
     */
    setProperties(properties: DocProperties): Workbook;
    /**
     * Set the ratio between the worksheet tabs and the horizontal scroll bar.
     *
     * The `setTabRatio()` method can be used to set the width of the
     * worksheet tab bar as a percentage of the space that it shares with the
     * horizontal scroll bar at the bottom of the Excel window. The default is
     * 60%.
     *
     * # Parameters
     *
     * - `ratio`: The tab bar ratio as a percentage in the range 0 <= ratio <=
     *   100.
     */
    setTabRatio(ratio: number): Workbook;
    /**
     * Set the workbook name used in VBA macros.
     *
     * This method can be used to set the VBA name for the workbook. This is
     * sometimes required when a VBA macro included via
     * `Workbook.addVbaProject()` makes reference to the workbook with a
     * name other than the default Excel VBA name of `ThisWorkbook`.
     *
     * See also the
     * {@link Worksheet#setVbaName} method
     * for setting a worksheet VBA name.
     *
     * The name must be a valid Excel VBA object name as defined by the
     * following rules:
     *
     * - The name must be less than 32 characters.
     * - The name can only contain word characters: letters, numbers and
     *   underscores.
     * - The name must start with a letter.
     * - The name cannot be blank.
     *
     * # Parameters
     *
     * - `name`: The vba name. It must follow the Excel rules, shown above.
     *
     * # Errors
     *
     * - `"VbaNameError"` - The name doesn't meet one of Excel's
     *   criteria, shown above.
     */
    setVbaName(name: string): Workbook;
    /**
     * Set the compression level for the xlsx zip container.
     *
     * Set the deflate compression level used for the XML files in the xlsx zip
     * container. Lower levels are faster and higher levels produce smaller
     * files.
     *
     * See the [Zip compression level] section of the performance documentation
     * for a comparison of the file size and save time at each level.
     *
     * [Zip compression level]: https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/performance/index.html#zip-compression-level
     *
     * # Parameters
     *
     * - `level`: The compression level in the range 1 to 9. The default is 6.
     *   Values outside the range are ignored with a warning.
     *
     * # Examples
     *
     * The following example demonstrates setting the zip compression level of
     * a workbook to a different level than the default, to make saving faster
     * in exchange for a slightly larger file.
     *
     * ```ts
     * const workbook = new Workbook();
     *
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some data to the worksheet.
     * for (let row = 0; row < 1000; row++) {
     *   worksheet.writeNumber(row, 0, row);
     *   worksheet.writeString(row, 1, "Hello");
     * }
     *
     * // Use a faster compression level than the default level 6.
     * workbook.setZipCompressionLevel(3);
     * ```
     */
    setZipCompressionLevel(level: number): Workbook;
    /**
     * Change the default workbook theme to the Excel 2023 Office/Aptos theme.
     *
     * Excel uses themes to define default fonts and colors for a workbook. The
     * default theme in Excel from 2007 to 2022 was the "Office" theme with the
     * Calibri 11 font and an associated color palette. In Excel 2023 and later
     * the "Office" theme uses the Aptos 11 font and a different color palette.
     * The older "Office" theme is now referred to as the "Office 2013-2022"
     * theme.
     *
     * The `wasm-xlsxwriter` library uses the original "Office" theme with
     * Calibri 11 as the default font but, if required,
     * `useExcel2023Theme()` can be used to change to the newer Excel 2023
     * "Office" theme with Aptos Narrow 11.
     *
     * Changing the theme and default font also changes the default row height
     * and column width which in turn affects the positioning of objects such
     * as images and charts. These changes are handled automatically.
     *
     * This method must be called before adding any worksheets to the workbook
     * so that the default format can be shared with new worksheets.
     *
     * # Errors
     *
     * - `"DefaultFormatError"` - This error occurs if you try to
     *   change the default theme, and by extension the default format, after a
     *   worksheet has been added to the workbook.
     *
     * # Examples
     *
     * The following example demonstrates changing the default theme for a
     * workbook. The example uses the Excel 2023 Office/Aptos theme.
     *
     * ```ts
     * // Use the Excel 2023 Office/Aptos theme in the workbook.
     * workbook.useExcel2023Theme();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some text to demonstrate the changed theme.
     * worksheet.write(0, 0, "Hello");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/workbook_use_excel_2023_theme.png">
     */
    useExcel2023Theme(): Workbook;
    /**
     * Use zip large file/ZIP64 extensions.
     *
     * The `wasm-xlsxwriter` library uses the [zip.rs] crate to provide the zip
     * container for the xlsx file that it generates. The size limit for a
     * standard zip file is 4GB for the overall container or for any of the
     * uncompressed files within it.  Anything greater than that requires
     * [ZIP64] support. In practice this would apply to worksheets with
     * approximately 150 million cells, or more.
     *
     * The `useZipLargeFile()` option enables ZIP64/large file support by
     * enabling the `zip.rs` [`largeFile()`] option. Here is what the `zip.rs`
     * library says about the `largeFile()` option:
     *
     * > If `largeFile()` is set to false and the file exceeds the limit, an
     * > I/O error is thrown and the file is aborted. If set to true, readers
     * > will require ZIP64 support and if the file does not exceed the limit,
     * > 20 B are wasted. The default is false.
     *
     * You can interpret this to mean that it is safe/efficient to turn on
     * large file mode by default if you anticipate that your application may
     * generate files that exceed the 4GB limit. At least for Excel. Other
     * applications may have issues if they don't support ZIP64 extensions.
     *
     * Note, in "streaming" mode this method must be called before
     * `Workbook.saveToWriterStart()`.
     *
     * [zip.rs]: https://crates.io/crates/zip
     * [ZIP64]: https://en.wikipedia.org/wiki/ZIP_(file_format)#ZIP64
     * [`largeFile()`]:
     *     https://docs.rs/zip/latest/zip/write/struct.FileOptions.html#method.large_file
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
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
    /**
     * Get all worksheets, including chartsheets, in the order they were added.
     *
     * Changes to a worksheet are applied to the workbook, but changes to the
     * array itself are not.
     */
    worksheets(): Worksheet[];
}

/**
 * The `Worksheet` class represents an Excel worksheet. It handles operations
 * such as writing data to cells or formatting the worksheet layout.
 *
 * <img src="https://rustxlsxwriter.github.io/images/demo.png">
 *
 * # Examples
 *
 * Sample code to generate the Excel file shown above.
 *
 * ```ts
 * import { readFileSync } from "node:fs";
 * import { ExcelDateTime, Format, Formula, Image, Url, Workbook } from "wasm-xlsxwriter";
 *
 * // Create a new Excel file object.
 * const workbook = new Workbook();
 *
 * // Create some formats to use in the worksheet.
 * const boldFormat = new Format().setBold();
 * const decimalFormat = new Format().setNumFormat("0.000");
 * const dateFormat = new Format().setNumFormat("yyyy-mm-dd");
 * const mergeFormat = new Format().setBorder("Thin").setAlign("Center");
 *
 * // Add a worksheet to the workbook.
 * const worksheet = workbook.addWorksheet();
 *
 * // Set the column width for clarity.
 * worksheet.setColumnWidth(0, 22);
 *
 * // Write a string without formatting.
 * worksheet.write(0, 0, "Hello");
 *
 * // Write a string with the bold format defined above.
 * worksheet.writeWithFormat(1, 0, "World", boldFormat);
 *
 * // Write some numbers.
 * worksheet.write(2, 0, 1);
 * worksheet.write(3, 0, 2.34);
 *
 * // Write a number with formatting.
 * worksheet.writeWithFormat(4, 0, 3.00, decimalFormat);
 *
 * // Write a formula.
 * worksheet.write(5, 0, new Formula("=SIN(PI()/4)"));
 *
 * // Write a date.
 * const date = ExcelDateTime.fromYmd(2023, 1, 25);
 * worksheet.writeWithFormat(6, 0, date, dateFormat);
 *
 * // Write some links.
 * worksheet.write(7, 0, new Url("https://www.rust-lang.org"));
 * worksheet.write(8, 0, new Url("https://www.rust-lang.org").setText("Rust"));
 *
 * // Write some merged cells.
 * worksheet.mergeRange(9, 0, 9, 1, "Merged cells", mergeFormat);
 *
 * // Insert an image.
 * const image = new Image(readFileSync("examples/rust_logo.png"));
 * worksheet.insertImage(1, 2, image);
 *
 * // Save the file to disk.
 * workbook.saveToBufferSync();
 * ```
 */
export class Worksheet {
    private constructor();
    free(): void;
    [Symbol.dispose](): void;
    /**
     * Add a conditional format to highlight cells based on rules.
     *
     * Conditional formatting is a feature of Excel which allows you to apply a
     * format to a cell or a range of cells based on certain criteria. This is
     * generally used to highlight particular values in a range of data.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_cell_intro.png">
     *
     * The `ConditionalFormat` variants are used
     * to represent the types of conditional format that can be applied in
     * Excel.
     *
     * Multiple formatting rules that affect the same range or overlapping
     * ranges are applied in the order that they are added to the worksheet.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `conditional_format`: A conditional format instance that implements
     *   the {@link ConditionalFormat} trait.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     * - `"ConditionalFormatError"` - A general error that is raised
     *   when a conditional formatting parameter is incorrect or missing.
     *
     * # Examples
     *
     * Example of adding a cell type conditional formatting to a worksheet.
     * Cells with values >= 50 are in light red. Values < 50 are in light
     * green.
     *
     * ```ts
     * // Write a conditional format over a range.
     * let conditionalFormat = new ConditionalFormatCell().setRule({ GreaterThanOrEqualTo: 50 }).setFormat(format1);
     *
     * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
     *
     * // Write another conditional format over the same range.
     * conditionalFormat = new ConditionalFormatCell().setRule({ LessThan: 50 }).setFormat(format2);
     *
     * worksheet.addConditionalFormat(2, 1, 11, 10, conditionalFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/conditional_format_cell1.png">
     */
    addConditionalFormat(first_row: number, first_col: number, last_row: number, last_col: number, conditional_format: ConditionalFormat): Worksheet;
    /**
     * Add a data validation to one or more cells to restrict user input based
     * on types and rules.
     *
     * Data validation is a feature of Excel which allows you to restrict the
     * data that a user enters in a cell and to display associated help and
     * warning messages. It also allows you to restrict input to values in a
     * dropdown list.
     *
     * See {@link DataValidation} for more information and examples.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `data_validation`: A {@link DataValidation} data validation instance.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * uses an input message to explain to the user what type of input is required.
     *
     * ```ts
     * import { DataValidation, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     * const worksheet = workbook.addWorksheet();
     *
     * worksheet.write(1, 0, "Enter rating in cell D2:");
     *
     * const dataValidation = new DataValidation().allowWholeNumber({ Between: [1, 5] }).setInputTitle("Enter a star rating!").setInputMessage("Enter rating 1-5.\nWhole numbers only.").setErrorTitle("Value outside allowed range").setErrorMessage("The input value must be an integer in the range 1-5.");
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     *
     * // Save the file.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/data_validation_intro1.png">
     *
     * Example of adding a data validation to a worksheet cell. This validation
     * restricts users to a selection of values from a dropdown list.
     *
     * ```ts
     * import { DataValidation, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     * const worksheet = workbook.addWorksheet();
     *
     * worksheet.write(1, 0, "Select value in cell D2:");
     *
     * const dataValidation = new DataValidation().allowListStrings(["Pass", "Fail", "Incomplete"]);
     *
     * worksheet.addDataValidation(1, 3, 1, 3, dataValidation);
     *
     * // Save the file.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/data_validation_allow_list_strings.png">
     */
    addDataValidation(first_row: number, first_col: number, last_row: number, last_col: number, data_validation: DataValidation): Worksheet;
    /**
     * Add a pivot table to a worksheet.
     *
     * Pivot tables in Excel are a way of summarizing, grouping and analyzing a
     * range of source data. The unique values of the source data fields can be
     * arranged as row and column labels, and the numeric fields are
     * summarized, for example as a sum or an average, for each label. Pivot
     * tables can also have filter fields, different layouts and formatting
     * styles.
     *
     * In `wasm-xlsxwriter` a pivot table is configured via a `PivotTable`
     * object. See the {@link PivotTable} docs for more details.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number of the top left cell of the pivot
     *   table.
     * - `col`: The zero indexed column number of the top left cell of the
     *   pivot table.
     * - `pivot_table`: A {@link PivotTable} class reference.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits. This also applies to the data source range.
     * - `"RowColumnOrderError"` - The first row or column of the
     *   data source range is greater than the last row or column.
     * - `"PivotTableError"` - A pivot table error such as:
     *   - The data source isn't set, isn't a valid range, or doesn't have a
     *     header row and at least one data row.
     *   - A field is used more than once in the row, column and filter fields,
     *     or a value field name is duplicated.
     *   - The pivot table overlaps a worksheet table, a merged range, another
     *     pivot table or its own source data.
     *   - The pivot table is added to a chartsheet.
     *
     * The field names and the header row of the source data are checked when
     * the workbook is saved.
     *
     * # Examples
     *
     * Example of creating a pivot table with some of the available features.
     *
     * ```ts
     * import { PivotTable, PivotTableValueField, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Add a worksheet for the source data.
     * let worksheet = workbook.addWorksheet().setName("Data");
     *
     * // Some sample data to summarize.
     * const data: [string, string, number, string][] = [["East", "Apple", 9000, "July"], ["West", "Pear", 5000, "July"], ["North", "Apple", 3000, "August"], ["East", "Grape", 8000, "August"], ["West", "Apple", 6000, "September"], ["North", "Pear", 4000, "September"], ["East", "Pear", 7000, "October"], ["South", "Grape", 2000, "October"]];
     *
     * // Write the header row and the data.
     * worksheet.writeRow(0, 0, ["Region", "Item", "Volume", "Month"]);
     * for (const [row, [region, item, volume, month]] of data.entries()) {
     *   const row_1 = row + 1;
     *   worksheet.write(row_1, 0, region);
     *   worksheet.write(row_1, 1, item);
     *   worksheet.write(row_1, 2, volume);
     *   worksheet.write(row_1, 3, month);
     * }
     *
     * // Create a pivot table that summarizes the "Volume" by "Region" and "Item",
     * // with a filter on "Month".
     * const pivotTable = new PivotTable().setDataSource("Data!A1:D9").addRowField("Region").addColumnField("Item").addFilterField("Month").addValueField(new PivotTableValueField("Volume").setFunction("Sum").setCustomName("Total Volume").setNumFormat("#,##0")).setStyle("Medium4").setLayout("Tabular");
     *
     * // Add a worksheet for the pivot table and add the pivot table to it.
     * worksheet = workbook.addWorksheet().setName("Pivot");
     * worksheet.addPivotTable(2, 0, pivotTable);
     *
     * // Save the file to disk.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/pivot_table_demo.png">
     */
    addPivotTable(row: number, col: number, pivot_table: PivotTable): Worksheet;
    /**
     * Add a sparkline group to a worksheet range.
     *
     * Sparklines are a feature of Excel 2010+ which allows you to add small
     * charts to worksheet cells. These are useful for showing data trends in a
     * compact visual format.
     *
     * In Excel sparklines can be added as a single entity in a cell that
     * refers to a 1D data range or as a "group" sparkline that is applied
     * across a 1D range and refers to data in a 2D range. A grouped sparkline
     * uses one sparkline for the specified range and any changes to it are
     * applied to the entire sparkline group.
     *
     * The {@link Worksheet#addSparkline} method shown above allows you to add
     * a sparkline to a single cell that displays data from a 1D range of cells
     * whereas `addSparklineGroup()` applies the group sparkline to a range.
     *
     * The sparkline can be configured with all the parameters supported by
     * Excel. See {@link Sparkline} for details.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `sparkline`: The {@link Sparkline} to insert into the cell.
     *
     * # Errors
     *
     * # Errors
     *
     * - `"SparklineError"` - An error that is raised when there is
     *   an parameter error with the sparkline.
     * - `"ChartError"` - An error that is raised when there is an
     *   parameter error with the data range for the sparkline.
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"SheetnameCannotBeBlank"` - Worksheet name in chart range
     *   cannot be blank.
     * - `"SheetnameLengthExceeded"` - Worksheet name in chart range
     *   exceeds Excel's limit of 31 characters.
     * - `"SheetnameContainsInvalidCharacter"` - Worksheet name in
     *   chart range cannot contain invalid characters: `[ ] : * ? / \`
     * - `"SheetnameStartsOrEndsWithApostrophe"` - Worksheet name in
     *   chart range cannot start or end with an apostrophe.
     *
     * # Examples
     *
     * The following example demonstrates adding a sparkline group to a
     * worksheet.
     *
     * ```ts
     * // Add some sample data to plot.
     * const data = [[-2, 2, 3, -1, 0], [30, 20, 33, 20, 15], [1, -1, -1, 1, -1]];
     * worksheet.writeRowMatrix(0, 0, data);
     *
     * // Create a default line sparkline that plots the 2D data range.
     * const sparkline = new Sparkline().setRange(["Sheet1", 0, 0, 2, 4]);
     *
     * // Add it to the worksheet as a sparkline group.
     * worksheet.addSparklineGroup(0, 5, 2, 5, sparkline);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_add_sparkline_group.png">
     */
    addSparklineGroup(first_row: number, first_col: number, last_row: number, last_col: number, sparkline: Sparkline): Worksheet;
    /**
     * Add a sparkline to a worksheet cell.
     *
     * Sparklines are a feature of Excel 2010+ which allows you to add small
     * charts to worksheet cells. These are useful for showing data trends in a
     * compact visual format.
     *
     * The `addSparkline()` method allows you to add a sparkline to a single
     * cell that displays data from a 1D range of cells.
     *
     * The sparkline can be configured with all the parameters supported by
     * Excel. See {@link Sparkline} for details.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `sparkline`: The {@link Sparkline} to insert into the cell.
     *
     * # Errors
     *
     * - `"SparklineError"` - An error that is raised when there is
     *   an parameter error with the sparkline.
     * - `"ChartError"` - An error that is raised when there is an
     *   parameter error with the data range for the sparkline.
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"SheetnameCannotBeBlank"` - Worksheet name in chart range
     *   cannot be blank.
     * - `"SheetnameLengthExceeded"` - Worksheet name in chart range
     *   exceeds Excel's limit of 31 characters.
     * - `"SheetnameContainsInvalidCharacter"` - Worksheet name in
     *   chart range cannot contain invalid characters: `[ ] : * ? / \`
     * - `"SheetnameStartsOrEndsWithApostrophe"` - Worksheet name in
     *   chart range cannot start or end with an apostrophe.
     *
     * # Examples
     *
     * The following example demonstrates adding a sparkline to a worksheet.
     *
     * ```ts
     * // Add some sample data to plot.
     * worksheet.writeRow(0, 0, [-2, 2, 3, -1, 0]);
     *
     * // Create a default line sparkline that plots the 1D data range.
     * const sparkline = new Sparkline().setRange(["Sheet1", 0, 0, 0, 4]);
     *
     * // Add it to the worksheet.
     * worksheet.addSparkline(0, 5, sparkline);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_add_sparkline.png">
     */
    addSparkline(row: number, col: number, sparkline: Sparkline): Worksheet;
    /**
     * Add a table to a worksheet.
     *
     * Tables in Excel are a way of grouping a range of cells into a single
     * entity that has common formatting or that can be referenced from
     * formulas. Tables can have column headers, autofilters, total rows,
     * column formulas and different formatting styles.
     *
     * The headers and total row of a table should be configured via a
     * {@link Table} class but the table data can be added via standard
     * {@link Worksheet#write} methods.
     *
     * For more information on tables see the Microsoft documentation on
     * [Overview of Excel tables].
     *
     * [Overview of Excel tables]:
     *     https://support.microsoft.com/en-us/office/overview-of-excel-tables-7ab0bb7d-3a9e-4b56-a3c9-6c94334e492c
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     *
     * Note, you need to ensure that the `first_row` and `last_row` range
     * includes all the rows for the table including the header and the total
     * row, if present.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     * - `"TableError"` - A general error that is raised when a
     *   table parameter is incorrect or a table is configured incorrectly.
     * - `"TableRangeOverlaps"` - The table range overlaps a
     *   previous table range.
     * - `"AutofilterRangeOverlaps"` - The table autofilter range
     *   overlaps the worksheet autofilter range.
     * - `"NameError"` - The table name doesn't meet one of Excel's
     *   criteria for table names.
     *
     * # Examples
     *
     * ```ts
     * import { Table, TableColumn, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Some sample data for the table.
     * const items = ["Apples", "Pears", "Bananas", "Oranges"];
     * const data = [[10000, 5000, 8000, 6000], [2000, 3000, 4000, 5000], [6000, 6000, 6500, 6000], [500, 300, 200, 700]];
     *
     * // Write the table data.
     * worksheet.writeColumn(3, 1, items);
     * worksheet.writeRowMatrix(3, 2, data);
     *
     * // Set the column widths for clarity.
     * worksheet.setColumnRangeWidth(1, 6, 12);
     *
     * // Create a new table and configure it.
     * const columns = [new TableColumn().setHeader("Product").setTotalLabel("Totals"), new TableColumn().setHeader("Quarter 1").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 2").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 3").setTotalFunction("Sum"), new TableColumn().setHeader("Quarter 4").setTotalFunction("Sum"), new TableColumn().setHeader("Year").setTotalFunction("Sum").setFormula("SUM(Table1[@[Quarter 1]:[Quarter 4]])")];
     *
     * const table = new Table().setColumns(columns).setTotalRow(true);
     *
     * // Add the table to the worksheet.
     * worksheet.addTable(2, 1, 7, 6, table);
     *
     * // Save the file to disk.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/table_set_columns.png">
     */
    addTable(first_row: number, first_col: number, last_row: number, last_col: number, table: Table): Worksheet;
    /**
     * Set the autofilter area in the worksheet.
     *
     * The `autofilter()` method allows an autofilter to be added to a
     * worksheet. An autofilter is a way of adding drop down lists to the
     * headers of a 2D range of worksheet data. This allows users to filter the
     * data based on simple criteria so that some data is shown and some is
     * hidden.
     *
     * See the [`Worksheet::filter_column`] method for an explanation of how to
     * set a filter conditions for columns in the autofilter range.
     *
     * Note, Excel only allows one autofilter range per worksheet so calling
     * this method multiple times will overwrite the previous range.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     * - `"AutofilterRangeOverlaps"` - The autofilter range overlaps
     *   a table autofilter range.
     *
     * # Examples
     *
     * The following example demonstrates setting a simple autofilter in a
     * worksheet.
     *
     * ```ts
     * // Set the autofilter.
     * worksheet.autofilter(0, 0, 6, 1);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_autofilter.png">
     */
    autofilter(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * Autofit the worksheet column widths to the widest data in the column,
     * approximately.
     *
     * Excel autofits columns at runtime when it has access to all of the
     * required worksheet information as well as the Windows functions for
     * calculating display areas based on fonts and formatting.
     *
     * The `wasm-xlsxwriter` library doesn't have access to these Windows
     * functions so it simulates autofit by calculating string widths based on
     * font character metrics taken from Excel.
     *
     * This isn't perfect but for most cases it should be sufficient and
     * indistinguishable from the output of Excel. However there are some
     * limitations to be aware of when using this method:
     *
     * - It is based on the default Excel font type and size of Calibri 11. It
     *   will not give accurate results for other fonts or font sizes.
     * - It only takes formatting of numbers or dates into account if the
     *   `enhanced_autofit` feature is enabled, which requires the [`ssfmt`]
     *   crate. See the second example below.
     * - Autofit is a relatively expensive operation since it performs a
     *   calculation for all the populated cells in a worksheet. This can be
     *   mitigated by using the {@link Worksheet#setAutofitMaxRow} method,
     *   see below.
     *
     * For cases that don't match your desired output you can set explicit
     * column widths via {@link Worksheet#setColumnWidth} or
     * {@link Worksheet#setColumnWidthPixels}. The `autofit()` method ignores
     * columns that have already been explicitly set if the width is greater
     * than the calculated autofit width. Alternatively, setting the column
     * width explicitly after calling `autofit()` will override the autofit
     * value.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Examples
     *
     * The following example demonstrates auto-fitting the worksheet column
     * widths based on the data in the columns. See all the [Autofitting
     * Columns] example in the user guide/examples directory.
     *
     * [Autofitting Columns]:
     *     https://rustxlsxwriter.github.io/examples/autofit.html
     * [`ssfmt`]: https://crates.io/crates/ssfmt
     *
     * ```ts
     * // Add some data to the worksheet.
     * worksheet.writeString(0, 0, "Hello");
     * worksheet.writeString(0, 1, "Hello");
     * worksheet.writeString(1, 1, "Hello World");
     * worksheet.writeNumber(0, 2, 123);
     * worksheet.writeNumber(0, 3, 123456);
     *
     * // Autofit the columns.
     * worksheet.autofit();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_autofit.png">
     *
     * The following example demonstrates autofitting data with different
     * number formats. This requires the `enhanced_autofit` feature to be
     * enabled.
     *
     * ```ts
     * // Create some formats to use with the data below.
     * const format1 = new Format().setNumFormat("0");
     * const format2 = new Format().setNumFormat("000");
     * const format3 = new Format().setNumFormat("00000");
     * const format4 = new Format().setNumFormat("0000000");
     * const format5 = new Format().setNumFormat("000000000");
     *
     * // Write a number with different Excel formats.
     * worksheet.writeWithFormat(0, 0, 1, format1);
     * worksheet.writeWithFormat(0, 1, 1, format2);
     * worksheet.writeWithFormat(0, 2, 1, format3);
     * worksheet.writeWithFormat(0, 3, 1, format4);
     * worksheet.writeWithFormat(0, 4, 1, format5);
     *
     * // Autofit the data.
     * worksheet.autofit();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_autofit_with_format1.png">
     *
     * Note, if the `enhanced_autofit` feature is not enabled the output will
     * look like this:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_autofit_with_format2.png">
     */
    autofit(): Worksheet;
    /**
     * Clear the formatting from a worksheet cell.
     *
     * This method can be used to clear the formatting previously added to a
     * worksheet cell using one of the worksheet `writeWithFormat()` methods.
     *
     * This can occasionally be useful for scenarios where it is easier to add
     * formatted data in bulk but then remove the formatting from certain
     * elements.
     *
     * See also the {@link Worksheet#setCellFormat} method for a similar
     * method to change the format of a cell.
     *
     * Note, this method doesn't return a `Result` or errors. Instructions to
     * clear non-existent cells are simply ignored.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     *
     * # Examples
     *
     * The following example demonstrates clearing the formatting from some
     * previously written cells in a worksheet.
     *
     * ```ts
     * // Some array data to write.
     * const data = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     *
     * // Write the array data as a series of rows.
     * worksheet.writeRowWithFormat(0, 0, data[0], format);
     * worksheet.writeRowWithFormat(1, 0, data[1], format);
     * worksheet.writeRowWithFormat(2, 0, data[2], format);
     *
     * // Clear the format from the first and last cells in the data.
     * worksheet.clearCellFormat(0, 0);
     * worksheet.clearCellFormat(2, 4);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_clear_cell_format.png">
     */
    clearCellFormat(row: number, col: number): Worksheet;
    /**
     * Clear the data and formatting from a worksheet cell.
     *
     * This method can be used to clear data and formatting previously written
     * to a worksheet cell using one of the worksheet `write()` methods.
     *
     * This can occasionally be useful for scenarios where it is easier to add
     * data in bulk but then remove certain elements.
     *
     * This method only clears data, it doesn't clear images or conditional
     * formatting, or other non-data elements.
     *
     * Note, this method doesn't return a `Result` or errors. Instructions to
     * clear non-existent cells are simply ignored.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     *
     * # Examples
     *
     * The following example demonstrates clearing some previously written cell
     * data and formatting from a worksheet.
     *
     * ```ts
     * // Some array data to write.
     * const data = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     *
     * // Write the array data as a series of rows.
     * worksheet.writeRowWithFormat(0, 0, data[0], format);
     * worksheet.writeRowWithFormat(1, 0, data[1], format);
     * worksheet.writeRowWithFormat(2, 0, data[2], format);
     *
     * // Clear the first and last cell in the written data.
     * worksheet.clearCell(0, 0);
     * worksheet.clearCell(2, 4);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_clear_cell.png">
     */
    clearCell(row: number, col: number): Worksheet;
    /**
     * Embed an image to a worksheet and fit it to a formatted cell.
     *
     * This method can be used to embed a image into a worksheet cell and have
     * the image automatically scale to the width and height of the cell. This
     * is similar to the {@link Worksheet#embedImage} above but it allows you
     * to add an additional cell format using {@link Format}. This is occasionally
     * useful if you want to center the image, set a cell border around it, or
     * add a cell background color. See the {@link Worksheet#embedImage}
     * example above.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `image`: The {@link Image} to insert into the cell.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"ParameterError"` - Embedded images can only be added to
     *   the current row in "constant memory" mode. They cannot be added to a
     *   previously written row.
     */
    embedImageWithFormat(row: number, col: number, image: Image, format: Format): Worksheet;
    /**
     * Embed an image to a worksheet and fit it to a cell.
     *
     * This method can be used to embed a image into a worksheet cell and have
     * the image automatically scale to the width and height of the cell. The
     * X/Y scaling of the image is preserved but the size of the image is
     * adjusted to fit the largest possible width or height depending on the
     * cell dimensions.
     *
     * This is the equivalent of Excel's menu option to insert an image using
     * the option to "Place in Cell" which is only available in Excel 365
     * versions from 2023 onwards. For older versions of Excel a `#VALUE!`
     * error is displayed.
     *
     * The image should be encapsulated in an {@link Image} object. See
     * {@link Worksheet#insertImage} above for details on the supported image
     * types.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `image`: The {@link Image} to insert into the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"ParameterError"` - Embedded images can only be added to
     *   the current row in "constant memory" mode. They cannot be added to a
     *   previously written row.
     *
     * # Examples
     *
     * An example of embedding images into a worksheet cells using
     * `wasm-xlsxwriter`. This image scales to size of the cell and moves with
     * it.
     *
     * This is the equivalent of Excel's menu option to insert an image using
     * the option to "Place in Cell".
     *
     * ```ts
     * import { readFileSync } from "node:fs";
     * import { Format, Image, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Create some formats to use in the example.
     * const verticalCenter = new Format().setAlign("VerticalCenter");
     * const center = new Format().setAlign("Center");
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Create a new image object.
     * const image = new Image(readFileSync("examples/rust_logo.png"));
     *
     * // Widen the first column to make the captions clearer.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Change cell widths/heights to demonstrate the image differences.
     * worksheet.setColumnWidth(1, 14);
     * worksheet.setRowHeight(1, 60);
     * worksheet.setRowHeight(3, 60);
     * worksheet.setRowHeight(5, 90);
     *
     * // Embed an image in a cell. The height and width scale automatically.
     * worksheet.writeWithFormat(1, 0, "Embed image in cell:", verticalCenter);
     * worksheet.embedImage(1, 1, image);
     *
     * // Embed and center an image in a cell.
     * worksheet.writeWithFormat(3, 0, "Embed and center image:", verticalCenter);
     * worksheet.embedImageWithFormat(3, 1, image, center);
     *
     * // Embed an image in a larger cell.
     * worksheet.writeWithFormat(5, 0, "Embed image in larger cell:", verticalCenter);
     * worksheet.embedImage(5, 1, image);
     *
     * // Save the file to disk.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_embedded_images.png">
     */
    embedImage(row: number, col: number, image: Image): Worksheet;
    /**
     * Turn off the option to automatically hide rows that don't match filters.
     *
     * Rows that don't match autofilter conditions are hidden by Excel at
     * runtime. This feature isn't an automatic part of the file format and in
     * practice it is necessary for the user to hide rows that don't match the
     * applied filters. The `wasm-xlsxwriter` library tries to do this
     * automatically and in most cases will get it right, however, there may be
     * cases where you need to manually hide some of the rows and may want to
     * turn off the automatic handling using `filterAutomaticOff()`.
     *
     * See [Auto-hiding filtered rows] in the User Guide.
     *
     * [Auto-hiding filtered rows]:
     *     https://rustxlsxwriter.github.io/formulas/autofilters.html#auto-hiding-filtered-rows
     */
    filterAutomaticOff(): Worksheet;
    /**
     * Set the filter condition for a column in an autofilter range.
     *
     * The {@link Worksheet#autofilter} method sets the cell range for an
     * autofilter but in order to filter rows within the filter area you must
     * also add a filter condition.
     *
     * Excel supports two main types of filter. The first, and most common, is
     * a list filter where the user selects the items to filter from a list of
     * all the values in the the column range:
     *
     * <img src="https://rustxlsxwriter.github.io/images/autofilter_list.png">
     *
     * The other main type of filter is a custom filter where the user can
     * specify 1 or 2 conditions like ">= 4000" and "<= 6000":
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/autofilter_custom.png">
     *
     * In Excel these are mutually exclusive and you will need to choose one or
     * the other via the {@link FilterCondition} class parameter.
     *
     * For more details on setting filter conditions see {@link FilterCondition}
     * and the [Working with Autofilters] section of the Users Guide.
     *
     * [Working with Autofilters]:
     *     https://rustxlsxwriter.github.io/formulas/autofilters.html
     *
     * Note, there are some limitations on autofilter conditions. The main one
     * is that the hiding of rows that don't match a filter is not an automatic
     * part of the file format. Instead it is necessary to hide rows that don't
     * match the filters. The `wasm-xlsxwriter` library does this automatically
     * and in most cases will get it right, however, there may be cases where
     * you need to manually hide some of the rows. See [Auto-hiding filtered
     * rows].
     *
     * [Auto-hiding filtered rows]:
     *     https://rustxlsxwriter.github.io/formulas/autofilters.html#auto-hiding-filtered-rows
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `col`: The zero indexed column number.
     * - `filter_condition`: The column filter condition defined by the
     *   {@link FilterCondition} class.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     * - `"ParameterError"` - Parameter error for the following
     *   issues:
     *   - The {@link Worksheet#autofilter} range hasn't been set.
     *   - The column is outside the {@link Worksheet#autofilter} range.
     *   - The {@link FilterCondition} doesn't have a condition set.
     *
     * # Examples
     *
     * The following example demonstrates setting an autofilter with a list
     * filter condition.
     *
     * ```ts
     * // Set a filter condition to only show cells matching "East" in the first
     * // column.
     * const filterCondition = new FilterCondition().addListFilter("East");
     * worksheet.filterColumn(0, filterCondition);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_filter_column1.png">
     */
    filterColumn(col: number, filter_condition: FilterCondition): Worksheet;
    /**
     * Group a range of columns into a collapsed worksheet outline group.
     *
     * In Excel an outline is a group of rows or columns that can be collapsed
     * or expanded to simplify hierarchical data. It is most often used with
     * the `SUBTOTAL()` function. See the examples below and the the
     * documentation on [Grouping and outlining
     * data](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#grouping-and-outlining-data).
     *
     * See {@link Worksheet#groupRows} above for an explanation on how to
     * create sub-groupings.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_col`: The first column of the range. Zero indexed.
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First column greater than the
     *   last column. Note, to reverse the group direction see the
     *   {@link Worksheet#groupSymbolsToLeft} method.
     * - `"MaxGroupLevelExceeded"` - Group depth level exceeds
     *   Excel's limit of 7 levels.
     *
     * # Examples
     *
     * An example of how to group worksheet columns into outlines with
     * collapsed/hidden rows.
     *
     * ```ts
     * const data = [50, 20, 15, 25, 65, 80];
     * const headings = ["Month", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Total"];
     *
     * worksheet.writeRowWithFormat(0, 0, headings, bold);
     * worksheet.writeRow(1, 1, data);
     * worksheet.writeFormulaWithFormat(1, 7, "=SUBTOTAL(9,B2:G2)", bold);
     * // Add collapse grouping over the sub-total range.
     * worksheet.groupColumnsCollapsed(1, 6);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_columns_collapsed1.png">
     *
     * For comparison here is the expanded output:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_columns1.png">
     *
     * An example of how to group worksheet columns into outlines with
     * collapsed/hidden rows. This example shows hows to add secondary groups
     * within a primary grouping. Excel requires at least one column between
     * each outline grouping at the same level.
     *
     * ```ts
     * // Add grouping for the over the sub-total range.
     * worksheet.groupColumns(1, 8);
     *
     * // Add secondary collapsed groups within the first range.
     * worksheet.groupColumnsCollapsed(1, 3);
     * worksheet.groupColumnsCollapsed(5, 7);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_columns_collapsed2.png">
     *
     * For comparison here is the expanded output:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_columns2.png">
     */
    groupColumnsCollapsed(first_col: number, last_col: number): Worksheet;
    /**
     * Group a range of columns into a worksheet outline group.
     *
     * In Excel an outline is a group of rows or columns that can be collapsed
     * or expanded to simplify hierarchical data. It is most often used with
     * the `SUBTOTAL()` function. See the examples below and the the
     * documentation on [Grouping and outlining
     * data](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#grouping-and-outlining-data).
     *
     * See {@link Worksheet#groupRows} above for an explanation on how to create
     * sub-groupings.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_col`: The first column of the range. Zero indexed.
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First column greater than the last
     *   column. Note, to reverse the group direction see the
     *   {@link Worksheet#groupSymbolsToLeft} method.
     * - `"MaxGroupLevelExceeded"` - Group depth level exceeds
     *   Excel's limit of 8 levels.
     *
     * # Examples
     *
     * An example of how to group worksheet columns into outlines.
     *
     * ```ts
     * const data = [50, 20, 15, 25, 65, 80];
     * const headings = ["Month", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Total"];
     *
     * worksheet.writeRowWithFormat(0, 0, headings, bold);
     * worksheet.writeRow(1, 1, data);
     * worksheet.writeFormulaWithFormat(1, 7, "=SUBTOTAL(9,B2:G2)", bold);
     *
     * // Add grouping for the over the sub-total range.
     * worksheet.groupColumns(1, 6);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_group_columns1.png">
     *
     * An example of how to group worksheet columns into outlines. This example
     * shows hows to add secondary groups within a primary grouping. Excel requires
     * at least one column between each outline grouping at the same level.
     *
     * ```ts
     * // Add grouping for the over the sub-total range.
     * worksheet.groupColumns(1, 8);
     *
     * // Add secondary groups within the first range.
     * worksheet.groupColumns(1, 3);
     * worksheet.groupColumns(5, 7);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_group_columns2.png">
     */
    groupColumns(first_col: number, last_col: number): Worksheet;
    /**
     * Group a range of rows into a collapsed worksheet outline group.
     *
     * In Excel an outline is a group of rows or columns that can be collapsed
     * or expanded to simplify hierarchical data. It is most often used with
     * the `SUBTOTAL()` function. See the examples below and the the
     * documentation on [Grouping and outlining
     * data](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#grouping-and-outlining-data).
     *
     * See {@link Worksheet#groupRows} above for an explanation on how to create
     * sub-groupings.
     *
     * Note, in "constant memory" mode this method must be called before the
     * first row of the group is written.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. Zero indexed.
     * - `last_row`: The last row of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row. Note, to reverse the group direction see the
     *   {@link Worksheet#groupSymbolsAbove} method.
     * - `"MaxGroupLevelExceeded"` - Group depth level exceeds
     *   Excel's limit of 8 levels.
     *
     * # Examples
     *
     * An example of how to group worksheet rows into outlines with
     * collapsed/hidden rows.
     *
     * ```ts
     * worksheet.writeWithFormat(0, 0, "Region", bold);
     * worksheet.write(1, 0, "North 1");
     * worksheet.write(2, 0, "North 2");
     * worksheet.write(3, 0, "North 3");
     * worksheet.write(4, 0, "North 4");
     * worksheet.writeWithFormat(5, 0, "North Total", bold);
     *
     * worksheet.writeWithFormat(0, 1, "Sales", bold);
     * worksheet.write(1, 1, 1000);
     * worksheet.write(2, 1, 1200);
     * worksheet.write(3, 1, 900);
     * worksheet.write(4, 1, 1200);
     * worksheet.writeFormulaWithFormat(5, 1, "=SUBTOTAL(9,B2:B5)", bold);
     * // Add collapse grouping over the sub-total range.
     * worksheet.groupRowsCollapsed(1, 4);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows_collapsed1.png">
     *
     * For comparison here is the expanded output:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows1.png">
     *
     * An example of how to group worksheet rows into outlines with
     * collapsed/hidden rows. This example shows hows to add secondary groups
     * within a primary grouping. Excel requires at least one row between each
     * outline grouping at the same level.
     *
     * ```ts
     * // Add grouping over the sub-total range.
     * worksheet.groupRows(1, 10);
     *
     * // Add secondary collapsed groups within the first range.
     * worksheet.groupRowsCollapsed(1, 4);
     * worksheet.groupRowsCollapsed(6, 9);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows_collapsed2.png">
     *
     * For comparison here is the expanded output:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows2.png">
     */
    groupRowsCollapsed(first_row: number, last_row: number): Worksheet;
    /**
     * Group a range of rows into a worksheet outline group.
     *
     * In Excel an outline is a group of rows or columns that can be collapsed
     * or expanded to simplify hierarchical data. It is most often used with
     * the `SUBTOTAL()` function. See the examples below and the the
     * documentation on [Grouping and outlining
     * data](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#grouping-and-outlining-data).
     *
     * A grouping is created as follows:
     *
     * ```ts
     * worksheet.groupRows(1, 10);
     * ```
     *
     * Which creates a grouping at level 1:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows_intro1.png">
     *
     * Hierarchical sub-groups are created by repeating the method calls for a
     * sub-range of an upper level group:
     *
     * ```ts
     * // Add Level 1 grouping over the sub-total range.
     * worksheet.groupRows(1, 10);
     *
     * // Add secondary groups within the first range.
     * worksheet.groupRows(1, 4);
     * worksheet.groupRows(6, 9);
     * ```
     *
     * This creates the following grouping and sub-grouping at levels 1 and 2:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows_intro2.png">
     *
     * It should be noted that Excel requires outline groups at the same level
     * to be separated by at least one row (or column) or else it will merge
     * them into a single group. This is generally to allow a subtotal
     * row/column.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. Zero indexed.
     * - `last_row`: The last row of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row. Note, to reverse the group direction see the
     *   {@link Worksheet#groupSymbolsAbove} method.
     * - `"MaxGroupLevelExceeded"` - Group depth level exceeds
     *   Excel's limit of 8 levels.
     *
     * # Examples
     *
     * An example of how to group worksheet rows into outlines.
     *
     * ```ts
     * worksheet.writeWithFormat(0, 0, "Region", bold);
     * worksheet.write(1, 0, "North 1");
     * worksheet.write(2, 0, "North 2");
     * worksheet.write(3, 0, "North 3");
     * worksheet.write(4, 0, "North 4");
     * worksheet.writeWithFormat(5, 0, "North Total", bold);
     *
     * worksheet.writeWithFormat(0, 1, "Sales", bold);
     * worksheet.write(1, 1, 1000);
     * worksheet.write(2, 1, 1200);
     * worksheet.write(3, 1, 900);
     * worksheet.write(4, 1, 1200);
     * worksheet.writeFormulaWithFormat(5, 1, "=SUBTOTAL(9,B2:B5)", bold);
     * // Add grouping over the sub-total range.
     * worksheet.groupRows(1, 4);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows1.png">
     *
     * An example of how to group worksheet rows into outlines. This example
     * shows hows to add secondary groups within a primary grouping. Excel
     * requires at least one row between each outline grouping at the same
     * level.
     *
     * ```ts
     * // Add grouping over the sub-total range.
     * worksheet.groupRows(1, 10);
     *
     * // Add secondary groups within the first range.
     * worksheet.groupRows(1, 4);
     * worksheet.groupRows(6, 9);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_rows2.png">
     */
    groupRows(first_row: number, last_row: number): Worksheet;
    /**
     * Place the row outline group expand/collapse symbols above the range.
     *
     * This method toggles the Excel worksheet option to place the outline
     * group expand/collapse symbols `[+]` and `[-]` above the group ranges
     * instead of below for row ranges.
     *
     * In Excel this is a worksheet wide option and will apply to all row
     * outlines in the worksheet.
     *
     * Note, in "constant memory" mode this method must be called before
     * {@link Worksheet#groupRowsCollapsed}.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * An example of how to group worksheet rows into outlines. This example
     * puts the expand/collapse symbol above the range for all row groups in
     * the worksheet.
     *
     * ```ts
     * // Add grouping over the sub-total range.
     * worksheet.groupRows(1, 4);
     *
     * // Display the expand/collapse symbol above the range.
     * worksheet.groupSymbolsAbove(true);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_group_symbols_above.png">
     */
    groupSymbolsAbove(enable: boolean): Worksheet;
    /**
     * Place the column outline group expand/collapse symbols to the left of
     * the range.
     *
     * This method toggles the Excel worksheet option to place the outline
     * group expand/collapse symbols `[+]` and `[-]` to the left of the group
     * ranges instead of to the right, for column ranges.
     *
     * In Excel this is a worksheet wide option and will apply to all column
     * outlines in the worksheet.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * An example of how to group worksheet columns into outlines. This example
     * puts the expand/collapse symbol to the left of the range for all row groups
     * in the worksheet.
     *
     * ```ts
     * // Add groupings for the over the sub-total ranges.
     * worksheet.groupColumns(1, 3);
     * worksheet.groupColumns(5, 7);
     *
     * // Display the expand/collapse symbol to the left of the range.
     * worksheet.groupSymbolsToLeft(true);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_group_symbols_to_left.png">
     */
    groupSymbolsToLeft(enable: boolean): Worksheet;
    /**
     * Hide all unused rows in a worksheet, efficiently.
     *
     * This method can be used to efficiently hide unused rows in a worksheet.
     * It is efficient because it uses an Excel optimization to hide the rows
     * with a single XML element. By contrast, using
     * {@link Worksheet#setRowHidden} for the majority of rows in a worksheet
     * would require a million XML elements and would result in a very large
     * file.
     *
     * "Unused" in this context means that the row doesn't contain data,
     * formatting, or any changes such as the row height.
     *
     * To hide individual rows use the {@link Worksheet#setRowHidden} method.
     *
     * Note, there is no equivalent method for columns because the file format
     * already optimizes the storage of a large number of contiguous columns.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates efficiently hiding the unused rows in
     * a worksheet.
     *
     * ```ts
     * // Write some data.
     * worksheet.write(0, 0, "First row");
     * worksheet.write(6, 0, "Last row");
     *
     * // Set the row height for the blank rows so that they are "used".
     * for (let row = 1; row < 6; row++) {
     *   worksheet.setRowHeight(row, 15);
     * }
     *
     * // Hide all the unused rows.
     * worksheet.hideUnusedRows(true);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_hide_unused_rows.png">
     */
    hideUnusedRows(enable: boolean): Worksheet;
    /**
     * Ignore an Excel error or warning in a range of worksheet cells.
     *
     * See {@link Worksheet#ignoreError} above for a detailed explanation of
     * Excel worksheet errors.
     *
     * The {@link Worksheet#ignoreErrorRange} method can be used to ignore an
     * error in a range, a row, a column, or the entire worksheet and it can be
     * called repeatedly to ignore errors in different cells ranges. It should
     * be noted however that **Excel only allows one ignored error per cell**.
     * The `wasm-xlsxwriter` library verifies that multiple rules aren't added
     * to the same cell or cell range and will raise an error if this occurs.
     * However it doesn't currently verify whether cells within ranges overlap.
     * It is up to the user to ensure that this doesn't happen when using
     * ranges.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `error_type`: An {@link IgnoreError} enum value.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row or column is larger
     *   than the last row or column.
     * - `"ParameterError"` - Parameter error if more than one rule
     *   is added to the same range.
     */
    ignoreErrorRange(first_row: number, first_col: number, last_row: number, last_col: number, error_type: IgnoreError): Worksheet;
    /**
     * Ignore an Excel error or warning in a worksheet cell.
     *
     * Excel flags a number of data errors and inconsistencies with a a small
     * green triangle in the top left hand corner of the cell. For example the
     * following causes a warning of "Number Stored as Text":
     *
     * ```ts
     * // Write a string that looks like a number.
     * worksheet.writeString(1, 2, "123");
     * ```
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_ignore_error1.png">
     *
     * These warnings can be useful indicators that there is an issue in the
     * spreadsheet but sometimes it is preferable to turn them off. At the file
     * level these errors can be ignored for a cell or cell range using
     * {@link Worksheet#ignoreError} and {@link Worksheet#ignoreErrorRange} (see
     * below).
     *
     * The errors and warnings that can be turned off at the file level are
     * represented by the {@link IgnoreError} enum values. These equate, with some
     * minor exceptions, to the error categories shown in the Excel Error
     * Checking dialog:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/ignore_errors_dialog.png">
     *
     * (Note: some of the items shown in the above dialog such as "Misleading
     * Number Formats" aren't saved in the output file by Excel and can't be
     * turned off permanently.)
     *
     * <br>
     *
     * The {@link Worksheet#ignoreError} method can be called repeatedly to
     * ignore errors in different cells but **Excel only allows one ignored
     * error per cell**.
     *
     * An error can be turned off for a range of cells using the
     * {@link Worksheet#ignoreErrorRange} method (see below).
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `error_type`: An {@link IgnoreError} enum value.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"ParameterError"` - Parameter error if more than one rule
     *   is added to the same cell.
     *
     * # Examples
     *
     * An example of turning off worksheet cells errors/warnings using using
     * the `wasm-xlsxwriter` library.
     *
     * ```ts
     * // Write strings that looks like numbers. This will cause an Excel warning.
     * worksheet.writeString(1, 2, "123");
     * worksheet.writeString(2, 2, "123");
     *
     * // Write a divide by zero formula. This will also cause an Excel warning.
     * worksheet.writeFormula(4, 2, "=1/0");
     * worksheet.writeFormula(5, 2, "=1/0");
     *
     * // Turn off some of the warnings:
     * worksheet.ignoreError(2, 2, "NumberStoredAsText");
     * worksheet.ignoreError(5, 2, "FormulaError");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_ignore_errors.png">
     */
    ignoreError(row: number, col: number, error_type: IgnoreError): Worksheet;
    /**
     * Insert a background image into a worksheet.
     *
     * A background image can be added to a worksheet to add a watermark or
     * display a company logo. Excel repeats the image for the entirety of the
     * worksheet.
     *
     * The image should be encapsulated in an {@link Image} object. See
     * {@link Worksheet#insertImage} above for details on the supported image
     * types.
     *
     * As an alternative to background images, it should be noted that the
     * Microsoft Excel documentation recommends setting a watermark via an
     * image in the worksheet header. An example of that technique is shown in
     * the {@link Worksheet#setHeaderImage} examples.
     *
     * # Parameters
     *
     * - `image`: The {@link Image} to use as the worksheet background.
     *
     * # Examples
     *
     * An example of inserting a background image into a worksheet.
     *
     * ```ts
     * // Create a new image object.
     * const image = new Image(readFileSync("examples/watermark.png"));
     *
     * // Insert the background image.
     * worksheet.insertBackgroundImage(image);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_background_image.png">
     */
    insertBackgroundImage(image: Image): Worksheet;
    /**
     * Add a Excel Form Control button object to a  at an offset.
     *
     * Add a {@link Button} to a worksheet  at a pixel offset within a cell
     * location. See {@link Worksheet#insertButton} above
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `button`: The {@link Button} to insert into the cell.
     * - `x_offset`: The horizontal offset within the cell in pixels.
     * - `y_offset`: The vertical offset within the cell in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     */
    insertButtonWithOffset(row: number, col: number, button: Button, x_offset: number, y_offset: number): Worksheet;
    /**
     * Add a Excel Form Control button object to a worksheet.
     *
     * Add a {@link Button} to a worksheet at a cell location. The worksheet button
     * object is mainly provided as a way of triggering a VBA macro, see
     * [Working with VBA macros](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/macros/index.html) for more details.
     *
     * Note, Button is the only VBA Control supported by `wasm-xlsxwriter`. It
     * is unlikely that any other Excel form elements will be added in the
     * future due to the implementation effort required.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `button`: The {@link Button} to insert into the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * An example of adding macros to an `wasm-xlsxwriter` file using a VBA
     * macros file extracted from an existing Excel xlsm file.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Worksheet.html#method.insert_button).
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/app_macros.png">
     */
    insertButton(row: number, col: number, button: Button): Worksheet;
    /**
     * Add a chart to a worksheet at an offset.
     *
     * Add a {@link Chart} to a worksheet  at a pixel offset within a cell
     * location.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `chart`: The {@link Chart} to insert into the cell.
     * - `x_offset`: The horizontal offset within the cell in pixels.
     * - `y_offset`: The vertical offset within the cell in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"ChartError"` - A general error that is raised when a
     *   chart parameter is incorrect or a chart is configured incorrectly.
     *
     * # Examples
     *
     * Example of adding a chart to a worksheet with a pixel offset within the
     * cell.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChartWithOffset(0, 2, chart, 10, 5);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_insert_chart_with_offset.png">
     */
    insertChartWithOffset(row: number, col: number, chart: Chart, x_offset: number, y_offset: number): Worksheet;
    /**
     * Add a chart to a worksheet.
     *
     * Add a {@link Chart} to a worksheet at a cell location.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `chart`: The {@link Chart} to insert into the cell.
     *
     * When used with a Chartsheet the row/column
     * arguments are ignored but it is best to use `(0, 0)` for clarity.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"ChartError"` - A general error that is raised when a
     *   chart parameter is incorrect or a chart is configured incorrectly.
     *
     * # Examples
     *
     * Insert a chart object into a worksheet.
     *
     * ```ts
     * const chart = new Chart("Column");
     *
     * // Add a data series using Excel formula syntax to describe the range.
     * chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
     *
     * // Add the chart to the worksheet.
     * worksheet.insertChart(0, 2, chart);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/chart_simple.png">
     */
    insertChart(row: number, col: number, chart: Chart): Worksheet;
    /**
     * Insert a boolean checkbox in a worksheet cell with a cell format.
     *
     * This method allow you to insert a boolean checkbox in a worksheet cell
     * with a background color or other cell format property.
     *
     * See the {@link Worksheet#insertCheckbox} method above for more details.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `boolean`: The boolean value to display as a checkbox.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * # Examples
     *
     * This example demonstrates adding adding a checkbox boolean value to a
     * worksheet along with a cell format.
     *
     * ```ts
     * // Create some cell formats with different colors.
     * const format1 = new Format().setBackgroundColor("FFC7CE");
     * const format2 = new Format().setBackgroundColor("C6EFCE");
     *
     * // Insert some boolean checkboxes to the worksheet.
     * worksheet.insertCheckboxWithFormat(2, 2, false, format1);
     * worksheet.insertCheckboxWithFormat(3, 2, true, format2);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_insert_checkbox_with_format.png">
     */
    insertCheckboxWithFormat(row: number, col: number, boolean: boolean, format: Format): Worksheet;
    /**
     * Insert a boolean checkbox in a worksheet cell.
     *
     * Checkboxes are a [new feature] added to Excel in 2024. They are a way of
     * displaying a boolean value as a checkbox in a cell. The underlying value
     * is still an Excel `TRUE/FALSE` boolean value and can be used in formulas
     * and in references.
     *
     * <img src="https://rustxlsxwriter.github.io/images/checkbox.png">
     *
     * [new feature]:
     *     https://techcommunity.microsoft.com/blog/excelblog/introducing-checkboxes-in-excel/4173561
     *
     * The `insertCheckbox()` method can be used to replicate this behavior,
     * see the examples below.
     *
     * The checkbox feature is only available in Excel versions from 2024 and
     * later. In older versions the value will be displayed as a standard Excel
     * `TRUE` or `FALSE` boolean. In fact Excel actually stores a checkbox as a
     * normal boolean but with a special format. If required you can make use
     * of this property to create a checkbox with
     * {@link Worksheet#writeBooleanWithFormat} and a cell format that has
     * the {@link Format#setCheckbox} property set, see the second example
     * below.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `boolean`: The boolean value to display as a checkbox.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * This example demonstrates adding adding checkbox boolean values to a
     * worksheet.
     *
     * ```ts
     * import { Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Insert some boolean checkboxes to the worksheet.
     * worksheet.insertCheckbox(2, 2, false);
     * worksheet.insertCheckbox(3, 2, true);
     *
     * // Save the file to disk.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_insert_checkbox1.png">
     *
     * This example demonstrates adding adding checkboxes by making use of the
     * Excel feature that a checkbox is actually a boolean value with a special
     * format.
     *
     * ```ts
     * import { Format, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Create a checkbox format.
     * const format = new Format().setCheckbox();
     *
     * // Insert some boolean checkboxes to the worksheet.
     * worksheet.writeBooleanWithFormat(2, 2, false, format);
     * worksheet.writeBooleanWithFormat(3, 2, true, format);
     *
     * // Save the file to disk.
     * workbook.saveToBufferSync();
     * ```
     * The produces the same output as the previous example.
     */
    insertCheckbox(row: number, col: number, boolean: boolean): Worksheet;
    /**
     * Add an image to a worksheet and scale it to fit, centered in a cell.
     *
     * Add an image to a worksheet and scale it so that it fits, centered, in a
     * cell. This is similar in effect to {@link Worksheet#embedImage} with a
     * "center" cell format but in Excel's terminology it inserts the image
     * placed *over* the cell instead of *in* the cell. The only advantage of
     * this method is that the output file will work will all versions of
     * Excel. The {@link Worksheet#embedImage} method only works with versions of
     * Excel from 2023 onwards.
     *
     * This method is similar to {@link Worksheet#insertImageFitToCell}
     * above, except that it always keeps the aspect ratio of the image and
     * centers the image within the cell.
     *
     * See the example in {@link Worksheet#embedImage} above.
     *
     * **Note for macOS Excel users**: the image scale and centering may appear
     * different in Excel for macOS compared to Windows. This is an Excel
     * issue and not a `wasm-xlsxwriter` issue. See this [Microsoft support
     * article].
     *
     * [Microsoft support article]: https://learn.microsoft.com/en-us/answers/questions/4938947/size-of-images-changes-(mac-windows)?forum=msoffice-all&referrer=answers
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `image`: The {@link Image} to insert into the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     */
    insertImageFitToCellCentered(row: number, col: number, image: Image): Worksheet;
    /**
     * Add an image to a worksheet and scale it fit in a cell.
     *
     * Add an image to a worksheet and scale it so that it fits in a cell. This
     * is similar in effect to {@link Worksheet#embedImage} but in Excel's
     * terminology it inserts the image placed *over* the cell instead of *in*
     * the cell. The only advantage of this method is that the output file will
     * work will all versions of Excel. The {@link Worksheet#embedImage} method
     * only works with versions of Excel from 2023 onwards.
     *
     * This method can be useful when creating a product spreadsheet with a
     * column of images for each product. The image should be encapsulated in
     * an {@link Image} object. See {@link Worksheet#insertImage} above for details
     * on the supported image types. The scaling calculation for this method
     * takes into account the DPI of the image in the same way that Excel does.
     *
     * There are two options, which are controlled by the `keep_aspect_ratio`
     * parameter. The image can be scaled vertically and horizontally to occupy
     * the entire cell or the aspect ratio of the image can be maintained so
     * that the image is scaled to the lesser of the horizontal or vertical
     * sizes. See the example below.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `image`: The {@link Image} to insert into the cell.
     * - `keep_aspect_ratio`: Boolean value to maintain the aspect ratio of the
     *   image if `true` or scale independently in the horizontal and vertical
     *   directions if `false`.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * An example of inserting images into a worksheet using `wasm-xlsxwriter` so
     * that they are scaled to a cell. This approach can be useful if you are
     * building up a spreadsheet of products with a column of images for each
     * product.
     *
     * See also the `app_embedded_image.rs` example that shows a better approach
     * for newer versions of Excel.
     *
     * ```ts
     * // Widen the first column to make the text clearer.
     * worksheet.setColumnWidthPixels(0, 250);
     *
     * // Set larger cells to accommodate the images.
     * worksheet.setColumnWidthPixels(1, 200);
     * worksheet.setRowHeightPixels(0, 140);
     * worksheet.setRowHeightPixels(2, 140);
     * worksheet.setRowHeightPixels(4, 140);
     * worksheet.setRowHeightPixels(6, 140);
     *
     * // Create a new image object.
     * const image = new Image(readFileSync("examples/rust_logo.png"));
     *
     * // Insert the image as standard, without scaling.
     * worksheet.writeWithFormat(0, 0, "Unscaled image inserted into cell:", center);
     * worksheet.insertImage(0, 1, image);
     *
     * // Insert the image and scale it to fit the entire cell.
     * worksheet.writeWithFormat(2, 0, "Image scaled to fit cell:", center);
     * worksheet.insertImageFitToCell(2, 1, image, false);
     *
     * // Insert the image and scale it to the cell while maintaining the aspect ratio.
     * // In this case it is scaled to the smaller of the width or height scales.
     * worksheet.writeWithFormat(4, 0, "Image scaled with a fixed aspect ratio:", center);
     * worksheet.insertImageFitToCell(4, 1, image, true);
     *
     * // Insert the image and scale it to the cell while keeping it centered. This
     * // also maintains the aspect ratio.
     * worksheet.writeWithFormat(6, 0, "Image scaled and centered:", center);
     * worksheet.insertImageFitToCellCentered(6, 1, image);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_images_fit_to_cell.png">
     */
    insertImageFitToCell(row: number, col: number, image: Image, keep_aspect_ratio: boolean): Worksheet;
    /**
     * Add an image to a worksheet at an offset.
     *
     * Add an image to a worksheet at a pixel offset within a cell location.
     * The image should be encapsulated in an {@link Image} object.
     *
     * This method is similar to {@link Worksheet#insertImage} except that the
     * image can be offset from the top left of the cell.
     *
     * Note, it is possible to offset the image outside the target cell if
     * required.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `image`: The {@link Image} to insert into the cell.
     * - `x_offset`: The horizontal offset within the cell in pixels.
     * - `y_offset`: The vertical offset within the cell in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * This example shows how to add an image to a worksheet at an offset
     * within the cell.
     *
     * ```ts
     * // Create a new image object.
     * const image = new Image(readFileSync("examples/rust_logo.png"));
     *
     * // Insert the image at an offset.
     * worksheet.insertImageWithOffset(1, 2, image, 10, 5);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_insert_image_with_offset.png">
     */
    insertImageWithOffset(row: number, col: number, image: Image, x_offset: number, y_offset: number): Worksheet;
    /**
     * Add an image to a worksheet.
     *
     * Add an image to a worksheet at a cell location. The image should be
     * encapsulated in an {@link Image} object.
     *
     * The supported image formats are:
     *
     * - PNG
     * - JPG
     * - GIF: The image can be an animated gif in more recent versions of
     *   Excel.
     * - BMP: BMP images are only supported for backward compatibility. In
     *   general it is best to avoid BMP images since they are not compressed.
     *   If used, BMP images must be 24 bit, true color, bitmaps.
     *
     * EMF and WMF file formats will be supported in an upcoming version of the
     * library.
     *
     * **NOTE on SVG and WebP files**: Excel doesn't directly support SVG and
     * WebP files in the same way as other image file formats. Excel allows the
     * user to add SVG and WebP images but it converts them to PNG files and
     * displays them in that format. As such, SVG and WebP images are not
     * supported by `wasm-xlsxwriter` since a conversion to the PNG format
     * would be required, and that format is already supported.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `image`: The {@link Image} to insert into the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates creating a new Image object and
     * adding it to a worksheet.
     *
     * ```ts
     * // Create a new image object.
     * const image = new Image(readFileSync("examples/rust_logo.png"));
     *
     * // Insert the image.
     * worksheet.insertImage(1, 2, image);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/image_intro.png">
     */
    insertImage(row: number, col: number, image: Image): Worksheet;
    /**
     * Add a Note to a cell.
     *
     * A Note is a post-it style message that is revealed when the user mouses
     * over a worksheet cell. The presence of a Note is indicated by a small
     * red triangle in the upper right-hand corner of the cell.
     *
     * <img src="https://rustxlsxwriter.github.io/images/doc_note_intro.png">
     *
     * In versions of Excel prior to Office 365 Notes were referred to as
     * "Comments". The name Comment is now used for a newer style threaded
     * comment and Note is used for the older non threaded version. See the
     * Microsoft docs on [The difference between threaded comments and notes].
     *
     * [The difference between threaded comments and notes]:
     *     https://support.microsoft.com/en-us/office/the-difference-between-threaded-comments-and-notes-75a51eec-4092-42ab-abf8-7669077b7be3
     *
     * See {@link Note} for details on the properties of Notes.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `note`: The {@link Note} to insert into the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - Text exceeds Excel's limit of
     *   32,713 characters.
     *
     * # Examples
     *
     * An example of writing cell Notes to a worksheet using the
     * `wasm-xlsxwriter` library.
     *
     * ```ts
     * // Create a new worksheet Note.
     * const note = new Note("I will get the flowers myself").setAuthor("Clarissa Dalloway");
     *
     * // Add the note to a cell.
     * worksheet.insertNote(2, 0, note);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/app_notes.png">
     */
    insertNote(row: number, col: number, note: Note): Worksheet;
    /**
     * Insert a textbox shape into a worksheet cell at an offset.
     *
     * This method can be used to insert an Excel Textbox shape with text into
     * a worksheet cell at a pixel offset.
     *
     * See the {@link Shape} documentation for a detailed description of the
     * methods that can be used to configure the size and appearance of the
     * textbox.
     *
     * Note, no Excel shape other than Textbox is supported. See {@link Shape | Support for
     * other Excel shape
     * types}.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `shape`: The {@link Shape} to insert into the cell.
     * - `x_offset`: The horizontal offset within the cell in pixels.
     * - `y_offset`: The vertical offset within the cell in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * # Examples
     *
     * This example demonstrates adding a Textbox shape to a worksheet cell at
     * an offset.
     *
     * ```ts
     * // Create a textbox shape and add some text.
     * const textbox = Shape.textbox().setText("This is some text");
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShapeWithOffset(1, 1, textbox, 10, 5);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_insert_shape_with_offset.png">
     */
    insertShapeWithOffset(row: number, col: number, shape: Shape, x_offset: number, y_offset: number): Worksheet;
    /**
     * Insert a textbox shape into a worksheet.
     *
     * This method can be used to insert an Excel Textbox shape with text into
     * a worksheet.
     *
     * See the {@link Shape} documentation for a detailed description of the
     * methods that can be used to configure the size and appearance of the
     * textbox.
     *
     * Note, no Excel shape other than Textbox is supported. See {@link Shape | Support for
     * other Excel shape
     * types}.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `shape`: The {@link Shape} to insert into the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * This example demonstrates adding a Textbox shape to a worksheet.
     *
     * ```ts
     * // Create a textbox shape and add some text.
     * const textbox = Shape.textbox().setText("This is some text");
     *
     * // Insert a textbox in a cell.
     * worksheet.insertShape(1, 1, textbox);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_insert_shape.png">
     */
    insertShape(row: number, col: number, shape: Shape): Worksheet;
    /**
     * Merge a range of cells.
     *
     * The `mergeRange()` method allows cells to be merged together so that
     * they act as a single area.
     *
     * The `mergeRange()` method writes a string to the merged cells. In order
     * to write other data types, such as a number or a formula, you can
     * overwrite the first cell with a call to one of the other
     * `worksheet.write_*()` functions. The same {@link Format} instance should be
     * used as was used in the merged range, see the example below.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `string`: The string to write to the cell. Other types can also be
     *   handled. See the documentation above and the example below.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     * - `"MergeRangeSingleCell"` - A merge range cannot be a single
     *   cell in Excel.
     * - `"MergeRangeOverlaps"` - The merge range overlaps a
     *   previous merge range.
     *
     * # Examples
     *
     * An example of creating merged ranges in a worksheet using the
     * `wasm-xlsxwriter` library.
     *
     * ```ts
     * // Write some merged cells with centering.
     * let format = new Format().setAlign("Center");
     *
     * worksheet.mergeRange(1, 1, 1, 2, "Merged cells", format);
     *
     * // Write some merged cells with centering and a border.
     * format = new Format().setAlign("Center").setBorder("Thin");
     *
     * worksheet.mergeRange(3, 1, 3, 2, "Merged cells", format);
     *
     * // Write some merged cells with a number by overwriting the first cell in
     * // the string merge range with the formatted number.
     * worksheet.mergeRange(5, 1, 5, 2, "", format);
     * worksheet.writeNumberWithFormat(5, 1, 12345.67, format);
     *
     * // Example with a more complex format and larger range.
     * format = new Format().setAlign("Center").setAlign("VerticalCenter").setBorder("Thin").setBackgroundColor("Silver");
     *
     * worksheet.mergeRange(7, 1, 8, 3, "Merged cells", format);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/app_merge_range.png">
     */
    mergeRange(first_row: number, first_col: number, last_row: number, last_col: number, string: string, format: Format): Worksheet;
    /**
     * Get the worksheet name.
     *
     * Get the worksheet name that was set automatically such as Sheet1,
     * Sheet2, etc., or that was set by the user using
     * {@link Worksheet#setName}.
     *
     * The worksheet name can be used to get a reference to a worksheet object
     * using the
     * {@link Workbook#worksheetFromName}
     * method.
     *
     * # Examples
     *
     * The following example demonstrates getting a worksheet name.
     *
     * ```ts
     * // Try name() using a default sheet name.
     * let worksheet = workbook.addWorksheet();
     * console.assert("Sheet1" === worksheet.name());
     *
     * // Try name() using a user defined sheet name.
     * worksheet = workbook.addWorksheet().setName("Data");
     * console.assert("Data" === worksheet.name());
     * ```
     */
    name(): string;
    /**
     * Specify which worksheet elements should, or shouldn't, be protected.
     *
     * The `protectWithPassword()` method is like the
     * {@link Worksheet#protect} method, see above, except it also specifies
     * which worksheet elements should, or shouldn't, be protected.
     *
     * You can specify which worksheet elements protection should be on or off
     * via a {@link ProtectionOptions} class reference. The Excel options with
     * their default states are shown below:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_protect_with_options1.png">
     *
     * # Parameters
     *
     * `options` - Worksheet protection options as defined by a
     * {@link ProtectionOptions} class reference.
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet properties to
     * be protected in a protected worksheet. In this case we protect the
     * overall worksheet but allow columns and rows to be inserted.
     *
     * ```ts
     * // Set some of the options and use the defaults for everything else.
     * const options = Object.assign(new ProtectionOptions(), { insertColumns: true, insertRows: true });
     *
     * // Set the protection options.
     * worksheet.protectWithOptions(options);
     * ```
     *
     * Excel dialog for the output file, compare this with the default image
     * above:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_protect_with_options2.png">
     */
    protectWithOptions(options: ProtectionOptions): Worksheet;
    /**
     * Protect a worksheet from modification with a password.
     *
     * The `protectWithPassword()` method is like the
     * {@link Worksheet#protect} method, see above, except that you can add an
     * optional, weak, password to prevent modification.
     *
     * **Note**: Worksheet level passwords in Excel offer very weak protection.
     * They do not encrypt your data and are very easy to deactivate. Full
     * workbook encryption is not supported by `wasm-xlsxwriter`. However, it
     * is possible to encrypt an `wasm-xlsxwriter` file using a third party
     * open source tool called
     * [msoffice-crypt](https://github.com/herumi/msoffice). This works for
     * macOS, Linux and Windows:
     *
     * ```text
     * msoffice-crypt.exe -e -p password clear.xlsx encrypted.xlsx
     * ```
     *
     * # Parameters
     *
     * - `password`: The password string. Note, only ascii text passwords are
     *   supported. Passing the empty string "" is the same as turning on
     *   protection without a password.
     *
     * # Examples
     *
     * The following example demonstrates protecting a worksheet from editing
     * with a password.
     *
     * ```ts
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Protect the worksheet from modification.
     * worksheet.protectWithPassword("abc123");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_protect_with_password.png">
     */
    protectWithPassword(password: string): Worksheet;
    /**
     * Protect a worksheet from modification.
     *
     * The `protect()` method protects a worksheet from modification. It works
     * by enabling a cell's `locked` and `hidden` properties, if they have been
     * set. A **locked** cell cannot be edited and this property is on by
     * default for all cells. A **hidden** cell will display the results of a
     * formula but not the formula itself.
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/protection_alert.png">
     *
     * These properties can be set using the
     * {@link Format#setLocked}
     * {@link Format#setUnlocked} and
     * {@link Format#setHidden} format methods. All cells
     * have the `locked` property turned on by default (see the example below)
     * so in general you don't have to explicitly turn it on.
     *
     * # Examples
     *
     * Example of cell locking and formula hiding in an Excel worksheet
     * `wasm-xlsxwriter` library.
     *
     * ```ts
     * // Create some format objects.
     * const unlocked = new Format().setUnlocked();
     * const hidden = new Format().setHidden();
     *
     * // Protect the worksheet to turn on cell locking.
     * worksheet.protect();
     *
     * // Examples of cell locking and hiding.
     * worksheet.writeString(0, 0, "Cell B1 is locked. It cannot be edited.");
     * worksheet.writeFormula(0, 1, "=1+2");
     *
     * worksheet.writeString(1, 0, "Cell B2 is unlocked. It can be edited.");
     * worksheet.writeFormulaWithFormat(1, 1, "=1+2", unlocked);
     *
     * worksheet.writeString(2, 0, "Cell B3 is hidden. The formula isn't visible.");
     * worksheet.writeFormulaWithFormat(2, 1, "=1+2", hidden);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/app_worksheet_protection.png">
     */
    protect(): Worksheet;
    /**
     * Make a worksheet the active/initially visible worksheet in a workbook.
     *
     * The `setActive()` method is used to specify which worksheet is
     * initially visible in a multi-sheet workbook. If no worksheet is set then
     * the first worksheet is made the active worksheet, like in Excel.
     *
     * Note, in "streaming" mode this method must be called before any data is
     * written to the worksheet. If the first worksheet is a streaming
     * worksheet it is active by default and it is written as the active
     * worksheet. In that case, to make a later worksheet active, call
     * `set_active(false)` on the first worksheet before writing data to it.
     * Otherwise `set_active(true)` on the later worksheet is ignored with a
     * warning.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates setting a worksheet as the visible
     * worksheet when a file is opened.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Worksheet.html#method.set_active).
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_active.png">
     */
    setActive(enable: boolean): Worksheet;
    /**
     * Set the maximum row used for autofitting worksheet columns.
     *
     * The {@link Worksheet#autofit} method simulates Excel's column autofit by
     * calculating the width of each cell based on its contents formatted as a
     * string which, for large datasets, this can be an expensive operation. In
     * order to mitigate this the `setAutofitMaxRow()` method can be used to
     * limit the number of rows processed for autofitting. This takes advantage
     * of the fact that a user will typically only see about 50 to 100 rows on
     * a screen so it is often sufficient to autofit just the first few hundred
     * rows. This can significantly speed up the autofit operation for large
     * datasets.
     *
     * A value of 200 rows is recommended as a good compromise between
     * performance and visual accuracy.
     *
     * # Parameters
     *
     * - `max_row`: The maximum row number to use for autofitting.
     */
    setAutofitMaxRow(max_row: number): Worksheet;
    /**
     * Set the maximum autofit width for worksheet columns.
     *
     * The {@link Worksheet#autofit} method simulates Excel's column autofit.
     * One undesirable side-effect of this is that Excel autofits very long
     * strings up to limit of 255 characters/1790 pixels. This is often too
     * wide to display on a single screen at normal zoom. As such the
     * `setAutofitMaxWidth()` method can be used to set a smaller upper
     * limit for autofitting long strings.
     *
     * A value of 300 pixels is recommended as a good compromise between column
     * width and readability.
     *
     * # Parameters
     *
     * - `max_width`: The maximum column width, in pixels, to use for autofitting.
     */
    setAutofitMaxWidth(max_width: number): Worksheet;
    /**
     * Add formatting to a cell without overwriting the cell data.
     *
     * In Excel the data in a worksheet cell is comprised of a type, a value
     * and a format. When using `wasm-xlsxwriter` the type is inferred and the
     * value and format are generally written at the same time using methods
     * like {@link Worksheet#writeWithFormat}. However, if required you can
     * write the data separately and then add the format using methods like
     * `setCellFormat()`.
     *
     * Although this method requires an additional step it allows for use cases
     * where it is easier to write a large amount of data in one go and then
     * figure out where formatting should be applied. See also the
     * documentation section on [Worksheet Cell
     * formatting](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#cell-formatting).
     *
     * For use cases where the cell formatting changes based on cell values
     * Conditional Formatting may be a better option (see [Working with
     * Conditional Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html)).
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the format of a worksheet
     * cell separately from writing the cell data.
     *
     * ```ts
     * // Write an array of data.
     * const data = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     * worksheet.writeRowMatrix(1, 1, data);
     *
     * // Add formatting to some of the cells.
     * worksheet.setCellFormat(1, 1, red);
     * worksheet.setCellFormat(2, 3, green);
     * worksheet.setCellFormat(3, 5, red);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_cell_format.png">
     */
    setCellFormat(row: number, col: number, format: Format): Worksheet;
    /**
     * Set the column pixel width in auto-fit mode.
     *
     * In Excel the width of an auto-fitted column will increase if the user
     * edits a number and increases the number of digits past the previous
     * maximum width. This behavior doesn't apply to strings or when the number
     * of digits is decreased. It also doesn't apply to columns that have been
     * set manually.
     *
     * The {@link Worksheet#setColumnAutofitWidth} method emulates this auto-fit
     * behavior whereas the {@link Worksheet#setColumnWidthPixels} method,
     * see above, is equivalent to setting the width manually.
     *
     * The distinction is subtle and most users are unaware of this behavior in
     * Excel. However, it is supported for users who wish to implement their
     * own version of auto-fit.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `col`: The zero indexed column number.
     * - `width`: The column width in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     */
    setColumnAutofitWidth(col: number, width: number): Worksheet;
    /**
     * Set the format for a column of cells.
     *
     * The `setColumnFormat()` method is used to change the default format of a
     * column. Any unformatted data written to that column will then adopt that
     * format. Formatted data written to the column will maintain its own cell
     * format. See the example below.
     *
     * A future version of this library may support automatic merging of
     * explicit cell formatting with the column formatting but that isn't
     * currently supported.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `col`: The zero indexed column number.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the format for a column in Excel.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Add for formats.
     * const boldFormat = new Format().setBold();
     * const redFormat = new Format().setFontColor("Red");
     *
     * // Set the column format.
     * worksheet.setColumnFormat(1, redFormat);
     *
     * // Add some unformatted text that adopts the column format.
     * worksheet.writeString(0, 1, "Hello");
     *
     * // Add some formatted text that overrides the column format.
     * worksheet.writeStringWithFormat(2, 1, "Hello", boldFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_column_format.png">
     */
    setColumnFormat(col: number, format: Format): Worksheet;
    /**
     * Hide a worksheet column.
     *
     * The `setColumnHidden()` method is used to hide a column. This can be
     * used, for example, to hide intermediary steps in a complicated
     * calculation.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `col`: The zero indexed column number.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates hiding a worksheet column.
     *
     * ```ts
     * // Hide column B.
     * worksheet.setColumnHidden(1);
     *
     * worksheet.writeString(0, 3, "Column B is hidden");
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_column_hidden.png">
     */
    setColumnHidden(col: number): Worksheet;
    /**
     * Set the format for a range of columns.
     *
     * This is a syntactic shortcut for setting the format for a range of
     * contiguous cells. See {@link Worksheet#setColumnFormat} for more
     * details on the single column version.
     *
     * Note, this method can be used to set the cell format for the entire
     * worksheet when applied to all the columns in the worksheet (see the
     * example below). This is relatively efficient since it is stored as a
     * single XML element. This is also how Excel applies a format to an entire
     * worksheet.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_col`: The first column of the range. Zero indexed.
     * - `last_col`: The last column of the range.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First column larger than the last
     *   column.
     *
     * # Examples
     *
     * The following example demonstrates setting the format for all the
     * columns in an Excel worksheet. This effectively, and efficiently, sets
     * the format for the entire worksheet.
     *
     * ```ts
     * // Add a format.
     * const cellFormat = new Format().setBackgroundColor("#F9F2EC").setBorder("Thin");
     *
     * // Set the column format for the entire worksheet.
     * worksheet.setColumnRangeFormat(0, 16_383, cellFormat);
     *
     * // Add some unformatted text that adopts the column format.
     * worksheet.writeString(1, 1, "Hello");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_column_range_format.png">
     */
    setColumnRangeFormat(first_col: number, last_col: number, format: Format): Worksheet;
    /**
     * Hide a range of worksheet columns.
     *
     * This is a syntactic shortcut for hiding a range of contiguous cells. See
     * {@link Worksheet#setColumnHidden} for more details on the single column
     * version.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_col`: The first column of the range. Zero indexed.
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First column larger than the last
     *   column.
     */
    setColumnRangeHidden(first_col: number, last_col: number): Worksheet;
    /**
     * Set the pixel width for a range of columns.
     *
     * This is a syntactic shortcut for setting the width in pixels for a range of
     * contiguous cells. See {@link Worksheet#setColumnWidthPixels} for more
     * details on the single column version.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_col`: The first column of the range. Zero indexed.
     * - `last_col`: The last column of the range.
     * - `width`: The column width in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First column larger than the last
     *   column.
     */
    setColumnRangeWidthPixels(first_col: number, last_col: number, width: number): Worksheet;
    /**
     * Set the width for a range of columns.
     *
     * This is a syntactic shortcut for setting the width for a range of
     * contiguous cells. See {@link Worksheet#setColumnWidth} for more
     * details on the single column version.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_col`: The first column of the range. Zero indexed.
     * - `last_col`: The last column of the range.
     * - `width`: The column width in character units.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     * - `"RowColumnOrderError"` - First column larger than the last
     *   column.
     */
    setColumnRangeWidth(first_col: number, last_col: number, width: number): Worksheet;
    /**
     * Set the width for a worksheet column in pixels.
     *
     * The `setColumnWidthPixels()` method is used to change the default
     * width in pixels of a worksheet column.
     *
     * To set the width in Excel character units use the
     * {@link Worksheet#setColumnWidth} method.
     *
     * See also the {@link Worksheet#autofit} method.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `col`: The zero indexed column number.
     * - `width`: The column width in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the width of columns in Excel
     * in pixels.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Add some text.
     * worksheet.writeString(0, 0, "Normal");
     * worksheet.writeString(0, 2, "Wider");
     * worksheet.writeString(0, 4, "Narrower");
     *
     * // Set the column width in pixels.
     * worksheet.setColumnWidthPixels(2, 117);
     * worksheet.setColumnWidthPixels(4, 33);
     * worksheet.setColumnWidthPixels(5, 33);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_column_width.png">
     */
    setColumnWidthPixels(col: number, width: number): Worksheet;
    /**
     * Set the width for a worksheet column.
     *
     * The `setColumnWidth()` method is used to change the default width of a
     * worksheet column.
     *
     * The `width` parameter sets the column width in the same units used by
     * Excel which is: the number of characters in the default font. The
     * default width is 8.43 in the default font of Calibri 11. The actual
     * relationship between a string width and a column width in Excel is
     * complex. See the [following explanation of column
     * widths](https://support.microsoft.com/en-us/kb/214123) from the
     * Microsoft support documentation for more details.
     *
     * It is generally preferable to set the width in pixels using the
     * {@link Worksheet#setColumnWidthPixels} method since it is more
     * precise.
     *
     * See also the {@link Worksheet#autofit} method.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `col`: The zero indexed column number.
     * - `width`: The column width in character units.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Column exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the width of columns in
     * Excel.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Add some text.
     * worksheet.writeString(0, 0, "Normal");
     * worksheet.writeString(0, 2, "Wider");
     * worksheet.writeString(0, 4, "Narrower");
     *
     * // Set the column width in Excel character units.
     * worksheet.setColumnWidth(2, 16);
     * worksheet.setColumnWidth(4, 4);
     * worksheet.setColumnWidth(5, 4);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_column_width.png">
     */
    setColumnWidth(col: number, width: number): Worksheet;
    /**
     * Set the default cell format for a worksheet.
     *
     * See the {@link Workbook#setDefaultFormat} method for details.
     *
     * This method is only required when a worksheet is created independently
     * of a workbook but you still wish to change the default format. The
     * format must also be changed via {@link Workbook#setDefaultFormat} using
     * the same format and dimensions in the parent workbook.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `format`: The new default {@link Format} property for the worksheet.
     * - `row_height`: The default row height in pixels.
     * - `col_width`: The default column width in pixels. Only fonts that have
     *   the following column pixel width are supported: 56, 64, 72, 80, 96,
     *   104 and 120.
     *
     * # Errors
     *
     * - `"DefaultFormatError"` - This error occurs if you try to
     *   set the default format after formats have been added to a worksheet or
     *   if the the pixel column width is one of the supported values shown
     *   above.
     */
    setDefaultFormat(format: Format, row_height: number, col_width: number): Worksheet;
    /**
     * Set the default author name for all the notes in the worksheet.
     *
     * The Note author is the creator of the note. In Excel the author name is
     * taken from the user name in the options/preference dialog. The note
     * author name appears in two places: at the start of the note text in bold
     * and at the bottom of the worksheet in the status bar.
     *
     * If no name is specified the default name "Author" will be applied to the
     * note. The author name for individual notes can be set via the
     * {@link Note#setAuthor} method. Alternatively
     * this method can be used to set the default author name for all notes in
     * a worksheet.
     *
     * # Parameters
     *
     * - `name`: The note author name. Must be less than or equal to the Excel
     *   limit of 52 characters.
     *
     * # Examples
     *
     * The following example demonstrates adding notes to a worksheet and setting
     * the default author name.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note");
     *
     * // Add the note to some worksheet cells.
     * worksheet.insertNote(2, 0, note);
     *
     * // Display all the notes in the worksheet.
     * worksheet.setDefaultNoteAuthor("Rust");
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_default_note_author.png">
     */
    setDefaultNoteAuthor(name: string): Worksheet;
    /**
     * Set the default row height in pixels for all rows in a worksheet,
     * efficiently.
     *
     * The `setDefaultRowHeightPixels()` method is used to change the
     * default height of all rows in a worksheet. See
     * {@link Worksheet#setDefaultRowHeight} above for an explanation.
     *
     * The height is specified in pixels, where the default height is 20.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `height`: The row height in pixels.
     */
    setDefaultRowHeightPixels(height: number): Worksheet;
    /**
     * Set the default row height for all rows in a worksheet, efficiently.
     *
     * This method can be used to efficiently set the default row height for
     * all rows in a worksheet. It is efficient because it uses an Excel
     * optimization to adjust the row heights with a single XML element. By
     * contrast, using {@link Worksheet#setRowHeight} for every row in a
     * worksheet would require a million XML elements and would result in a
     * very large file.
     *
     * The height is specified in character units, where the default height is
     * 15. Excel allows height values in increments of 0.25.
     *
     * Individual row heights can be set via {@link Worksheet#setRowHeight}.
     *
     * Note, there is no equivalent method for columns because the file format
     * already optimizes the storage of a large number of contiguous columns.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `height`: The row height in character units. Must be greater than 0.0.
     *
     * # Examples
     *
     * The following example demonstrates setting the default row height for
     * all rows in a worksheet.
     *
     * ```ts
     * // Set the default row height in Excel character units.
     * worksheet.setDefaultRowHeight(30);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_default_row_height.png">
     */
    setDefaultRowHeight(height: number): Worksheet;
    /**
     * Set current worksheet as the first visible sheet tab.
     *
     * The {@link Worksheet#setActive}  method determines which worksheet is
     * initially selected. However, if there are a large number of worksheets
     * the selected worksheet may not appear on the screen. To avoid this you
     * can select which is the leftmost visible worksheet tab using
     * `setFirstTab()`.
     *
     * This method is not required very often. The default is the first
     * worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates setting the first visible worksheet
     * tab in a workbook with a large number of worksheets.
     *
     * ```ts
     * for (let _ = 0; _ < 16; _++) {
     *   workbook.addWorksheet();
     * }
     *
     * // Make "Sheet13" the leftmost visible tab and "Sheet16" the active tab.
     * workbook.worksheetFromIndex(12).setFirstTab(true);
     * workbook.worksheetFromIndex(15).setActive(true);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_first_tab.png">
     */
    setFirstTab(enable: boolean): Worksheet;
    /**
     * Insert an image in a worksheet footer.
     *
     * See the documentation for {@link Worksheet#setHeaderImage} for more
     * details.
     *
     * # Parameters
     *
     * - `position`: The image position as defined by the
     *   {@link HeaderImagePosition} enum.
     *
     * # Errors
     *
     * - `"ParameterError"` - Parameter error if there isn't a
     *   corresponding `&[Picture]`/`&[G]` variable in the header string.
     */
    setFooterImage(image: Image, position: HeaderImagePosition): Worksheet;
    /**
     * Set the printed page footer caption.
     *
     * The `setFooter()` method can be used to set the footer for a worksheet.
     *
     * See the documentation for {@link Worksheet#setHeader} for more details
     * on the syntax of the header/footer string.
     *
     * # Parameters
     *
     * - `footer`: The footer string with optional control characters.
     */
    setFooter(footer: string): Worksheet;
    /**
     * Write the default formula result for worksheet formulas.
     *
     * The `wasm-xlsxwriter` library doesn’t calculate the result of a formula
     * written using {@link Worksheet#writeFormulaWithFormat} or
     * {@link Worksheet#writeFormula}. Instead it stores the value 0 as the
     * formula result. It then sets a global flag in the xlsx file to say that
     * all formulas and functions should be recalculated when the file is
     * opened.
     *
     * However, for `LibreOffice` the default formula result should be set to
     * the empty string literal `""`, via the `setFormulaResultDefault()`
     * method, to force calculation of the result.
     *
     * # Parameters
     *
     * - `result`: The default formula result to write to the cell.
     *
     * # Examples
     *
     * The following example demonstrates manually setting the default result
     * for all non-calculated formulas in a worksheet.
     *
     * ```ts
     * worksheet.setFormulaResultDefault("");
     * ```
     */
    setFormulaResultDefault(result: string): Worksheet;
    /**
     * Write a user defined result to a worksheet formula cell.
     *
     * The `wasm-xlsxwriter` library doesn’t calculate the result of a formula
     * written using {@link Worksheet#writeFormulaWithFormat} or
     * {@link Worksheet#writeFormula}. Instead it stores the value 0 as the
     * formula result. It then sets a global flag in the xlsx file to say that
     * all formulas and functions should be recalculated when the file is
     * opened.
     *
     * This works fine with Excel and other spreadsheet applications. However,
     * applications that don’t have a facility to calculate formulas will only
     * display the 0 results.
     *
     * If required, it is possible to specify the calculated result of a
     * formula using the `setFormulaResult()` method.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `result`: The formula result to write to the cell.
     *
     * # Warnings
     *
     * You will get a warning if you try to set a formula result for a cell
     * that doesn't have a formula.
     *
     * # Examples
     *
     * The following example demonstrates manually setting the result of a
     * formula. Note, this is only required for non-Excel applications that
     * don't calculate formula results.
     *
     * ```ts
     * // Using string syntax.
     * worksheet.writeFormula(0, 0, "1+1").setFormulaResult(0, 0, "2");
     *
     * // Or using a Formula type.
     * worksheet.writeFormula(1, 0, new Formula("2+2").setResult("4"));
     * ```
     */
    setFormulaResult(row: number, col: number, result: string): Worksheet;
    /**
     * Set the top most cell in the scrolling area of a freeze pane.
     *
     * This method is used in conjunction with the
     * {@link Worksheet#setFreezePanes} method to set the top most visible
     * cell in the scrolling range. For example you may want to freeze the top
     * row but have the worksheet pre-scrolled so that cell `A20` is visible in
     * the scrolled area. See the example below.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet panes and also
     * setting the topmost visible cell in the scrolled area.
     *
     * ```ts
     * // Freeze the top row only.
     * worksheet.setFreezePanes(1, 0);
     *
     * // Pre-scroll to the row 20.
     * worksheet.setFreezePanesTopCell(19, 0);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_freeze_panes_top_cell.png">
     */
    setFreezePanesTopCell(row: number, col: number): Worksheet;
    /**
     * Freeze panes in a worksheet.
     *
     * The `setFreezePanes()` method can be used to divide a worksheet into
     * horizontal or vertical regions known as panes and to “freeze” these
     * panes so that the splitter bars are not visible.
     *
     * As with Excel the split is to the top and left of the cell. So to freeze
     * the top row and leftmost column you would use `(1, 1)` (zero-indexed).
     * Also, you can set one of the row and col parameters as 0 if you do not
     * want either the vertical or horizontal split. See the example below.
     *
     * In Excel it is also possible to set "split" panes without freezing them.
     * That feature isn't currently supported by `wasm-xlsxwriter`.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet panes.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Worksheet.html#method.set_freeze_panes).
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_freeze_panes.png">
     */
    setFreezePanes(row: number, col: number): Worksheet;
    /**
     * Set the page setup option to align the header/footer with the margins.
     *
     * This option determines whether the headers and footers align with the
     * left and right margins of the worksheet. This defaults to "on" in Excel.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Header/Footer](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---headerfooter).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default. S
     */
    setHeaderFooterAlignWithPage(enable: boolean): Worksheet;
    /**
     * Set the page setup option to scale the header/footer with the document.
     *
     * This option determines whether the headers and footers use the same
     * scaling as the worksheet. This defaults to "on" in Excel.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Header/Footer](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---headerfooter).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     */
    setHeaderFooterScaleWithDoc(enable: boolean): Worksheet;
    /**
     * Insert an image in a worksheet header.
     *
     * Insert an image in a worksheet header in one of the 3 sections supported
     * by Excel: Left, Center and Right. This needs to be preceded by a call to
     * {@link Worksheet#setHeader} where a corresponding `&[Picture]` element
     * is added to the header formatting string such as `"&L&[Picture]"`.
     *
     * # Parameters
     *
     * - `position`: The image position as defined by the
     *   {@link HeaderImagePosition} enum.
     *
     * # Errors
     *
     * - `"ParameterError"` - Parameter error if there isn't a
     *   corresponding `&[Picture]`/`&[G]` variable in the header string.
     *
     * # Examples
     *
     * The following example demonstrates adding a header image to a worksheet.
     *
     * ```ts
     * const image = new Image(readFileSync("examples/rust_logo.png")).setScaleHeight(0.5).setScaleWidth(0.5);
     * // Insert the watermark image in the header.
     * worksheet.setHeader("&C&[Picture]");
     * worksheet.setHeaderImage(image, "Center");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_header_image.png">
     *
     * An example of adding a worksheet watermark image using the
     * `wasm-xlsxwriter` library. This is based on the method of putting an
     * image in the worksheet header as suggested in the [Microsoft
     * documentation].
     *
     * [Microsoft documentation]:
     *     https://support.microsoft.com/en-us/office/add-a-watermark-in-excel-a372182a-d733-484e-825c-18ddf3edf009
     *
     * ```ts
     * const image = new Image(readFileSync("examples/watermark.png"));
     *
     * // Insert the watermark image in the header.
     * worksheet.setHeader("&C&[Picture]");
     * worksheet.setHeaderImage(image, "Center");
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/app_watermark.png">
     */
    setHeaderImage(image: Image, position: HeaderImagePosition): Worksheet;
    /**
     * Set the printed page header caption.
     *
     * The `setHeader()` method can be used to set the header for a worksheet.
     *
     * Headers and footers are generated using a string which is a combination
     * of plain text and optional control characters.
     *
     * The available control characters are:
     *
     * | Control              | Category      | Description           |
     * | -------------------- | ------------- | --------------------- |
     * | `&L`                 | Alignment     | Left                  |
     * | `&C`                 |               | Center                |
     * | `&R`                 |               | Right                 |
     * | `&[Page]`  or `&P`   | Information   | Page number           |
     * | `&[Pages]` or `&N`   |               | Total number of pages |
     * | `&[Date]`  or `&D`   |               | Date                  |
     * | `&[Time]`  or `&T`   |               | Time                  |
     * | `&[File]`  or `&F`   |               | File name             |
     * | `&[Tab]`   or `&A`   |               | Worksheet name        |
     * | `&[Path]`  or `&Z`   |               | Workbook path         |
     * | `&fontsize`          | Font          | Font size             |
     * | `&"font,style"`      |               | Font name and style   |
     * | `&U`                 |               | Single underline      |
     * | `&E`                 |               | Double underline      |
     * | `&S`                 |               | Strikethrough         |
     * | `&X`                 |               | Superscript           |
     * | `&Y`                 |               | Subscript             |
     * | `&[Picture]` or `&G` | Images        | Picture/image         |
     * | `&&`                 | Miscellaneous | Literal ampersand &   |
     *
     * Some of the placeholder variables have a long version like `&[Page]` and
     * a short version like `&P`. The longer version is displayed in the Excel
     * interface but the shorter version is the way that it is stored in the
     * file format. Either version is okay since `wasm-xlsxwriter` will
     * translate as required.
     *
     * Headers and footers have 3 edit areas to the left, center and right.
     * Text can be aligned to these areas by prefixing the text with the
     * control characters `&L`, `&C` and `&R`.
     *
     * For example:
     *
     * ```text
     * worksheet.set_header("&LHello");
     *
     *  ---------------------------------------------------------------
     * |                                                               |
     * | Hello                                                         |
     * |                                                               |
     *
     * worksheet.set_header("&CHello");
     *
     *  ---------------------------------------------------------------
     * |                                                               |
     * |                          Hello                                |
     * |                                                               |
     *
     * worksheet.set_header("&RHello");
     *
     *  ---------------------------------------------------------------
     * |                                                               |
     * |                                                         Hello |
     * |                                                               |
     * ```
     *
     * You can also have text in each of the alignment areas:
     *
     * ```text
     * worksheet.set_header("&LCiao&CBello&RCielo");
     *
     *  ---------------------------------------------------------------
     * |                                                               |
     * | Ciao                     Bello                          Cielo |
     * |                                                               |
     * ```
     *
     * The information control characters act as variables/templates that Excel
     * will update/expand as the workbook or worksheet changes.
     *
     * ```text
     * worksheet.set_header("&CPage &[Page] of &[Pages]");
     *
     *  ---------------------------------------------------------------
     * |                                                               |
     * |                        Page 1 of 6                            |
     * |                                                               |
     * ```
     *
     * Times and dates are in the user's default format:
     *
     * ```text
     * worksheet.set_header("&CUpdated at &[Time]");
     *
     *  ---------------------------------------------------------------
     * |                                                               |
     * |                    Updated at 12:30 PM                        |
     * |                                                               |
     * ```
     *
     * To include a single literal ampersand `&` in a header or footer you
     * should use a double ampersand `&&`:
     *
     * ```text
     * worksheet.set_header("&CCuriouser && Curiouser - Attorneys at Law");
     *
     *  ---------------------------------------------------------------
     * |                                                               |
     * |                   Curiouser & Curiouser                       |
     * |                                                               |
     * ```
     *
     * You can specify the font size of a section of the text by prefixing it
     * with the control character `&n` where `n` is the font size:
     *
     * ```text
     * worksheet1.set_header("&C&30Hello Big");
     * worksheet2.set_header("&C&10Hello Small");
     * ```
     *
     * You can specify the font of a section of the text by prefixing it with
     * the control sequence `&"font,style"` where `fontname` is a font name
     * such as Windows font descriptions: "Regular", "Italic", "Bold" or "Bold
     * Italic": "Courier New" or "Times New Roman" and `style` is one of the
     * standard Windows font descriptions like “Regular”, “Italic”, “Bold” or
     * “Bold Italic”:
     *
     * ```text
     * worksheet1.set_header(r#"&C&"Courier New,Italic"Hello"#);
     * worksheet2.set_header(r#"&C&"Courier New,Bold Italic"Hello"#);
     * worksheet3.set_header(r#"&C&"Times New Roman,Regular"Hello"#);
     * ```
     *
     * It is possible to combine all of these features together to create
     * complex headers and footers. If you set up a complex header in Excel you
     * can transfer it to `wasm-xlsxwriter` by inspecting the string in the
     * Excel file. For example the following shows how unzip and grep the Excel
     * XML sub-files on a Linux system. The example uses libxml's xmllint to
     * format the XML for clarity:
     *
     * ```text
     * $ unzip myfile.xlsm -d myfile
     * $ xmllint --format `find myfile -name "*.xml" | xargs` | \
     *     egrep "Header|Footer" | sed 's/&amp;/\&/g'
     *
     *  <headerFooter scaleWithDoc="0">
     *    <oddHeader>&L&P</oddHeader>
     *  </headerFooter>
     * ```
     *
     * Note: Excel requires that the header or footer string be less than 256
     * characters, including the control characters. Strings longer than this
     * will not be written, and a warning will be output.
     *
     * # Parameters
     *
     * - `header`: The header string with optional control characters.
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet header.
     *
     * ```ts
     * worksheet.setHeader("&CPage &P of &N");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_header.png">
     */
    setHeader(header: string): Worksheet;
    /**
     * Set the option to hide zero values in worksheet cells.
     *
     * The `setHiddenZeroes()` method is used to hide any zero values that
     * appear in the cells of the displayed worksheet. This is the equivalent
     * of turning off the Excel option "Show a zero in cells that have zero
     * value".
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates hiding zero values in worksheet cells.
     *
     * ```ts
     * // Write some numbers, including a zero.
     * worksheet.write(0, 0, 0);
     * worksheet.write(1, 0, 1);
     * worksheet.write(2, 0, 2);
     * worksheet.write(3, 0, 3);
     *
     * // Hide the zero values.
     * worksheet.setHiddenZeroes(true);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_hidden_zeros.png">
     */
    setHiddenZeroes(enable: boolean): Worksheet;
    /**
     * Hide a worksheet.
     *
     * The `setHidden()` method is used to hide a worksheet. This can be used
     * to hide a worksheet in order to avoid confusing a user with intermediate
     * data or calculations.
     *
     * In Excel a hidden worksheet can not be activated or selected so this
     * method is mutually exclusive with the {@link Worksheet#setActive} and
     * {@link Worksheet#setSelected} methods. In addition, since the first
     * worksheet will default to being the active worksheet, you cannot hide
     * the first worksheet without activating another sheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates hiding a worksheet.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Worksheet.html#method.set_hidden).
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_hidden.png">
     */
    setHidden(enable: boolean): Worksheet;
    /**
     * Set the default string used for Infinite values.
     *
     * Excel doesn't support storing `Inf` (infinity) values. If an `Inf` is
     * generated as the result of a calculation Excel stores and displays the
     * error `#DIV/0`. However, this error isn't usually used outside of a
     * formula result and it isn't stored as a number.
     *
     * In order to deal with [`f64::INFINITY`] in a reasonable way
     * `wasm-xlsxwriter` writes it as the string "INF". The
     * `setInfiniteValue()` method allows you to override this default value.
     *
     * See the example for {@link Worksheet#setNanValue} above.
     *
     * # Parameters
     *
     * - `value`: The string to use for `Inf` values.
     */
    setInfinityValue(value: string): Worksheet;
    /**
     * Set the page orientation to landscape.
     *
     * The `setLandscape()` method is used to set the orientation of a
     * worksheet's printed page to landscape.
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet page orientation to
     * landscape.
     *
     * ```ts
     * worksheet.setLandscape();
     * ```
     */
    setLandscape(): Worksheet;
    /**
     * Set the page margins.
     *
     * The `setMargins()` method is used to set the margins of the worksheet
     * when it is printed. The units are in inches. Specifying `-1.0` for any
     * parameter will give the default Excel value. The defaults are shown
     * below.
     *
     * # Parameters
     *
     * - `left`: Left margin in inches. Excel default is 0.7.
     * - `right`: Right margin in inches. Excel default is 0.7.
     * - `top`: Top margin in inches. Excel default is 0.75.
     * - `bottom`: Bottom margin in inches. Excel default is 0.75.
     * - `header`: Header margin in inches. Excel default is 0.3.
     * - `footer`: Footer margin in inches. Excel default is 0.3.
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet margins.
     *
     * ```ts
     * worksheet.setMargins(1.0, 1.25, 1.5, 1.75, 0.75, 0.25);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_margins.png">
     */
    setMargins(left: number, right: number, top: number, bottom: number, header: number, footer: number): Worksheet;
    /**
     * Set the worksheet name.
     *
     * Set the worksheet name. If no name is set the default Excel convention
     * will be followed (Sheet1, Sheet2, etc.) in the order the worksheets are
     * created.
     *
     * # Parameters
     *
     * - `name`: The worksheet name. It must follow the Excel rules, shown
     *   below.
     *
     * # Errors
     *
     * - `"SheetnameCannotBeBlank"` - Worksheet name cannot be
     *   blank.
     * - `"SheetnameLengthExceeded"` - Worksheet name exceeds
     *   Excel's limit of 31 characters.
     * - `"SheetnameContainsInvalidCharacter"` - Worksheet name
     *   cannot contain invalid characters: `[ ] : * ? / \`
     * - `"SheetnameStartsOrEndsWithApostrophe"` - Worksheet name
     *   cannot start or end with an apostrophe.
     *
     * # Examples
     *
     * The following example demonstrates setting user defined worksheet names
     * and the default values when a name isn't set.
     *
     * ```ts
     * const worksheet1 = workbook.addWorksheet();
     * const worksheet2 = workbook.addWorksheet().setName("Foglio2");
     * const worksheet3 = workbook.addWorksheet().setName("Data");
     * const worksheet4 = workbook.addWorksheet();
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_name.png">
     *
     * The worksheet name must be a valid Excel worksheet name, i.e:
     *
     * - The name is less than 32 characters.
     * - The name isn't blank.
     * - The name doesn't contain any of the characters: `[ ] : * ? / \` or the
     *   null character.
     * - The name doesn't start or end with an apostrophe.
     * - The name shouldn't be "History" (case-insensitive) since that is
     *   reserved by Excel.
     * - It must not be a duplicate of another worksheet name used in the
     *   workbook.
     *
     * The rules for worksheet names in Excel are explained in the [Microsoft
     * Office documentation].
     *
     * [Microsoft Office documentation]:
     *     https://support.office.com/en-ie/article/rename-a-worksheet-3f1f7148-ee83-404d-8ef0-9ff99fbad1f9
     */
    setName(name: string): Worksheet;
    /**
     * Set the default string used for NaN values.
     *
     * Excel doesn't support storing `NaN` (Not a Number) values. If a `NAN` is
     * generated as the result of a calculation Excel stores and displays the
     * error `#NUM!`. However, this error isn't usually used outside of a
     * formula result and it isn't stored as a number.
     *
     * In order to deal with [`f64::NAN`] in a reasonable way `wasm-xlsxwriter`
     * writes it as the string "NAN". The `setNanValue()` method allows you
     * to override this default value.
     *
     * # Parameters
     *
     * - `value`: The string to use for NaN values.
     *
     * # Examples
     *
     * The following example demonstrates handling NaN and Infinity values and
     * also setting custom string representations.
     *
     * ```ts
     * // Write NaN and Infinity default values.
     * worksheet.write(0, 0, "Default:");
     * worksheet.write(0, 1, NaN);
     * worksheet.write(1, 1, Infinity);
     * worksheet.write(2, 1, -Infinity);
     *
     * // Overwrite the default values.
     * worksheet.setNanValue("Nan");
     * worksheet.setInfinityValue("Infinity");
     * worksheet.setNegInfinityValue("NegInfinity");
     *
     * // Write NaN and Infinity custom values.
     * worksheet.write(4, 0, "Custom:");
     * worksheet.write(4, 1, NaN);
     * worksheet.write(5, 1, Infinity);
     * worksheet.write(6, 1, -Infinity);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_nan_string.png">
     */
    setNanValue(value: string): Worksheet;
    /**
     * Set the default string used for negative Infinite values.
     *
     * Excel doesn't support storing `-Inf` (negative infinity) values. If a
     * `-Inf` is generated as the result of a calculation Excel stores and
     * displays the error `#DIV/0`. However, this error isn't usually used
     * outside of a formula result and it isn't stored as a number.
     *
     * In order to deal with [`f64::NEG_INFINITY`] in a reasonable way
     * `wasm-xlsxwriter` writes it as the string "-INF". The
     * `setInfiniteValue()` method method allows you to override this default
     * value.
     *
     * See the example for {@link Worksheet#setNanValue} above.
     *
     * # Parameters
     *
     * - `value`: The string to use for `-Inf` values.
     */
    setNegInfinityValue(value: string): Worksheet;
    /**
     * Set the horizontal page breaks on a worksheet.
     *
     * The `setPageBreaks()` method adds horizontal page breaks to a
     * worksheet. A page break causes all the data that follows it to be
     * printed on the next page. Horizontal page breaks act between rows.
     *
     * # Parameters
     *
     * - `breaks`: A list of one or more row numbers where the page breaks
     *   occur. To create a page break between rows 20 and 21 you must specify
     *   the break at row 21. However in zero index notation this is actually
     *   row 20. So you can pretend for a small while that you are using 1
     *   index notation.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"ParameterError"` - The number of page breaks exceeds
     *   Excel's limit of 1023 page breaks.
     *
     * # Examples
     *
     * The following example demonstrates setting page breaks for a worksheet.
     *
     * ```ts
     * // Set a page break at rows 20, 40 and 60.
     * worksheet.setPageBreaks([20, 40, 60]);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_page_breaks.png">
     */
    setPageBreaks(breaks: number[]): Worksheet;
    /**
     * Set the order in which pages are printed.
     *
     * The `setPageOrder()` method is used to change the default print
     * direction. This is referred to by Excel as the sheet "page order":
     *
     * The default page order is shown below for a worksheet that extends over
     * 4 pages. The order is called "down then over":
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_page_order.png">
     *
     * However, by using `set_page_order(false)` the print order will be
     * changed to "over then down".
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. Set `true` to get "Down, then
     *   over" (the default) and `false` to get "Over, then down".
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet printed page
     * order.
     *
     * ```ts
     * // Set the page print to "over then down"
     * worksheet.setPageOrder(false);
     * ```
     */
    setPageOrder(enable: boolean): Worksheet;
    /**
     * Set the paper type/size when printing.
     *
     * This method is used to set the paper format for the printed output of a
     * worksheet. The following paper styles are available:
     *
     * | Index    | Paper format            | Paper size           |
     * | :------- | :---------------------- | :------------------- |
     * | 0        | Printer default         | Printer default      |
     * | 1        | Letter                  | 8 1/2 x 11 in        |
     * | 2        | Letter Small            | 8 1/2 x 11 in        |
     * | 3        | Tabloid                 | 11 x 17 in           |
     * | 4        | Ledger                  | 17 x 11 in           |
     * | 5        | Legal                   | 8 1/2 x 14 in        |
     * | 6        | Statement               | 5 1/2 x 8 1/2 in     |
     * | 7        | Executive               | 7 1/4 x 10 1/2 in    |
     * | 8        | A3                      | 297 x 420 mm         |
     * | 9        | A4                      | 210 x 297 mm         |
     * | 10       | A4 Small                | 210 x 297 mm         |
     * | 11       | A5                      | 148 x 210 mm         |
     * | 12       | B4                      | 250 x 354 mm         |
     * | 13       | B5                      | 182 x 257 mm         |
     * | 14       | Folio                   | 8 1/2 x 13 in        |
     * | 15       | Quarto                  | 215 x 275 mm         |
     * | 16       | ---                     | 10x14 in             |
     * | 17       | ---                     | 11x17 in             |
     * | 18       | Note                    | 8 1/2 x 11 in        |
     * | 19       | Envelope 9              | 3 7/8 x 8 7/8        |
     * | 20       | Envelope 10             | 4 1/8 x 9 1/2        |
     * | 21       | Envelope 11             | 4 1/2 x 10 3/8       |
     * | 22       | Envelope 12             | 4 3/4 x 11           |
     * | 23       | Envelope 14             | 5 x 11 1/2           |
     * | 24       | C size sheet            | ---                  |
     * | 25       | D size sheet            | ---                  |
     * | 26       | E size sheet            | ---                  |
     * | 27       | Envelope DL             | 110 x 220 mm         |
     * | 28       | Envelope C3             | 324 x 458 mm         |
     * | 29       | Envelope C4             | 229 x 324 mm         |
     * | 30       | Envelope C5             | 162 x 229 mm         |
     * | 31       | Envelope C6             | 114 x 162 mm         |
     * | 32       | Envelope C65            | 114 x 229 mm         |
     * | 33       | Envelope B4             | 250 x 353 mm         |
     * | 34       | Envelope B5             | 176 x 250 mm         |
     * | 35       | Envelope B6             | 176 x 125 mm         |
     * | 36       | Envelope                | 110 x 230 mm         |
     * | 37       | Monarch                 | 3.875 x 7.5 in       |
     * | 38       | Envelope                | 3 5/8 x 6 1/2 in     |
     * | 39       | Fanfold                 | 14 7/8 x 11 in       |
     * | 40       | German Std Fanfold      | 8 1/2 x 12 in        |
     * | 41       | German Legal Fanfold    | 8 1/2 x 13 in        |
     *
     * Note, it is likely that not all of these paper types will be available
     * to the end user since it will depend on the paper formats that the
     * user's printer supports. Therefore, it is best to stick to standard
     * paper types of 1 for US Letter and 9 for A4.
     *
     * If you do not specify a paper type the worksheet will print using the
     * printer's default paper style.
     *
     * # Parameters
     *
     * - `paper_size`: The paper size index from the list above .
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet paper size/type for
     * the printed output.
     *
     * ```ts
     * // Set the printer paper size.
     * worksheet.setPaperSize(9);
     * ```
     */
    setPaperSize(paper_size: number): Worksheet;
    /**
     * Set the page orientation to portrait.
     *
     *  This `setPortrait()` method  is used to set the orientation of a
     *  worksheet's printed page to portrait. The default worksheet orientation
     *  is portrait, so this function is rarely required.
     */
    setPortrait(): Worksheet;
    /**
     * Set the print area for the worksheet.
     *
     * This method is used to specify the area of the worksheet that will be
     * printed.
     *
     * In order to specify an entire row or column range such as `1:20` or
     * `A:H` you must specify the corresponding maximum column or row range.
     * For example:
     *
     * - `(0, 0, 31, 16_383) == 1:32`.
     * - `(0, 0, 1_048_575, 12) == A:M`.
     *
     * In these examples 16,383 is the maximum column and 1,048,575 is the
     * maximum row (zero indexed).
     *
     * See also the example below and the documentation on
     * [Worksheet Page Setup - Sheet](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---sheet).
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row or column is larger
     *   than the last row or column.
     *
     * # Examples
     *
     * The following example demonstrates setting the print area for several
     * worksheets.
     *
     * ```ts
     * const worksheet1 = workbook.addWorksheet();
     * // Set the print area to "A1:M32"
     * worksheet1.setPrintArea(0, 0, 31, 12);
     *
     * const worksheet2 = workbook.addWorksheet();
     * // Set the print area to "1:32"
     * worksheet2.setPrintArea(0, 0, 31, 16_383);
     *
     * const worksheet3 = workbook.addWorksheet();
     * // Set the print area to "A:M"
     * worksheet3.setPrintArea(0, 0, 1_048_575, 12);
     * ```
     *
     * Output file, page setup dialog for worksheet1:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_print_area.png">
     */
    setPrintArea(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * Set the page setup option to print in black and white.
     *
     * This `setPrintBlackAndWhite()` method can be used to force printing
     * in black and white only. It is off by default.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Sheet](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---sheet).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setPrintBlackAndWhite(enable: boolean): Worksheet;
    /**
     * Center the printed page horizontally.
     *
     * Center the worksheet data horizontally between the margins on the
     * printed page
     *
     * See also the documentation on [Worksheet Page Setup -
     * Margins](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---margins).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setPrintCenterHorizontally(enable: boolean): Worksheet;
    /**
     * Center the printed page vertically.
     *
     * Center the worksheet data vertically between the margins on the printed
     * page
     *
     * See also the documentation on [Worksheet Page Setup -
     * Margins](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---margins).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setPrintCenterVertically(enable: boolean): Worksheet;
    /**
     * Set the page setup option to print in draft quality.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Sheet](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---sheet).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setPrintDraft(enable: boolean): Worksheet;
    /**
     * Set the first page number when printing.
     *
     * The `setPrintFirstPageNumber()` method is used to set the page
     * number of the first page when the worksheet is printed out. This option
     * will only have and effect if you have a header/footer with the `&[Page]`
     * control character, see {@link Worksheet#setHeader}.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Page](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---page).
     *
     * # Parameters
     *
     * - `page_number`: The page number of the first printed page.
     *
     * # Examples
     *
     * The following example demonstrates setting the page number on the
     * printed page.
     *
     * ```ts
     * worksheet.setHeader("&CPage &P of &N");
     * worksheet.setPrintFirstPageNumber(2);
     * ```
     */
    setPrintFirstPageNumber(page_number: number): Worksheet;
    /**
     * Fit the printed area to a specific number of pages both vertically and
     * horizontally.
     *
     * The `setPrintFitToPages()` method is used to fit the printed area to
     * a specific number of pages both vertically and horizontally. If the
     * printed area exceeds the specified number of pages it will be scaled
     * down to fit. This ensures that the printed area will always appear on
     * the specified number of pages even if the page size or margins change:
     *
     * ```text
     *     worksheet1.set_print_fit_to_pages(1, 1); // Fit to 1x1 pages.
     *     worksheet2.set_print_fit_to_pages(2, 1); // Fit to 2x1 pages.
     *     worksheet3.set_print_fit_to_pages(1, 2); // Fit to 1x2 pages.
     * ```
     *
     * The print area can be defined using the `setPrintArea()` method.
     *
     * A common requirement is to fit the printed output to `n` pages wide but
     * have the height be as long as necessary. To achieve this set the
     * `height` to 0, see the example below.
     *
     * **Notes**:
     *
     * - The `setPrintFitToPages()` will override any manual page breaks
     *   that are defined in the worksheet.
     *
     * - When using `setPrintFitToPages()` it may also be required to set
     *   the printer paper size using {@link Worksheet#setPaperSize} or else
     *   Excel will default to "US Letter".
     *
     * See also the documentation on [Worksheet Page Setup -
     * Page](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---page).
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `width`: Number of pages horizontally.
     * - `height`: Number of pages vertically.
     *
     * # Examples
     *
     * The following example demonstrates setting the scale of the worksheet to
     * fit a defined number of pages vertically and horizontally. This example
     * shows a common use case which is to fit the printed output to 1 page
     * wide but have the height be as long as necessary.
     *
     * ```ts
     * // Set the printed output to fit 1 page wide and as long as necessary.
     * worksheet.setPrintFitToPages(1, 0);
     * ```
     *
     * Output:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_print_fit_to_pages.png">
     */
    setPrintFitToPages(width: number, height: number): Worksheet;
    /**
     * Set the page setup option to turn on printed gridlines.
     *
     * The `setPrintGridlines()` method is use to turn on/off gridlines on
     * the printed pages. It is off by default.
     *
     * To turn on/off the screen gridlines see the
     * {@link Worksheet#setScreenGridlines} method above.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Sheet](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---sheet).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setPrintGridlines(enable: boolean): Worksheet;
    /**
     * Set the page setup option to print the row and column headers on the
     * printed page.
     *
     * The `setPrintHeadings()` method turns on the row and column headers
     * when printing a worksheet. This option is off by default.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Sheet](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---sheet).
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setPrintHeadings(enable: boolean): Worksheet;
    /**
     * Set the page setup option to set the print scale.
     *
     * Set the scale factor of the printed page, in the range 10 <= scale <=
     * 400.
     *
     * The default scale factor is 100. The `setPrintScale()` method
     * does not affect the scale of the visible page in Excel. For that you
     * should use {@link Worksheet#setZoom}.
     *
     * See also the documentation on [Worksheet Page Setup -
     * Page](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---page).
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `scale`: The print scale factor.
     *
     * # Examples
     *
     * The following example demonstrates setting the scale of the worksheet page
     * when printed.
     *
     * ```ts
     * // Scale the printed worksheet to 50%.
     * worksheet.setPrintScale(50);
     * ```
     */
    setPrintScale(scale: number): Worksheet;
    /**
     * Add formatting to a range of cells with an external border.
     *
     * This method is similar to the  {@link Worksheet#setRangeFormat} method
     * (see above) except it also adds a border around the cell range.
     *
     * Add a border around a range of cells in Excel is generally easy to do
     * using the GUI interface. However, creating a border around a range of
     * cells programmatically is much harder since it requires the creation of
     * up to 9 separate formats and the tracking of where cells are relative to
     * the border.
     *
     * The `setRangeFormatWithBorder()` method is provided to simplify this
     * task. It allows you to specify one format for the cells and another for
     * the border.
     *
     * You should also consider formatting a range of cells as a Worksheet
     * Table may be a better option than simple cell formatting (see the
     * {@link Table} section of the documentation).
     *
     * Note, this method should **not** be used to set the formatting for an
     * entire worksheet since it would add an XML element for each of the 34
     * billion cells in the worksheet which would result in a very large and
     * slow output file. To set the format for the entire worksheet see the
     * {@link Worksheet#setColumnRangeFormat} method.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `cell_format`: The {@link Format} property for the cells in the range. If
     *   you don't require internal formatting you can use {@link Format | `new Format()`}.
     * - `border_format`: The {@link Format} property for the border. Only the
     *   {@link Format#setBorder} and {@link Format#setBorderColor} properties
     *   are used.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * The following example demonstrates setting the format of worksheet cells
     * separately from writing the cell data.
     *
     * ```ts
     * // Add some formats.
     * const innerBorder = new Format().setBorder("Thin");
     * const outerBorder = new Format().setBorder("Double");
     *
     * // Write an array of data.
     * const data = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     * worksheet.writeRowMatrix(1, 1, data);
     *
     * // Add formatting to the cells.
     * worksheet.setRangeFormatWithBorder(1, 1, 3, 5, innerBorder, outerBorder);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_range_format_with_border.png">
     */
    setRangeFormatWithBorder(first_row: number, first_col: number, last_row: number, last_col: number, cell_format: Format, border_format: Format): Worksheet;
    /**
     * Add formatting to a range of cells without overwriting the cell data.
     *
     * In Excel the data in a worksheet cell is comprised of a type, a value
     * and a format. When using `wasm-xlsxwriter` the type is inferred and the
     * value and format are generally written at the same time using methods
     * like {@link Worksheet#writeWithFormat}. However, if required you can
     * write the data separately and then add the format using methods like
     * `setRangeFormat()` or {@link Worksheet#setCellFormat} (see above).
     *
     * Although this method requires an additional step it allows for use cases
     * where it is easier to write a large amount of data in one go and then
     * figure out where formatting should be applied. See also the
     * documentation section on [Worksheet Cell
     * formatting](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#cell-formatting).
     *
     * For use cases where the cell formatting changes based on cell values
     * Conditional Formatting may be a better option (see [Working with
     * Conditional Formats](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/conditional_format/index.html)).
     *
     * Note, this method should **not** be used to set the formatting for an
     * entire worksheet since it would add an XML element for each of the 34
     * billion cells in the worksheet which would result in a very large and
     * slow output file. To set the format for the entire worksheet see the
     * {@link Worksheet#setColumnRangeFormat} method.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * The following example demonstrates setting the format of worksheet cells
     * separately from writing the cell data.
     *
     * ```ts
     * // Add a format.
     * const border = new Format().setBorder("Thin");
     *
     * // Write an array of data.
     * const data = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     * worksheet.writeRowMatrix(1, 1, data);
     *
     * // Add formatting to the cells.
     * worksheet.setRangeFormat(1, 1, 3, 5, border);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_range_format.png">
     */
    setRangeFormat(first_row: number, first_col: number, last_row: number, last_col: number, format: Format): Worksheet;
    /**
     * Set the columns to repeat at the left hand side of each printed page.
     *
     * For large Excel documents it is often desirable to have the first column
     * or columns of the worksheet print out at the left hand side of each
     * page.
     *
     * See the example below and the documentation on [Worksheet Page Setup -
     * Sheet](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---sheet).
     *
     * # Parameters
     *
     * - `first_col`: The first column of the range. (Zero indexed.)
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row or column is larger
     *   than the last row or column.
     *
     * # Examples
     *
     * The following example demonstrates setting the columns to repeat on each
     * printed page.
     *
     * ```ts
     * const worksheet1 = workbook.addWorksheet();
     * // Repeat the first column in the printed output.
     * worksheet1.setRepeatColumns(0, 0);
     *
     * const worksheet2 = workbook.addWorksheet();
     * // Repeat the first 2 columns in the printed output.
     * worksheet2.setRepeatColumns(0, 1);
     * ```
     *
     * Output file, page setup dialog for worksheet2:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_repeat_columns.png">
     */
    setRepeatColumns(first_col: number, last_col: number): Worksheet;
    /**
     * Set the number of rows to repeat at the top of each printed page.
     *
     * For large Excel documents it is often desirable to have the first row or
     * rows of the worksheet print out at the top of each page.
     *
     * See the example below and the documentation on [Worksheet Page Setup -
     * Sheet](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/worksheet/index.html#page-setup---sheet).
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (Zero indexed.)
     * - `last_row`: The last row of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * The following example demonstrates setting the rows to repeat on each
     * printed page.
     *
     * ```ts
     * const worksheet1 = workbook.addWorksheet();
     * // Repeat the first row in the printed output.
     * worksheet1.setRepeatRows(0, 0);
     *
     * const worksheet2 = workbook.addWorksheet();
     * // Repeat the first 2 rows in the printed output.
     * worksheet2.setRepeatRows(0, 1);
     * ```
     *
     * Output file, page setup dialog for worksheet2:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_repeat_rows.png">
     */
    setRepeatRows(first_row: number, last_row: number): Worksheet;
    /**
     * Display the worksheet cells from right to left for some versions of
     * Excel.
     *
     * The `setRightToLeft()` method is used to change the default direction
     * of the worksheet from left-to-right, with the A1 cell in the top left,
     * to right-to-left, with the A1 cell in the top right.
     *
     * This is useful when creating Arabic, Hebrew or other near or far eastern
     * worksheets that use right-to-left as the default direction.
     *
     * Depending on your use case, and text, you may also need to use the
     * {@link Format#setReadingDirection}
     * method to set the direction of the text within the cells.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates changing the default worksheet and
     * cell text direction changed from left-to-right to right-to-left, as
     * required by some middle eastern versions of Excel.
     *
     * ```ts
     * // Add the cell formats.
     * const formatLeftToRight = new Format().setReadingDirection(1);
     * const formatRightToLeft = new Format().setReadingDirection(2);
     *
     * // Add a worksheet in the standard left to right direction.
     * const worksheet1 = workbook.addWorksheet();
     *
     * // Make the column wider for clarity.
     * worksheet1.setColumnWidth(0, 25);
     *
     * // Standard direction:         | A1 | B1 | C1 | ...
     * worksheet1.write(0, 0, "نص عربي / English text");
     * worksheet1.writeWithFormat(1, 0, "نص عربي / English text", formatLeftToRight);
     * worksheet1.writeWithFormat(2, 0, "نص عربي / English text", formatRightToLeft);
     *
     * // Add a worksheet and change it to right to left direction.
     * const worksheet2 = workbook.addWorksheet();
     * worksheet2.setRightToLeft(true);
     *
     * // Make the column wider for clarity.
     * worksheet2.setColumnWidth(0, 25);
     *
     * // Right to left direction:    ... | C1 | B1 | A1 |
     * worksheet2.write(0, 0, "نص عربي / English text");
     * worksheet2.writeWithFormat(1, 0, "نص عربي / English text", formatLeftToRight);
     * worksheet2.writeWithFormat(2, 0, "نص عربي / English text", formatRightToLeft);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_right_to_left.png">
     */
    setRightToLeft(enable: boolean): Worksheet;
    /**
     * Set the format for a row of cells.
     *
     * The `setRowFormat()` method is used to change the default format of a
     * row. Any unformatted data written to that row will then adopt that
     * format. Formatted data written to the row will maintain its own cell
     * format. See the example below.
     *
     * A future version of this library may support automatic merging of
     * explicit cell formatting with the row formatting but that isn't
     * currently supported.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the format for a row in Excel.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Add for formats.
     * const boldFormat = new Format().setBold();
     * const redFormat = new Format().setFontColor("Red");
     *
     * // Set the row format.
     * worksheet.setRowFormat(1, redFormat);
     *
     * // Add some unformatted text that adopts the row format.
     * worksheet.writeString(1, 0, "Hello");
     *
     * // Add some formatted text that overrides the row format.
     * worksheet.writeStringWithFormat(1, 2, "Hello", boldFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_row_format.png">
     */
    setRowFormat(row: number, format: Format): Worksheet;
    /**
     * Set the height for a row of cells, in pixels.
     *
     * The `setRowHeightPixels()` method is used to change the default height of a
     * row. The height is specified in pixels, where the default
     * height is 20.
     *
     * To specify the height in Excel's character units use the
     * {@link Worksheet#setRowHeight} method.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `height`: The row height in pixels.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the height for a row in Excel.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Add some text.
     * worksheet.writeString(0, 0, "Normal");
     * worksheet.writeString(2, 0, "Taller");
     *
     * // Set the row height in pixels.
     * worksheet.setRowHeightPixels(2, 40);
     * ```
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_row_height.png">
     */
    setRowHeightPixels(row: number, height: number): Worksheet;
    /**
     * Set the height for a row of cells.
     *
     * The `setRowHeight()` method is used to change the default height of a
     * row. The height is specified in character units, where the default
     * height is 15. Excel allows height values in increments of 0.25.
     *
     * It is generally preferable to set the height in pixels using the
     * {@link Worksheet#setRowHeightPixels} method since it is more
     * precise.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `height`: The row height in character units.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the height for a row in
     * Excel.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Add some text.
     * worksheet.writeString(0, 0, "Normal");
     * worksheet.writeString(2, 0, "Taller");
     *
     * // Set the row height in Excel character units.
     * worksheet.setRowHeight(2, 30);
     * ```
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_row_height.png">
     */
    setRowHeight(row: number, height: number): Worksheet;
    /**
     * Hide a worksheet row.
     *
     * The `setRowHidden()` method is used to hide a row. This can be
     * used, for example, to hide intermediary steps in a complicated
     * calculation.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     *
     * # Examples
     *
     * The following example demonstrates hiding a worksheet row.
     *
     * ```ts
     * // Hide row 2 (with zero indexing).
     * worksheet.setRowHidden(1);
     *
     * worksheet.writeString(2, 0, "Row 2 is hidden");
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_row_hidden.png">
     */
    setRowHidden(row: number): Worksheet;
    /**
     * Unhide a user hidden worksheet row.
     *
     * The `setRowUnhidden()` method is used to unhide a previously hidden
     * row. This can occasionally be useful when used in conjunction with
     * autofilter rules.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row exceeds Excel's worksheet
     *   limits.
     */
    setRowUnhidden(row: number): Worksheet;
    /**
     * Set the option to turn on/off the screen gridlines.
     *
     * The `setScreenGridlines()` method is use to turn on/off gridlines on
     * displayed worksheet. It is on by default.
     *
     * To turn on/off the printed gridlines see the
     * {@link Worksheet#setPrintGridlines} method below.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is on by default.
     *
     * # Examples
     *
     * The following example demonstrates turn off the worksheet worksheet screen
     * gridlines.
     *
     * ```ts
     * worksheet.write(0, 0, "Hello");
     *
     * // Turn off the screen gridlines.
     * worksheet.setScreenGridlines(false);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_screen_gridlines.png">
     */
    setScreenGridlines(enable: boolean): Worksheet;
    /**
     * Set a worksheet tab as selected.
     *
     * The `setSelected()` method is used to indicate that a worksheet is
     * selected in a multi-sheet workbook.
     *
     * A selected worksheet has its tab highlighted. Selecting worksheets is a
     * way of grouping them together so that, for example, several worksheets
     * could be printed in one go. A worksheet that has been activated via the
     * {@link Worksheet#setActive} method will also appear as selected.
     *
     * Note, in "streaming" mode this method must be called before any data is
     * written to the worksheet.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates selecting worksheet in a workbook.
     * The active worksheet is selected by default so in this example the first
     * two worksheets are selected.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Worksheet.html#method.set_selected).
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_selected.png">
     */
    setSelected(enable: boolean): Worksheet;
    /**
     * Set the selected cell or cells in a worksheet.
     *
     * The `setSelection()` method can be used to specify which cell or range
     * of cells is selected in a worksheet. The most common requirement is to
     * select a single cell, in which case the `first_` and `last_` parameters
     * should be the same.
     *
     * The active cell within a selected range is determined by the order in
     * which `first_` and `last_` are specified.
     *
     * Only one range of cells can be selected. The default cell selection is
     * (0, 0, 0, 0), "A1".
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates selecting cells in worksheets. The order
     * of selection within the range depends on the order of `first` and `last`.
     *
     * ```ts
     * const worksheet1 = workbook.addWorksheet();
     * worksheet1.setSelection(3, 2, 3, 2);
     *
     * const worksheet2 = workbook.addWorksheet();
     * worksheet2.setSelection(3, 2, 6, 6);
     *
     * const worksheet3 = workbook.addWorksheet();
     * worksheet3.setSelection(6, 6, 3, 2);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_selection.png">
     */
    setSelection(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * Set the color of the worksheet tab.
     *
     * The `setTabColor()` method can be used to change the color of the
     * worksheet tab. This is useful for highlighting the important tab in a
     * group of worksheets.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `color`: The tab color property defined by a {@link Color} enum
     *   value.
     *
     * # Examples
     *
     * The following example demonstrates set the tab color of worksheets.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Worksheet.html#method.set_tab_color).
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_set_tab_color.png">
     */
    setTabColor(color: Color | number | (string & {})): Worksheet;
    /**
     * Set the first visible cell at the top left of a worksheet.
     *
     * This `setTopLeftCell()` method can be used to set the top leftmost
     * visible cell in the worksheet.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates setting the top and leftmost visible
     * cell in the worksheet. Often used in conjunction with `setSelection()`
     * to activate the same cell.
     *
     * ```ts
     * // Set top-left cell to AA32.
     * worksheet.setTopLeftCell(31, 26);
     *
     * // Also make this the active/selected cell.
     * worksheet.setSelection(31, 26, 31, 26);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_top_left_cell.png">
     */
    setTopLeftCell(row: number, col: number): Worksheet;
    /**
     * Set the worksheet name used in VBA macros.
     *
     * This method can be used to set the VBA name for the worksheet. This is
     * sometimes required when a VBA macro included via
     * `Workbook.addVbaProject()`
     * makes reference to the worksheet with a name other than the default
     * Excel VBA names of `Sheet1`, `Sheet2`, etc.
     *
     * See also the
     * {@link Workbook#setVbaName} method for
     * setting the workbook VBA name.
     *
     * The name must be a valid Excel VBA object name as defined by the
     * following rules:
     *
     * - The name must be less than 32 characters.
     * - The name can only contain word characters: letters, numbers and
     *   underscores.
     * - The name must start with a letter.
     * - The name cannot be blank.
     *
     * The name must be also be unique across the worksheets in the workbook.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `name`: The vba name. It must follow the Excel rules, shown above.
     *
     * # Errors
     *
     * - `"VbaNameError"` - The name doesn't meet one of Excel's
     *   criteria, shown above.
     */
    setVbaName(name: string): Worksheet;
    /**
     * Set the vertical page breaks on a worksheet.
     *
     * The `setVerticalPageBreaks()` method adds vertical page breaks to a
     * worksheet. This is much less common than the
     * {@link Worksheet#setPageBreaks} method shown above.
     *
     * # Parameters
     *
     * - `breaks`: A list of one or more column numbers where the page breaks
     *   occur.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"ParameterError"` - The number of page breaks exceeds
     *   Excel's limit of 1023 page breaks.
     */
    setVerticalPageBreaks(breaks: number[]): Worksheet;
    /**
     * Hide a worksheet. Can only be unhidden in Excel by VBA.
     *
     * The `setVeryHidden()` method can be used to hide a worksheet similar
     * to the {@link Worksheet#setHidden} method. The difference is that the
     * worksheet cannot be unhidden in the the Excel user interface. The Excel
     * worksheet `xlSheetVeryHidden` option can only be unset programmatically
     * by VBA.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     */
    setVeryHidden(enable: boolean): Worksheet;
    /**
     * Set the page view mode to normal layout.
     *
     * This method is used to display the worksheet in “View -> Normal”
     * mode. This is the default.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     */
    setViewNormal(): Worksheet;
    /**
     * Set the page view mode to page break preview.
     *
     * This method is used to display the worksheet in “View -> Page Break
     * Preview” mode.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     */
    setViewPageBreakPreview(): Worksheet;
    /**
     * Set the page view mode to page layout.
     *
     * This method is used to display the worksheet in “View -> Page Layout”
     * mode.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     */
    setViewPageLayout(): Worksheet;
    /**
     * Set a chartsheet to automatically zoom to fit the screen.
     *
     * The `setZoomToFit()` method only has an effect on a
     * Chartsheet object. It ensures that the
     * chartsheet is zoomed automatically by Excel to fit the screen even when
     * the window is resized.
     *
     * This method doesn't have an effect on a standard worksheet.
     *
     * # Parameters
     *
     * - `enable`: A boolean value to enable or disable the zoom to fit.
     */
    setZoomToFit(enable: boolean): Worksheet;
    /**
     * Set the worksheet zoom factor.
     *
     * Set the worksheet zoom factor in the range 10 <= zoom <= 400.
     *
     * The default zoom level is 100. The `setZoom()` method does not affect
     * the scale of the printed page in Excel. For that you should use
     * {@link Worksheet#setPrintScale}.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * - `zoom`: The worksheet zoom level.
     *
     * # Examples
     *
     * The following example demonstrates setting the worksheet zoom level.
     *
     * ```ts
     * worksheet.writeString(0, 0, "Hello");
     * worksheet.setZoom(200);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_set_zoom.png">
     */
    setZoom(zoom: number): Worksheet;
    /**
     * Make all worksheet notes visible when the file loads.
     *
     * By default Excel hides cell notes until the user mouses over the parent
     * cell. However, if required you can make all worksheet notes visible when
     * the worksheet loads. You can also make individual notes visible using
     * the {@link Note#setVisible} method.
     *
     * # Parameters
     *
     * - `enable`: Turn the property on/off. It is off by default.
     *
     * # Examples
     *
     * The following example demonstrates adding notes to a worksheet and
     * setting the worksheet property to make them all visible.
     *
     * ```ts
     * // Create a new note.
     * const note = new Note("Some text for the note");
     *
     * // Add the note to some worksheet cells.
     * worksheet.insertNote(1, 0, note);
     * worksheet.insertNote(3, 3, note);
     * worksheet.insertNote(6, 0, note);
     * worksheet.insertNote(8, 3, note);
     *
     * // Display all the notes in the worksheet.
     * worksheet.showAllNotes(true);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_show_all_notes.png">
     */
    showAllNotes(enable: boolean): Worksheet;
    /**
     * Unprotect a range of cells in a protected worksheet, with options.
     *
     * This method is similar to {@link Worksheet#unprotectRange}, see above,
     * expect that it allows you to specify two additional parameters to set
     * the name of the range (instead of the default `Range1` .. `RangeN`) and
     * also a optional weak password (see
     * {@link Worksheet#protectWithPassword} for an explanation of what weak
     * means here).
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `name`: The name of the range instead of `RangeN`. Can be blank if not
     *   required.
     * - `password`: The password to prevent modification of the range. Can be
     *   blank if not required.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * The following example demonstrates unprotecting ranges in a protected
     * worksheet, with additional options.
     *
     * ```ts
     * // Protect the worksheet from modification.
     * worksheet.protect();
     *
     * // Unprotect range D4:F10 and give it a user defined name.
     * worksheet.unprotectRangeWithOptions(4, 3, 9, 5, "MyRange", "");
     * ```
     *
     * Dialog from the output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_unprotect_range_with_options.png">
     */
    unprotectRangeWithOptions(first_row: number, first_col: number, last_row: number, last_col: number, name: string, password: string): Worksheet;
    /**
     * Unprotect a range of cells in a protected worksheet.
     *
     * As shown in the example for the {@link Worksheet#protect} method it is
     * possible to unprotect a cell by setting the format `unprotect` property.
     * Excel also offers an interface to unprotect larger ranges of cells. This
     * is replicated in `wasm-xlsxwriter` using the `unprotectRange()` method,
     * see the example below.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * The following example demonstrates unprotecting ranges in a protected
     * worksheet.
     *
     * ```ts
     * // Protect the worksheet from modification.
     * worksheet.protect();
     *
     * // Unprotect range D4:F10.
     * worksheet.unprotectRange(4, 3, 9, 5);
     *
     * // Unprotect single cell B3 by repeating (row, col).
     * worksheet.unprotectRange(2, 1, 2, 1);
     * ```
     *
     * Dialog from the output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_unprotect_range.png">
     */
    unprotectRange(first_row: number, first_col: number, last_row: number, last_col: number): Worksheet;
    /**
     * Enable the Excel 2010 `x14ac` worksheet extensions.
     *
     * Add `x14ac:dyDescent` attributes to the worksheet for increased fidelity
     * with the Excel 2010+ worksheet format. This isn't generally required by
     * end users.
     *
     * Note, in "streaming" mode this method must be called before any data
     * is written to the worksheet.
     *
     * # Parameters
     *
     * `enable` - Turn the property on/off. It is off by default.
     */
    useX14Extensions(enable: boolean): Worksheet;
    /**
     * Write a formatted array formula to a worksheet cell.
     *
     * Write an array formula with formatting to a worksheet cell. The format
     * is set via a {@link Format} class which can control the font or color or
     * properties such as bold and italic.
     *
     * The `writeArray()` method writes an array formula to a cell
     * range. In Excel an array formula is a formula that performs a
     * calculation on a range of values. It can return a single value or a
     * range/"array" of values.
     *
     * An array formula is displayed with a pair of curly brackets around the
     * formula like this: `{=SUM(A1:B1*A2:B2)}`. The `writeArray()`
     * method doesn't require actually require these so you can omit them in
     * the formula, and the equal sign, if you wish like this:
     * `SUM(A1:B1*A2:B2)`.
     *
     * For array formulas that return a range of values you must specify the
     * range that the return values will be written to with the `first_` and
     * `last_` parameters. If the array formula returns a single value then the
     * first_ and last_ parameters should be the same, as shown in the example
     * below.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `formula`: The formula to write to the cell as a string or {@link Formula}.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * The following example demonstrates writing an array formula with
     * formatting to a worksheet.
     *
     * ```ts
     * // Write an array formula that returns a single value.
     * worksheet.writeArrayFormulaWithFormat(0, 0, 0, 0, "{=SUM(B1:C1*B2:C2)}", bold);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_array_formula_with_format.png">
     */
    writeArrayFormulaWithFormat(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * Write an  array formula to a worksheet cell.
     *
     * The `writeArrayFormula()` method writes an array formula to a
     * cell range. In Excel an array formula is a formula that performs a
     * calculation on a range of values. It can return a single value or a
     * range/"array" of values.
     *
     * An array formula is displayed with a pair of curly brackets around the
     * formula like this: `{=SUM(A1:B1*A2:B2)}`. The `writeArray()`
     * method doesn't require actually require these so you can omit them in
     * the formula, and the equal sign, if you wish like this:
     * `SUM(A1:B1*A2:B2)`.
     *
     * For array formulas that return a range of values you must specify the
     * range that the return values will be written to with the `first_` and
     * `last_` parameters. If the array formula returns a single value then the
     * first_ and last_ parameters should be the same, as shown in the example
     * below.
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `formula`: The formula to write to the cell as a string or {@link Formula}.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row or column is larger
     *   than the last row or column.
     *
     * # Examples
     *
     * The following example demonstrates writing an array formulas to a
     * worksheet.
     *
     * ```ts
     * // Write an array formula that returns a single value.
     * worksheet.writeArrayFormula(0, 0, 0, 0, "{=SUM(B1:C1*B2:C2)}");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_array_formula.png">
     */
    writeArrayFormula(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula): Worksheet;
    /**
     * Write a blank formatted worksheet cell.
     *
     * Write a blank cell with formatting to a worksheet cell. The format is
     * set via a {@link Format} class.
     *
     * Excel differentiates between an “Empty” cell and a “Blank” cell. An
     * “Empty” cell is a cell which doesn’t contain data or formatting whilst a
     * “Blank” cell doesn’t contain data but does contain formatting. Excel
     * stores “Blank” cells but ignores “Empty” cells.
     *
     * The most common case for a formatted blank cell is to write a background
     * or a border, see the example below.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing a blank cell with formatting,
     * i.e., a cell that has no data but does have formatting.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * const format1 = new Format().setBackgroundColor("Yellow");
     *
     * const format2 = new Format().setBackgroundColor("Yellow").setBorder("Thin");
     *
     * worksheet.writeBlank(1, 1, format1);
     * worksheet.writeBlank(3, 1, format2);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_blank.png">
     */
    writeBlank(row: number, col: number, format: Format): Worksheet;
    /**
     * Write a formatted boolean value to a worksheet cell.
     *
     * Write a boolean value with formatting to a worksheet cell. The format is set
     * via a {@link Format} class which can control the numerical formatting of
     * the number, for example as a currency or a percentage value, or the
     * visual format, such as bold and italic text.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `boolean`: The boolean value to write to the cell.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted boolean values to a
     * worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * worksheet.writeBooleanWithFormat(0, 0, true, bold);
     * worksheet.writeBooleanWithFormat(1, 0, false, bold);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_boolean_with_format.png">
     */
    writeBooleanWithFormat(row: number, col: number, boolean: boolean, format: Format): Worksheet;
    /**
     * Write an unformatted boolean value to a cell.
     *
     * Write an unformatted Excel boolean value to a worksheet cell.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `boolean`: The boolean value to write to the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing boolean values to a worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * worksheet.writeBoolean(0, 0, true);
     * worksheet.writeBoolean(1, 0, false);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_boolean.png">
     */
    writeBoolean(row: number, col: number, boolean: boolean): Worksheet;
    /**
     * Write an array of column arrays to a worksheet.
     *
     * Write an array of column arrays horizontally rightwards starting from
     * the initial `row, col` cell.
     *
     * This methods works for 2D arrays or array-like data structures that
     * implement `IntoIterator` and that contain a data type that implements
     * `IntoExcelData`.
     *
     * See also {@link Worksheet#writeRowMatrix} for a similar function that
     * works in an orthogonal direction.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: 2D arrays or array-like data structures that implement
     *   `IntoIterator` and that contain a data type that implements
     *   `IntoExcelData`.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     *
     * # Examples
     *
     * The following example demonstrates writing an array of column arrays to
     * a worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Some array data to write.
     * const data = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     *
     * // Write the array data as a series of columns.
     * worksheet.writeColumnMatrix(0, 0, data);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_column_matrix.png">
     */
    writeColumnMatrix(row: number, col: number, data: ExcelDataMatrix): Worksheet;
    /**
     * Write an array like data structure as a column of data to a worksheet, with
     * formatting.
     *
     * This method is similar to {@link Worksheet#writeColumn} except you can also
     * specify a format for the data.
     *
     * See {@link Worksheet#writeColumn} above for details.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: Arrays or array-like data structures that implement
     *   `IntoIterator` and that contain a data type that implements
     *   `IntoExcelData`.
     * - `format`: The {@link Format} property for the data.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     */
    writeColumnWithFormat(row: number, col: number, data: ExcelDataArray, format: Format): Worksheet;
    /**
     * Write an array like data structure as a column of data to a worksheet.
     *
     * Write an array of data vertically downwards starting from the initial
     * `row, col` cell.
     *
     * This methods works for arrays or array-like data structures that
     * implement `IntoIterator` and that contain a data type that implements
     * `IntoExcelData`.
     *
     * See also {@link Worksheet#writeRow} for a similar function that works in
     * an orthogonal direction.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: Arrays or array-like data structures that implement
     *   `IntoIterator` and that contain a data type that implements
     *   `IntoExcelData`.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     *
     * # Examples
     *
     * The following example demonstrates writing an array of data as a column
     * to a worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Some array data to write.
     * const data = [1, 2, 3, 4, 5];
     *
     * // Write the array data as a column.
     * worksheet.writeColumn(0, 0, data);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_column.png">
     */
    writeColumn(row: number, col: number, data: ExcelDataArray): Worksheet;
    /**
     * Write a formatted date and/or time to a worksheet cell.
     *
     * The method method writes dates/times that implements `IntoExcelDateTime`
     * to a worksheet cell.
     *
     * The date/time types supported are:
     * - {@link ExcelDateTime}.
     *
     * If the `chrono` feature is enabled you can use the following types:
     *
     * If the `jiff` feature is enabled you can use the following types:
     *
     * Excel stores dates and times as a floating point number with a number
     * format to defined how it is displayed. The number format is set via a
     * {@link Format} class which can also control visual formatting such as bold
     * and italic text.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `datetime`: A date/time instance that implements `IntoExcelDateTime`.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing formatted datetimes in an
     * Excel worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("dd/mm/yyyy hh:mm");
     * const format2 = new Format().setNumFormat("mm/dd/yyyy hh:mm");
     * const format3 = new Format().setNumFormat("yyyy-mm-ddThh:mm:ss");
     * const format4 = new Format().setNumFormat("ddd dd mmm yyyy hh:mm");
     * const format5 = new Format().setNumFormat("dddd, mmmm dd, yyyy hh:mm");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a datetime object.
     * const datetime = ExcelDateTime.fromYmd(2023, 1, 25).andHms(12, 30, 0);
     *
     * // Write the datetime with different Excel formats.
     * worksheet.writeDatetimeWithFormat(0, 0, datetime, format1);
     * worksheet.writeDatetimeWithFormat(1, 0, datetime, format2);
     * worksheet.writeDatetimeWithFormat(2, 0, datetime, format3);
     * worksheet.writeDatetimeWithFormat(3, 0, datetime, format4);
     * worksheet.writeDatetimeWithFormat(4, 0, datetime, format5);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_datetime.png">
     *
     * The following example demonstrates writing formatted dates in an Excel
     * worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Create some formats to use with the dates below.
     * const format1 = new Format().setNumFormat("dd/mm/yyyy");
     * const format2 = new Format().setNumFormat("mm/dd/yyyy");
     * const format3 = new Format().setNumFormat("yyyy-mm-dd");
     * const format4 = new Format().setNumFormat("ddd dd mmm yyyy");
     * const format5 = new Format().setNumFormat("dddd, mmmm dd, yyyy");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a date object.
     * const date = ExcelDateTime.fromYmd(2023, 1, 25);
     *
     * // Write the date with different Excel formats.
     * worksheet.writeDatetimeWithFormat(0, 0, date, format1);
     * worksheet.writeDatetimeWithFormat(1, 0, date, format2);
     * worksheet.writeDatetimeWithFormat(2, 0, date, format3);
     * worksheet.writeDatetimeWithFormat(3, 0, date, format4);
     * worksheet.writeDatetimeWithFormat(4, 0, date, format5);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_date.png">
     *
     * The following example demonstrates writing formatted times in an Excel
     * worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Create some formats to use with the times below.
     * const format1 = new Format().setNumFormat("h:mm");
     * const format2 = new Format().setNumFormat("hh:mm");
     * const format3 = new Format().setNumFormat("hh:mm:ss");
     * const format4 = new Format().setNumFormat("hh:mm:ss.000");
     * const format5 = new Format().setNumFormat("h:mm AM/PM");
     *
     * // Set the column width for clarity.
     * worksheet.setColumnWidth(0, 30);
     *
     * // Create a time object.
     * const time = ExcelDateTime.fromHmsMilli(2, 59, 3, 456);
     *
     * // Write the time with different Excel formats.
     * worksheet.writeDatetimeWithFormat(0, 0, time, format1);
     * worksheet.writeDatetimeWithFormat(1, 0, time, format2);
     * worksheet.writeDatetimeWithFormat(2, 0, time, format3);
     * worksheet.writeDatetimeWithFormat(3, 0, time, format4);
     * worksheet.writeDatetimeWithFormat(4, 0, time, format5);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_time.png">
     */
    writeDatetimeWithFormat(row: number, col: number, datetime: Date | ExcelDateTime, format: Format): Worksheet;
    /**
     * Write an unformatted date and/or time to a worksheet cell.
     *
     * In general an unformatted date/time isn't very useful since a date in
     * Excel without a format is just a number. However, this method is
     * provided for cases where an implicit format is derived from the column
     * or row format.
     *
     * However, for most use cases you should use the
     * [`writeDatetimeWithFormat()`]
     * method with an explicit format.
     *
     * The date/time types supported are:
     * - {@link ExcelDateTime}.
     *
     * If the `chrono` feature is enabled you can use the following types:
     *
     * If the `jiff` feature is enabled you can use the following types:
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `datetime`: A date/time instance that implements
     *   `IntoExcelDateTime`.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing datetimes that take an
     * implicit format from the column formatting.
     *
     * ```ts
     * // Create some formats to use with the datetimes below.
     * const format1 = new Format().setNumFormat("dd/mm/yyyy hh:mm");
     * const format2 = new Format().setNumFormat("mm/dd/yyyy hh:mm");
     * const format3 = new Format().setNumFormat("yyyy-mm-ddThh:mm:ss");
     *
     * // Set the column formats.
     * worksheet.setColumnFormat(0, format1);
     * worksheet.setColumnFormat(1, format2);
     * worksheet.setColumnFormat(2, format3);
     *
     * // Set the column widths for clarity.
     * worksheet.setColumnWidth(0, 20);
     * worksheet.setColumnWidth(1, 20);
     * worksheet.setColumnWidth(2, 20);
     *
     * // Create a datetime object.
     * const datetime = ExcelDateTime.fromYmd(2023, 1, 25).andHms(12, 30, 0);
     *
     * // Write the datetime without a formats. The dates will get the column
     * // format instead.
     * worksheet.writeDatetime(0, 0, datetime);
     * worksheet.writeDatetime(0, 1, datetime);
     * worksheet.writeDatetime(0, 2, datetime);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_datetime_v2.png">
     */
    writeDatetime(row: number, col: number, datetime: Date | ExcelDateTime): Worksheet;
    /**
     * Write a formatted dynamic array formula to a worksheet cell or range of
     * cells.
     *
     * The `writeDynamicArrayFormulaWithFormat()` function writes an Excel
     * 365 dynamic array formula to a cell range. Some examples of functions
     * that return dynamic arrays are:
     *
     * - `FILTER()`
     * - `RANDARRAY()`
     * - `SEQUENCE()`
     * - `SORTBY()`
     * - `SORT()`
     * - `UNIQUE()`
     * - `XLOOKUP()`
     * - `XMATCH()`
     *
     * The format is set via a {@link Format} class which can control the font or
     * color or properties such as bold and italic.
     *
     * For array formulas that return a range of values you must specify the
     * range that the return values will be written to with the `first_` and
     * `last_` parameters. If the array formula returns a single value then the
     * first_ and last_ parameters should be the same, as shown in the example
     * below or use the {@link Worksheet#writeDynamicFormulaWithFormat}
     * method.
     *
     * For more details see the `wasm-xlsxwriter` documentation section on
     * [Dynamic Array support] and the [Dynamic array formulas] example.
     *
     * [Dynamic Array support]:
     *     https://rustxlsxwriter.github.io/formulas/dynamic_arrays.html
     * [Dynamic array formulas]:
     *     https://rustxlsxwriter.github.io/examples/dynamic_arrays.html
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `formula`: The formula to write to the cell as a string or
     *   {@link Formula}.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row or column is larger
     *   than the last row or column.
     *
     * # Examples
     *
     * The following example demonstrates a static function which generally
     * returns one value turned into a dynamic array function which returns a
     * range of values.
     *
     * ```ts
     * worksheet.writeDynamicArrayFormulaWithFormat(0, 1, 0, 1, "=LEN(A1:A3)", bold);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_dynamic_array_formula_with_format.png">
     */
    writeDynamicArrayFormulaWithFormat(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * Write a dynamic array formula to a worksheet cell or range of cells.
     *
     * The `writeDynamicArrayFormula()` function writes an Excel 365
     * dynamic array formula to a cell range. Some examples of functions that
     * return dynamic arrays are:
     *
     * - `FILTER()`
     * - `RANDARRAY()`
     * - `SEQUENCE()`
     * - `SORTBY()`
     * - `SORT()`
     * - `UNIQUE()`
     * - `XLOOKUP()`
     * - `XMATCH()`
     *
     * For more details see the `wasm-xlsxwriter` documentation section on
     * [Dynamic Array support] and the [Dynamic array formulas] example.
     *
     * [Dynamic Array support]:
     *     https://rustxlsxwriter.github.io/formulas/dynamic_arrays.html
     * [Dynamic array formulas]:
     *     https://rustxlsxwriter.github.io/examples/dynamic_arrays.html
     *
     * # Parameters
     *
     * - `first_row`: The first row of the range. (All zero indexed.)
     * - `first_col`: The first column of the range.
     * - `last_row`: The last row of the range.
     * - `last_col`: The last column of the range.
     * - `formula`: The formula to write to the cell as a string or {@link Formula}.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"RowColumnOrderError"` - First row greater than the last
     *   row.
     *
     * # Examples
     *
     * The following example demonstrates a static function which generally
     * returns one value turned into a dynamic array function which returns a
     * range of values.
     *
     * ```ts
     * worksheet.writeDynamicArrayFormula(0, 1, 0, 1, "=LEN(A1:A3)");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_dynamic_array_formula.png">
     */
    writeDynamicArrayFormula(first_row: number, first_col: number, last_row: number, last_col: number, formula: string | Formula): Worksheet;
    /**
     * Write a formatted dynamic formula to a worksheet cell.
     *
     * The `writeDynamicFormulaWithFormat()` method is similar to the
     * {@link Worksheet#writeDynamicArrayFormulaWithFormat} method, shown
     * above, except that it writes a dynamic array formula to a single cell,
     * rather than a range. This is a syntactic shortcut since the array range
     * isn't generally known for a dynamic range and specifying the initial
     * cell is sufficient for Excel.
     *
     * For more details see the `wasm-xlsxwriter` documentation section on
     * [Dynamic Array support] and the [Dynamic array formulas] example.
     *
     * [Dynamic Array support]:
     *     https://rustxlsxwriter.github.io/formulas/dynamic_arrays.html
     * [Dynamic array formulas]:
     *     https://rustxlsxwriter.github.io/examples/dynamic_arrays.html
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `formula`: The formula to write to the cell as a string or
     *   {@link Formula}.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     */
    writeDynamicFormulaWithFormat(row: number, col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * Write a dynamic formula to a worksheet cell.
     *
     * The `writeDynamicFormula()` method is similar to the
     * {@link Worksheet#writeDynamicArrayFormula} method, shown above, except
     * that it writes a dynamic array formula to a single cell, rather than a
     * range. This is a syntactic shortcut since the array range isn't
     * generally known for a dynamic range and specifying the initial cell is
     * sufficient for Excel.
     *
     * For more details see the `wasm-xlsxwriter` documentation section on
     * [Dynamic Array support] and the [Dynamic array formulas] example.
     *
     * [Dynamic Array support]:
     *     https://rustxlsxwriter.github.io/formulas/dynamic_arrays.html
     * [Dynamic array formulas]:
     *     https://rustxlsxwriter.github.io/examples/dynamic_arrays.html
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `formula`: The formula to write to the cell as a string or
     *   {@link Formula}.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     */
    writeDynamicFormula(row: number, col: number, formula: string | Formula): Worksheet;
    /**
     * Write a formatted formula to a worksheet cell.
     *
     * Write a formula with formatting to a worksheet cell. The format is set
     * via a {@link Format} class which can control the font or color or
     * properties such as bold and italic.
     *
     * See also the documentation on working with formulas at {@link Formula}.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `formula`: The formula to write to the cell as a string or {@link Formula}.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing formulas with formatting to a
     * worksheet.
     *
     * ```ts
     * // Create some formats to use in the worksheet.
     * const boldFormat = new Format().setBold();
     * const italicFormat = new Format().setItalic();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some formulas with formatting.
     * worksheet.writeFormulaWithFormat(0, 0, "=1+2+3", boldFormat);
     * worksheet.writeFormulaWithFormat(1, 0, "=A1*2", boldFormat);
     * worksheet.writeFormulaWithFormat(2, 0, "=SIN(PI()/4)", italicFormat);
     * worksheet.writeFormulaWithFormat(3, 0, "=AVERAGE(1, 2, 3, 4)", italicFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_formula_with_format.png">
     */
    writeFormulaWithFormat(row: number, col: number, formula: string | Formula, format: Format): Worksheet;
    /**
     * Write an unformatted formula to a worksheet cell.
     *
     * Write an unformatted Excel formula to a worksheet cell. See also the
     * documentation on working with formulas at {@link Formula}.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `formula`: The formula to write to the cell as a string or {@link Formula}.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing formulas with formatting to a
     * worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some formulas to the worksheet.
     * worksheet.writeFormula(0, 0, "=B3 + B4");
     * worksheet.writeFormula(1, 0, "=SIN(PI()/4)");
     * worksheet.writeFormula(2, 0, "=SUM(B1:B5)");
     * worksheet.writeFormula(3, 0, "=IF(A3>1,\"Yes\", \"No\")");
     * worksheet.writeFormula(4, 0, "=AVERAGE(1, 2, 3, 4)");
     * worksheet.writeFormula(5, 0, "=DATEVALUE(\"1-Jan-2023\")");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_formula.png">
     */
    writeFormula(row: number, col: number, formula: string | Formula): Worksheet;
    /**
     * Write a formatted number to a worksheet cell.
     *
     * Write a number with formatting to a worksheet cell. The format is set
     * via a {@link Format} class which can control the numerical formatting of
     * the number, for example as a currency or a percentage value, or the
     * visual format, such as bold and italic text.
     *
     * All numerical values in Excel are stored as [IEEE 754] Doubles which are
     * the equivalent of rust's `number` type. This method will accept any rust
     * type that will convert `Into` a f64. These include i8, u8, i16, u16,
     * i32, u32 and f32 but not i64 or u64, see below.
     *
     * IEEE 754 Doubles and f64 have around 15 digits of precision. Anything
     * beyond that cannot be stored as a number by Excel without a loss of
     * precision and may need to be stored as a string instead.
     *
     * [IEEE 754]: https://en.wikipedia.org/wiki/IEEE_754
     *
     * For i64/u64 you can cast the numbers `as f64` which will allow you to
     * store the number with a loss of precision outside Excel's integer range
     * of +/- 999,999,999,999,999 (15 digits).
     *
     * Excel doesn't have handling for NaN or INF floating point numbers. These
     * will be stored as the strings "NAN", "INF", and "-INF" strings or the
     * values set with {@link Worksheet#setNanValue},
     * {@link Worksheet#setInfinityValue} or
     * {@link Worksheet#setNegInfinityValue}.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `number`: The number to write to the cell.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates setting different formatting for
     * numbers in an Excel worksheet.
     *
     * ```ts
     * const workbook = new Workbook();
     *
     * // Create some formats to use with the numbers below.
     * const numberFormat = new Format().setNumFormat("#,##0.00");
     * const currencyFormat = new Format().setNumFormat("€#,##0.00");
     * const percentageFormat = new Format().setNumFormat("0.0%");
     * const boldItalicFormat = new Format().setBold().setItalic();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * worksheet.writeNumberWithFormat(0, 0, 1234.5, numberFormat);
     * worksheet.writeNumberWithFormat(1, 0, 1234.5, currencyFormat);
     * worksheet.writeNumberWithFormat(2, 0, 0.3300, percentageFormat);
     * worksheet.writeNumberWithFormat(3, 0, 1234.5, boldItalicFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_number_with_format.png">
     */
    writeNumberWithFormat(row: number, col: number, number: number, format: Format): Worksheet;
    /**
     * Write an unformatted number to a cell.
     *
     * Write an unformatted number to a worksheet cell. To write a formatted
     * number see the {@link Worksheet#writeNumberWithFormat} method below.
     *
     * All numerical values in Excel are stored as [IEEE 754] Doubles which are
     * the equivalent of rust's `number` type. This method will accept any rust
     * type that will convert `Into` a f64. These include i8, u8, i16, u16,
     * i32, u32 and f32 but not i64 or u64, see below.
     *
     * IEEE 754 Doubles and f64 have around 15 digits of precision. Anything
     * beyond that cannot be stored as a number by Excel without a loss of
     * precision and may need to be stored as a string instead.
     *
     * [IEEE 754]: https://en.wikipedia.org/wiki/IEEE_754
     *
     * For i64/u64 you can cast the numbers `as f64` which will allow you to
     * store the number with a loss of precision outside Excel's integer range
     * of +/- 999,999,999,999,999 (15 digits).
     *
     * Excel doesn't have handling for NaN or INF floating point numbers. These
     * will be stored as the strings "NAN", "INF", and "-INF" strings or the
     * values set with {@link Worksheet#setNanValue},
     * {@link Worksheet#setInfinityValue} or
     * {@link Worksheet#setNegInfinityValue}.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `number`: The number to write to the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     *
     * # Examples
     *
     * The following example demonstrates writing unformatted numbers to an
     * Excel worksheet. Any numeric type that will convert `Into` f64 can be
     * transferred to Excel.
     *
     * ```ts
     * const workbook = new Workbook();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some different Rust number types to a worksheet.
     * worksheet.writeNumber(0, 0, 1);
     * worksheet.writeNumber(1, 0, 2);
     * worksheet.writeNumber(2, 0, 3);
     * worksheet.writeNumber(3, 0, 4);
     * worksheet.writeNumber(4, 0, 5);
     *
     * // Write some numbers with implicit types.
     * worksheet.writeNumber(5, 0, 1234);
     * worksheet.writeNumber(6, 0, 1234.5);
     *
     * // Note Excel normally ignores trailing decimal zeros
     * // when the number is unformatted.
     * worksheet.writeNumber(7, 0, 1234.50000);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_number.png">
     */
    writeNumber(row: number, col: number, number: number): Worksheet;
    /**
     * Write a "rich" string with multiple formats to a worksheet cell, with an
     * additional cell format.
     *
     * The `writeRichStringWithFormat()` method is used to write strings
     * with multiple font formats within the string. For example strings like
     * "This is **bold** and this is *italic*". It also allows you to add an
     * additional {@link Format} to the cell so that you can, for example, center
     * the text in the cell.
     *
     * The syntax for creating and using `(&Format, &str)` tuples to create the
     * rich string is shown above in {@link Worksheet#writeRichString}.
     *
     * For strings with a single format you can use the more common
     * {@link Worksheet#writeStringWithFormat} method.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `rich_string`: An array reference of `(&Format, &str)` tuples. See the
     *   Errors section below for the restrictions.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     * - `"ParameterError"` - The following error cases will raise a
     *   `ParameterError` error:
     *   * If any of the str elements is empty. Excel doesn't allow this.
     *   * If there isn't at least one `(&Format, &str)` tuple element in the
     *     `rich_string` parameter array. Strictly speaking there should be at
     *     least 2 tuples to make a rich string, otherwise it is just a normal
     *     formatted string. However, Excel allows it.
     *
     * # Examples
     *
     * The following example demonstrates writing a "rich" string with multiple
     * formats, and an additional cell format.
     *
     * ```ts
     * // Add some formats to use in the rich strings.
     * const default_ = new Format();
     * const red = new Format().setFontColor("Red");
     * const blue = new Format().setFontColor("Blue");
     *
     * // Write a rich strings with multiple formats.
     * const segments: [Format, string][] = [[default_, "This is "], [red, "red"], [default_, " and this is "], [blue, "blue"]];
     * worksheet.writeRichString(0, 0, segments);
     *
     * // Add an extra format to use for the entire cell.
     * const center = new Format().setAlign("Center");
     *
     * // Write the rich string again with the cell format.
     * worksheet.writeRichStringWithFormat(2, 0, segments, center);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_rich_string_with_format.png">
     */
    writeRichStringWithFormat(row: number, col: number, rich_string: RichString | [Format, string][], format: Format): Worksheet;
    /**
     * Write a "rich" string with multiple formats to a worksheet cell.
     *
     * The `writeRichString()` method is used to write strings with multiple
     * font formats within the string. For example strings like "This is
     * **bold** and this is *italic*". For strings with a single format you can
     * use the more common {@link Worksheet#writeStringWithFormat} method.
     *
     * The basic rule is to break the string into pairs of {@link Format} and
     * `string` fragments. So if we look at the above string again:
     *
     * &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;This is **bold** and this is
     * *italic*
     *
     * The would be broken down into 4 fragments:
     *
     * ```text
     *      default: |This is |
     *      bold:    |bold|
     *      default: | and this is |
     *      italic:  |italic|
     * ```
     *
     * This should then be converted to an array of {@link Format} and `string`
     * tuples:
     *
     * ```text
     *     let segments = [
     *        (&default, "This is "),
     *        (&red,     "red"),
     *        (&default, " and this is "),
     *        (&blue,    "blue"),
     *     ];
     * ```
     *
     * See the full example below.
     *
     * For the default format segments you can use {@link Format | `new Format()`}.
     *
     * Note, only the Font elements of the {@link Format} are used by Excel in rich
     * strings. For example it isn't possible in Excel to highlight part of the
     * string with a yellow background. It is possible to have a yellow
     * background for the entire cell or to format other cell properties using
     * an additional {@link Format} object and the
     * {@link Worksheet#writeRichStringWithFormat} method, see below.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `rich_string`: An array reference of `(&Format, &str)` tuples. See the
     *   Errors section below for the restrictions.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     * - `"ParameterError"` - The following error cases will raise a
     *   `ParameterError` error:
     *   * If any of the str elements is empty. Excel doesn't allow this.
     *   * If there isn't at least one `(&Format, &str)` tuple element in the
     *     `rich_string` parameter array. Strictly speaking there should be at
     *     least 2 tuples to make a rich string, otherwise it is just a normal
     *     formatted string. However, Excel allows it.
     *
     * # Examples
     *
     * The following example demonstrates writing a "rich" string with multiple
     * formats.
     *
     * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/struct.Worksheet.html#method.write_rich_string).
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_rich_string.png">
     */
    writeRichString(row: number, col: number, rich_string: RichString | [Format, string][]): Worksheet;
    /**
     * Write an array of row arrays to a worksheet.
     *
     * Write an array of row arrays vertically downwards starting from the
     * initial `row, col` cell.
     *
     * This methods works for 2D arrays or array-like data structures that
     * implement `IntoIterator` and that contain a data type that implements
     * `IntoExcelData`.
     *
     * See also {@link Worksheet#writeColumnMatrix} for a similar function
     * that works in an orthogonal direction.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: 2D arrays or array-like data structures that implement
     *   `IntoIterator` and that contain a data type that implements
     *   `IntoExcelData`.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     *
     * # Examples
     *
     * The following example demonstrates writing an array of row arrays to a
     * worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Some array data to write.
     * const data = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     *
     * // Write the array data as a series of rows.
     * worksheet.writeRowMatrix(0, 0, data);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_row_matrix.png">
     */
    writeRowMatrix(row: number, col: number, data: ExcelDataMatrix): Worksheet;
    /**
     * Write an array like data structure as a row of data to a worksheet, with
     * formatting.
     *
     * This method is similar to {@link Worksheet#writeRow} except you can also
     * specify a format for the data.
     *
     * See {@link Worksheet#writeRow} above for details.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: Arrays or array-like data structures that implement
     *   `IntoIterator` and that contain a data type that implements
     *   `IntoExcelData`.
     * - `format`: The {@link Format} property for the data.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     */
    writeRowWithFormat(row: number, col: number, data: ExcelDataArray, format: Format): Worksheet;
    /**
     * Write an array like data structure as a row of data to a worksheet.
     *
     * Write an array of data horizontally rightwards starting from the initial
     * `row, col` cell.
     *
     * This methods works for arrays or array-like data structures that
     * implement `IntoIterator` and that contain a data type that implements
     * `IntoExcelData`.
     *
     * See also {@link Worksheet#writeColumn} for a similar function that works
     * in an orthogonal direction.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: Arrays or array-like data structures that implement
     *   `IntoIterator` and that contain a data type that implements
     *   `IntoExcelData`.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     *
     * # Examples
     *
     * The following example demonstrates writing an array of data as a row to
     * a worksheet.
     *
     * ```ts
     * const worksheet = workbook.addWorksheet();
     *
     * // Some array data to write.
     * const data = [1, 2, 3, 4, 5];
     *
     * // Write the array data as a row.
     * worksheet.writeRow(0, 0, data);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_row.png">
     *
     * An example of writing arrays of data using the `wasm-xlsxwriter`
     * library. Array in this context means Rust arrays or arrays like data
     * types that implement `IntoIterator`. The array must also contain data
     * types that implement `wasm-xlsxwriter`'s `IntoExcelData`.
     *
     * ```ts
     * import { Format, Workbook } from "wasm-xlsxwriter";
     *
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Add a format for the headings.
     * const heading = new Format().setBold().setFontColor("#0000CC");
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Some array data to write.
     * const numbers = [1, 2, 3, 4, 5];
     * const words = Array(5).fill("Hello");
     * const matrix = [[10, 11, 12, 13, 14], [20, 21, 22, 23, 24], [30, 31, 32, 33, 34]];
     *
     * // Write the array data as columns.
     * worksheet.writeWithFormat(0, 0, "Column data", heading);
     * worksheet.writeColumn(1, 0, numbers);
     * worksheet.writeColumn(1, 1, words);
     *
     * // Write the array data as rows.
     * worksheet.writeWithFormat(0, 4, "Row data", heading);
     * worksheet.writeRow(1, 4, numbers);
     * worksheet.writeRow(2, 4, words);
     *
     * // Write the matrix data as an array or rows and as an array of columns.
     * worksheet.writeWithFormat(7, 4, "Row matrix", heading);
     * worksheet.writeRowMatrix(8, 4, matrix);
     *
     * worksheet.writeWithFormat(7, 0, "Column matrix", heading);
     * worksheet.writeColumnMatrix(8, 0, matrix);
     *
     * // Save the file to disk.
     * workbook.saveToBufferSync();
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/app_write_arrays.png">
     */
    writeRow(row: number, col: number, data: ExcelDataArray): Worksheet;
    /**
     * Write a formatted string to a worksheet cell.
     *
     * Write a string with formatting to a worksheet cell. The format is set
     * via a {@link Format} class which can control the font or color or
     * properties such as bold and italic.
     *
     * Excel only supports UTF-8 text in the xlsx file format. Any Rust UTF-8
     * encoded string can be written with this method. The maximum string
     * size supported by Excel is 32,767 characters.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `string`: The string to write to the cell.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     *
     * # Examples
     *
     * The following example demonstrates setting different formatting for
     * numbers in an Excel worksheet.
     *
     * ```ts
     * // Create a new Excel file object.
     * const workbook = new Workbook();
     *
     * // Create some formats to use in the worksheet.
     * const boldFormat = new Format().setBold();
     * const italicFormat = new Format().setItalic();
     *
     * // Add a worksheet to the workbook.
     * const worksheet = workbook.addWorksheet();
     *
     * // Write some strings with formatting.
     * worksheet.writeStringWithFormat(0, 0, "Hello", boldFormat);
     * worksheet.writeStringWithFormat(1, 0, "שָׁלוֹם", boldFormat);
     * worksheet.writeStringWithFormat(2, 0, "नमस्ते", italicFormat);
     * worksheet.writeStringWithFormat(3, 0, "こんにちは", italicFormat);
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/worksheet_write_string_with_format.png">
     */
    writeStringWithFormat(row: number, col: number, string: string, format: Format): Worksheet;
    /**
     * Write an unformatted string to a worksheet cell.
     *
     * Write an unformatted string to a worksheet cell. To write a formatted
     * string see the {@link Worksheet#writeStringWithFormat} method below.
     *
     * Excel only supports UTF-8 text in the xlsx file format. Any Rust UTF-8
     * encoded string can be written with this method. The maximum string size
     * supported by Excel is 32,767 characters.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `string`: The string to write to the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     *
     * # Examples
     *
     * The following example demonstrates writing some strings to a worksheet.
     * The UTF-8 strings are taken from the UTF-8 example in the [Rust
     * Programming Language] book.
     *
     * [Rust Programming Language]:
     *     https://doc.rust-lang.org/book/ch08-02-strings.html#creating-a-new-string
     *
     * ```ts
     * // Write some strings to the worksheet.
     * worksheet.writeString(0, 0, "السلام عليكم");
     * worksheet.writeString(1, 0, "Dobrý den");
     * worksheet.writeString(2, 0, "Hello");
     * worksheet.writeString(3, 0, "שָׁלוֹם");
     * worksheet.writeString(4, 0, "नमस्ते");
     * worksheet.writeString(5, 0, "こんにちは");
     * worksheet.writeString(6, 0, "안녕하세요");
     * worksheet.writeString(7, 0, "你好");
     * worksheet.writeString(8, 0, "Olá");
     * worksheet.writeString(9, 0, "Здравствуйте");
     * worksheet.writeString(10, 0, "Hola");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_string.png">
     */
    writeString(row: number, col: number, string: string): Worksheet;
    /**
     * Write a url/hyperlink to a worksheet cell with a user defined format
     *
     * Write a url/hyperlink to a worksheet cell with a user defined format
     * instead of the default Excel "Hyperlink" cell style.
     *
     * This method is similar to {@link Worksheet#writeUrl} except that you can
     * specify an alternative format for the url.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `link`: The url/hyperlink to write to the cell as a string or {@link Url}.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxUrlLengthExceeded"` - URL string or anchor exceeds
     *   Excel's limit of 2080 characters.
     * - `"UnknownUrlType"` - The URL has an unknown URI type. See
     *   the supported types listed above.
     * - `"ParameterError"` - {@link Url} mouseover tool tip exceeds
     *   Excel's limit of 255 characters.
     *
     * # Examples
     *
     * The following example demonstrates writing a url with alternative
     * format.
     *
     * ```ts
     * // Create a format to use in the worksheet.
     * const linkFormat = new Format().setFontColor("Red").setUnderline("Single");
     *
     * // Write a url with an alternative format.
     * worksheet.writeUrlWithFormat(0, 0, "https://www.rust-lang.org", linkFormat);
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_url_with_format.png">
     */
    writeUrlWithFormat(row: number, col: number, link: string | Url, format: Format): Worksheet;
    /**
     * Write a url/hyperlink to a worksheet cell with an alternative text.
     *
     * Write a url/hyperlink to a worksheet cell with an alternative, user
     * friendly, text and the default Excel "Hyperlink" cell style.
     *
     * This method is similar to {@link Worksheet#writeUrl}  except that you
     * can specify an alternative string for the url. For example you could
     * have a cell contain the link [Learn Rust](https://www.rust-lang.org)
     * instead of the raw link <https://www.rust-lang.org>.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `link`: The url/hyperlink to write to the cell as a string or {@link Url}.
     * - `text`: The alternative string to write to the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - Text string exceeds Excel's
     *   limit of 32,767 characters.
     * - `"MaxUrlLengthExceeded"` - URL string or anchor exceeds
     *   Excel's limit of 2080 characters.
     * - `"UnknownUrlType"` - The URL has an unknown URI type. See
     *   the supported types listed above.
     * - `"ParameterError"` - {@link Url} mouseover tool tip exceeds
     *   Excel's limit of 255 characters.
     *
     * # Examples
     *
     * A simple, getting started, example of some of the features of the
     * `wasm-xlsxwriter` library.
     *
     * ```ts
     * // Write a url and alternative text.
     * worksheet.writeUrlWithText(0, 0, "https://www.rust-lang.org", "Learn Rust");
     * ```
     *
     * Output file:
     *
     * <img
     * src="https://rustxlsxwriter.github.io/images/worksheet_write_url_with_text.png">
     *
     * You can also write the url using a {@link Url} class:
     *
     * ```ts
     * // Write a url with a Url object and alternative text.
     * worksheet.write(0, 0, new Url("https://www.rust-lang.org").setText("Learn Rust"));
     * ```
     */
    writeUrlWithText(row: number, col: number, link: string | Url, text: string): Worksheet;
    /**
     * Write a url/hyperlink to a worksheet cell.
     *
     * Write a url/hyperlink to a worksheet cell with the default Excel
     * "Hyperlink" cell style.
     *
     * There are 3 types of url/link supported by Excel:
     *
     * 1. Web based URIs like:
     *
     *    * `http://`, `https://`, `ftp://`, `ftps://` and `mailto:`.
     *
     * 2. Local file links using the `file://` URI.
     *
     *    * `file:///Book2.xlsx`
     *    * `file:///..\Sales\Book2.xlsx`
     *    * `file:///C:\Temp\Book1.xlsx`
     *    * `file:///Book2.xlsx#Sheet1!A1`
     *    * `file:///Book2.xlsx#'Sales Data'!A1:G5`
     *
     *    Most paths will be relative to the root folder, following the Windows
     *    convention, so most paths should start with `file:///`. For links to
     *    other Excel files the url string can include a sheet and cell
     *    reference after the `"#"` anchor, as shown in the last 2 examples
     *    above. When using Windows paths, like in the examples above, it is
     *    best to use a Rust raw string to avoid issues with the backslashes:
     *    `r"file:///C:\Temp\Book1.xlsx"`.
     *
     * 3. Internal links to a cell or range of cells in the workbook using the
     *    pseudo-uri `internal:`:
     *
     *    * `internal:Sheet2!A1`
     *    * `internal:Sheet2!A1:G5`
     *    * `internal:'Sales Data'!A1`
     *
     *    Worksheet references are typically of the form `Sheet1!A1` where a
     *    worksheet and target cell should be specified. You can also link to a
     *    worksheet range using the standard Excel range notation like
     *    `Sheet1!A1:B2`. Excel requires that worksheet names containing spaces
     *    or non alphanumeric characters are single quoted as follows `'Sales
     *    Data'!A1`.
     *
     * The function will escape the following characters in URLs as required by
     * Excel, ``\s " < > \ [ ] ` ^ { }``, unless the URL already contains `%xx`
     * style escapes. In which case it is assumed that the URL was escaped
     * correctly by the user and will by passed directly to Excel.
     *
     * Excel has a limit of around 2080 characters in the url string. Strings
     * beyond this limit will raise an error, see below.
     *
     * For other variants of this function see:
     *
     * - {@link Worksheet#writeUrlWithText} to add alternative text to the
     *   link.
     * - {@link Worksheet#writeUrlWithFormat} to add an alternative format to
     *   the link.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `string`: The url string to write to the cell.
     * - `link`: The url/hyperlink to write to the cell as a string or {@link Url}.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxUrlLengthExceeded"` - URL string or anchor exceeds
     *   Excel's limit of 2080 characters.
     * - `"UnknownUrlType"` - The URL has an unknown URI type. See
     *   the supported types listed above.
     * - `"ParameterError"` - {@link Url} mouseover tool tip exceeds
     *   Excel's limit of 255 characters.
     *
     * # Examples
     *
     * The following example demonstrates several of the url writing methods.
     *
     * ```ts
     * // Write some url links.
     * worksheet1.writeUrl(0, 0, "https://www.rust-lang.org");
     * worksheet1.writeUrlWithText(1, 0, "https://www.rust-lang.org", "Learn Rust");
     * worksheet1.writeUrlWithFormat(2, 0, "https://www.rust-lang.org", linkFormat);
     *
     * // Write some internal links.
     * worksheet1.writeUrl(4, 0, "internal:Sheet1!A1");
     * worksheet1.writeUrl(5, 0, "internal:Sheet2!C4");
     *
     * // Write some external links.
     * worksheet1.writeUrl(7, 0, "file:///C:\\Temp\\Book1.xlsx");
     * worksheet1.writeUrl(8, 0, "file:///C:\\Temp\\Book1.xlsx#Sheet1!C4");
     *
     * // Add another sheet to link to.
     * const worksheet2 = workbook.addWorksheet();
     * worksheet2.writeString(3, 2, "Here I am");
     * worksheet2.writeUrlWithText(4, 2, "internal:Sheet1!A6", "Go back");
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/app_hyperlinks.png">
     *
     * You can also write the url using a {@link Url} class:
     *
     * ```ts
     * // Write a url with a Url object.
     * worksheet.writeUrl(0, 0, new Url("https://www.rust-lang.org"));
     * ```
     *
     * Output file:
     *
     * <img src="https://rustxlsxwriter.github.io/images/url_intro1.png">
     */
    writeUrl(row: number, col: number, link: string | Url): Worksheet;
    /**
     * Write formatted generic data to a cell.
     *
     * The `writeWithFormat()` method writes formatted data that implements
     * `IntoExcelData` to a worksheet cell.
     *
     * The types currently supported are:
     *
     * - String types: `string`, `string`, `string` and `Cow<'_, str>`.
     * - Numbers that convert `Into` `number`. Also, u64 and i64 are supported
     *   with loss of precision outside Excel's integer range of +/-
     *   999,999,999,999,999 (15 digits).
     * - `boolean`
     * - {@link ExcelDateTime}.
     * - {@link Formula}.
     * - {@link Url}.
     * - [`Option<T>`]: If `T` is a supported type then [`Some<T>`] is written
     *   as a formatted value or `None` is written as a formatted blank cell.
     * - [`Result<T, E>`]: If `T` and `E` are supported types then the `T` or
     *   `E` value is written depending on the result.
     *
     * If the `chrono` feature is enabled you can use the following types for
     * which `IntoExcelData` is implemented:
     *
     * If the `jiff` feature is enabled you can use the following types for
     * which `IntoExcelData` is implemented:
     *
     * Users can also use this method to write their own data types to Excel by
     * implementing the `IntoExcelData` trait.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: An type that implements the  `IntoExcelData` trait.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     */
    writeWithFormat(row: number, col: number, data: ExcelData, format: Format): Worksheet;
    /**
     * Write generic data to a cell.
     *
     * The `write()` method writes data that implements `IntoExcelData` to a
     * worksheet cell.
     *
     * The types currently supported are:
     *
     * - String types: `string`, `string`, `string` and `Cow<'_, str>`.
     * - Numbers that convert `Into` `number`. Also, u64 and i64 are supported
     *   with loss of precision outside Excel's integer range of +/-
     *   999,999,999,999,999 (15 digits).
     * - `boolean`
     * - {@link ExcelDateTime}.
     * - {@link Formula}.
     * - {@link Url}.
     * - [`Option<T>`]: If `T` is a supported type then the [`Some<T>`] value
     *   is written. The `None` value is ignored.
     * - [`Result<T, E>`]: If `T` and `E` are supported types then the `T` or
     *   `E` value is written depending on the result.
     *
     * If the `chrono` feature is enabled you can use the following types for
     * which `IntoExcelData` is implemented:
     *
     * If the `jiff` feature is enabled you can use the following types for
     * which `IntoExcelData` is implemented:
     *
     * If the `rust_decimal` feature is enabled you can write the `Decimal` type via [`rust_decimal`].
     * This requires that the `Decimal` can be represented as a `number` in Excel.
     *
     * [`rust_decimal`]: https://docs.rs/rust_decimal/latest/rust_decimal
     *
     * Users can also use this method to write their own data types to Excel by
     * implementing the `IntoExcelData` trait.
     *
     * # Parameters
     *
     * - `row`: The zero indexed row number.
     * - `col`: The zero indexed column number.
     * - `data`: An type that implements the  `IntoExcelData` trait.
     * - `format`: The {@link Format} property for the cell.
     *
     * # Errors
     *
     * - `"RowColumnLimitError"` - Row or column exceeds Excel's
     *   worksheet limits.
     * - `"MaxStringLengthExceeded"` - String exceeds Excel's limit
     *   of 32,767 characters.
     */
    write(row: number, col: number, data: ExcelData): Worksheet;
}

/**
 * Calculate the width required to auto-fit a string in a cell.
 *
 * The {@link Worksheet#autofit} method can be used
 * to auto-fit cell data to the optimal column width. However, in some cases
 * you may wish to handle auto-fitting yourself and apply additional logic to
 * limit the maximum and minimum ranges.
 *
 * The `cellAutofitWidth()` function can be used to perform the required
 * calculation. It works by estimating the pixel width of a string based on the
 * width of each character. It also adds a 7 pixel padding for the cell
 * boundary in the same way that Excel does.
 *
 * You can use the  calculated width in conjunction with the
 * {@link Worksheet#setColumnAutofitWidth}
 * method, see the example below.
 *
 * Notes:
 *
 * - The width calculation is based on the default Excel font type of Calibri
 *   and character size of 11. It will not give correct results for other fonts
 *   or font sizes.
 *
 * - If you are autofitting a header with an autofilter dropdown you should add
 *   an additional 6 pixels to account for the dropdown symbol.
 *
 * - When dealing with large data sets you can use `cellAutofitWidth()` with
 *   just 50 or 100 rows of data as a performance optimization . This will
 *   produce a reasonably accurate autofit for the first visible page of data
 *   without incurring the performance penalty of calculating widths for
 *   thousands of non-visible strings.
 *
 * # Parameters
 *
 * - `string`: The string reference to calculate the cell width.
 *
 * # Examples
 *
 * The following example demonstrates "auto"-fitting the the width of a column
 * in Excel based on the maximum string width. See also the
 * {@link Worksheet#autofit} command.
 *
 * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/fn.cell_autofit_width.html).
 *
 * Output file:
 *
 * <img
 * src="https://rustxlsxwriter.github.io/images/worksheet_set_column_autofit_width.png">
 */
export function cellAutofitWidth(string: string): number;

/**
 * Convert zero indexed row and col cell numbers to a `A1:B1` style range
 * string.
 *
 * This is a utility function to convert zero based row and column cell values
 * to an `A1:B1` style range reference.
 *
 * Note, this function should not be used to create a chart range. Use the
 * 5-tuple version of `IntoChartRange` instead.
 *
 * # Parameters
 *
 * - `first_row`: The first row of the range. (All zero indexed.)
 * - `first_col`: The first row of the range.
 * - `last_row`: The last row of the range.
 * - `last_col`: The last row of the range.
 *
 * # Examples:
 *
 * ```ts
 * import { cellRange } from "wasm-xlsxwriter";
 *
 * console.assert(cellRange(0, 0, 9, 0) === "A1:A10");
 * console.assert(cellRange(1, 2, 8, 2) === "C2:C9");
 * console.assert(cellRange(0, 0, 3, 4) === "A1:E4");
 * ```
 *
 * If the start and end cell are the same then a single cell range is created:
 *
 * ```ts
 * import { cellRange } from "wasm-xlsxwriter";
 *
 * console.assert(cellRange(0, 0, 0, 0) === "A1");
 * ```
 */
export function cellRange(first_row: number, first_col: number, last_row: number, last_col: number): string;

/**
 * Convert zero indexed row and col cell numbers to an absolute `$A$1:$B$1`
 * style range string.
 *
 * This is a utility function to convert zero based row and column cell values
 * to an absolute `$A$1:$B$1` style range reference.
 *
 * Note, this function should not be used to create a chart range. Use the
 * 5-tuple version of `IntoChartRange` instead.
 *
 * # Parameters
 *
 * - `first_row`: The first row of the range. (All zero indexed.)
 * - `first_col`: The first row of the range.
 * - `last_row`: The last row of the range.
 * - `last_col`: The last row of the range.
 *
 * # Examples:
 *
 * ```ts
 * import { cellRangeAbsolute } from "wasm-xlsxwriter";
 *
 * console.assert(cellRangeAbsolute(0, 0, 9, 0) === "$A$1:$A$10");
 * console.assert(cellRangeAbsolute(1, 2, 8, 2) === "$C$2:$C$9");
 * console.assert(cellRangeAbsolute(0, 0, 3, 4) === "$A$1:$E$4");
 * ```
 *
 * If the start and end cell are the same then a single cell range is created:
 *
 * ```ts
 * import { cellRangeAbsolute } from "wasm-xlsxwriter";
 *
 * console.assert(cellRangeAbsolute(0, 0, 0, 0) === "$A$1");
 * ```
 */
export function cellRangeAbsolute(first_row: number, first_col: number, last_row: number, last_col: number): string;

/**
 * Check that a defined name or table name meets Excel's naming rules.
 *
 * This function checks a name according to the following Excel rules for Table
 * names and Defined names:
 *
 * - The name cannot be blank.
 * - The name should not contain non-word characters apart from period `.`,
 *   underscore `_` and backslash `\`. Word characters include Unicode letters
 *   and digits.
 * - The first character must be a letter, an underscore character `_`, or a
 *   backslash `\`.
 * - The name cannot contain spaces.
 * - The name cannot exceed 255 characters.
 * - The name cannot be the same as a cell reference like `A1`, `Z100` or
 *   `R1C1`, or any lowercase variant.
 * - The name cannot match Excel's internally reserved names.
 *
 * Note, this function doesn't disallow all the names that Excel disallows. In
 * particular there are a large number of Unicode symbols that Excel disallows
 * in names. It is best to keep the names to characters and non-leading digits
 * with underscores and periods for any separating characters. If in doubt test
 * the name in Excel.
 *
 * # Parameters
 *
 * - `name`: The name to check.
 *
 * # Errors
 *
 * - `"NameError"` - The name doesn't meet one of Excel's criteria
 *   for Table names or Defined names, as outlined above.
 *
 * # Examples:
 *
 * See the Rust example in the [rust_xlsxwriter documentation](https://docs.rs/rust_xlsxwriter/0.107.0/rust_xlsxwriter/fn.check_name.html).
 */
export function checkName(name: string): void;

/**
 * Check that a worksheet name is valid in Excel.
 *
 * This function checks if an worksheet name is valid according to the Excel
 * rules:
 *
 * - The name is less than 32 characters.
 * - The name isn't blank.
 * - The name doesn't contain any of the characters: `[ ] : * ? / \` or the
 *   null character.
 * - The name doesn't start or end with an apostrophe.
 *
 * The worksheet name "History" isn't allowed in English versions of Excel
 * since it is a reserved name. However it is allowed in some other language
 * versions so this function doesn't raise it as an error. Overall it is best
 * to avoid using it.
 *
 * The rules for worksheet names in Excel are explained in the [Microsoft
 * Office documentation].
 *
 * [Microsoft Office documentation]:
 *     https://support.office.com/en-ie/article/rename-a-worksheet-3f1f7148-ee83-404d-8ef0-9ff99fbad1f9
 *
 * # Parameters
 *
 * - `name`: The worksheet name. It must follow the Excel rules, shown above.
 *
 * # Errors
 *
 * - `"SheetnameCannotBeBlank"` - Worksheet name cannot be blank.
 * - `"SheetnameLengthExceeded"` - Worksheet name exceeds Excel's
 *   limit of 31 characters.
 * - `"SheetnameContainsInvalidCharacter"` - Worksheet name cannot
 *   contain invalid characters: `[ ] : * ? / \`
 * - `"SheetnameStartsOrEndsWithApostrophe"` - Worksheet name cannot
 *   start or end with an apostrophe.
 *
 * # Examples
 *
 * The following example demonstrates testing for a valid worksheet name.
 */
export function checkSheetName(name: string): void;

/**
 * Convert a column string such as `"A"` to a zero indexed column reference.
 *
 * This is a utility function to convert a column string representation to a
 * zero based column reference.
 *
 * # Parameters
 *
 * - `column`: A string representing a column reference.
 *
 * # Examples:
 *
 * ```ts
 * import { columnNameToNumber } from "wasm-xlsxwriter";
 *
 * console.assert(columnNameToNumber("A") === 0);
 * console.assert(columnNameToNumber("B") === 1);
 * console.assert(columnNameToNumber("AAA") === 702);
 * ```
 */
export function columnNameToNumber(column: string): number;

/**
 * Convert a zero indexed column cell reference to a string like `"A"`.
 *
 * This is a utility function to convert a zero based column reference to a
 * string representation. This can be useful when constructing ranges for
 * formulas.
 *
 * # Parameters
 *
 * - `col_num`: The zero indexed column number.
 *
 * # Examples:
 *
 * ```ts
 * import { columnNumberToName } from "wasm-xlsxwriter";
 *
 * console.assert(columnNumberToName(0) === "A");
 * console.assert(columnNumberToName(1) === "B");
 * console.assert(columnNumberToName(702) === "AAA");
 * ```
 */
export function columnNumberToName(col_num: number): string;

/**
 * Enclose a worksheet name in single quotes as required by Excel.
 *
 * Worksheet names that are used in Excel range references must be single
 * quoted if they contain non-word characters or if they look like cell
 * references. The most common instance of this is when the worksheet name
 * contains spaces. For example, `Sheet1` would be represented without
 * change in a formula as `=Sheet1!A1`, whereas `Sheet 1` would be represented
 * as `='Sheet 1'!A1`.
 *
 * Named that don't need to be quoted are returned cloned but unchanged.
 *
 * # Parameters
 *
 * - `sheetname`: The worksheet name to quote.
 *
 * # Examples
 *
 * The following example demonstrates quoting worksheet names.
 *
 * ```ts
 * import { quoteSheetName } from "wasm-xlsxwriter";
 *
 * // Doesn't need to be quoted: unchanged.
 * let result = quoteSheetName("Sheet1");
 * console.assert(result === "Sheet1");
 *
 * // Spaces need to be quoted.
 * result = quoteSheetName("Sheet 1");
 * console.assert(result === "'Sheet 1'");
 *
 * // Special characters need to be quoted.
 * result = quoteSheetName("Sheet-1");
 * console.assert(result === "'Sheet-1'");
 *
 * // Single quotes need to be escaped with a quote.
 * result = quoteSheetName("Sheet'1");
 * console.assert(result === "'Sheet''1'");
 *
 * // A1 style cell references don't need to be quoted.
 * result = quoteSheetName("A1");
 * console.assert(result === "'A1'");
 *
 * // R1C1 style cell references need to be quoted.
 * result = quoteSheetName("RC1");
 * console.assert(result === "'RC1'");
 *
 * // Boolean values need to be quoted.
 * result = quoteSheetName("TRUE");
 * console.assert(result === "'TRUE'");
 * ```
 */
export function quoteSheetName(sheetname: string): string;

/**
 * Convert zero indexed row and column cell numbers to a `A1` style string.
 *
 * This is a utility function to convert zero indexed row and column cell
 * values to an `A1` cell reference. This can be useful when constructing
 * ranges for formulas.
 *
 * # Parameters
 *
 * - `row`: The zero indexed row number.
 * - `col`: The zero indexed column number.
 *
 * # Examples:
 *
 * ```ts
 * import { rowColToCell } from "wasm-xlsxwriter";
 *
 * console.assert(rowColToCell(0, 0) === "A1");
 * console.assert(rowColToCell(0, 1) === "B1");
 * console.assert(rowColToCell(1, 1) === "B2");
 * ```
 */
export function rowColToCell(row: number, col: number): string;

/**
 * Convert zero indexed row and column cell numbers to an absolute `$A$1` style
 * range string.
 *
 * This is a utility function to convert zero indexed row and column cell
 * values to an absolute `$A$1` cell reference. This can be useful when
 * constructing ranges for formulas.
 *
 * # Parameters
 *
 * - `row`: The zero indexed row number.
 * - `col`: The zero indexed column number.
 *
 * # Examples:
 *
 * ```ts
 * import { rowColToCellAbsolute } from "wasm-xlsxwriter";
 *
 * console.assert(rowColToCellAbsolute(0, 0) === "$A$1");
 * console.assert(rowColToCellAbsolute(0, 1) === "$B$1");
 * console.assert(rowColToCellAbsolute(1, 1) === "$B$2");
 * ```
 */
export function rowColToCellAbsolute(row: number, col: number): string;

export function start(): void;

/**
 * Convert a worksheet name and cell reference to an Excel "Sheet1!A1:B1" style
 * range string.
 *
 * This is a utility function to convert a worksheet name zero based column
 * reference to a string representation. This can be useful when constructing
 * ranges for formulas.
 *
 * Note, this function should not be used to create a chart range. Use the
 * 5-tuple version of `IntoChartRange` instead.
 *
 * # Parameters
 *
 * - `sheet_name`: The worksheet name that the range refers to.
 * - `first_row`: The first row of the range. (All zero indexed.)
 * - `first_col`: The first row of the range.
 * - `last_row`: The last row of the range.
 * - `last_col`: The last row of the range.
 *
 * # Examples:
 *
 * ```ts
 * import { worksheetRange } from "wasm-xlsxwriter";
 *
 * // Single cell range.
 * let range = worksheetRange("Sheet1", 0, 0, 0, 0);
 * console.assert(range === "Sheet1!A1");
 *
 * // Cell range.
 * range = worksheetRange("Sheet1", 0, 0, 9, 0);
 * console.assert(range === "Sheet1!A1:A10");
 *
 * // Sheetname that requires quoting.
 * range = worksheetRange("Sheet 1", 0, 0, 9, 0);
 * console.assert(range === "'Sheet 1'!A1:A10");
 * ```
 */
export function worksheetRange(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): string;

/**
 * Convert a worksheet name and cell reference to an Excel "Sheet1!$A$1:$B$1"
 * style absolute range string.
 *
 * This is a utility function to convert a worksheet name zero based column
 * reference to a string representation. This can be useful when constructing
 * ranges for formulas.
 *
 * Note, this function should not be used to create a chart range. Use the
 * 5-tuple version of `IntoChartRange` instead.
 *
 * # Parameters
 *
 * - `sheet_name`: The worksheet name that the range refers to.
 * - `first_row`: The first row of the range. (All zero indexed.)
 * - `first_col`: The first row of the range.
 * - `last_row`: The last row of the range.
 * - `last_col`: The last row of the range.
 *
 * # Examples:
 *
 * ```ts
 * import { worksheetRangeAbsolute } from "wasm-xlsxwriter";
 *
 * // Single cell range.
 * let range = worksheetRangeAbsolute("Sheet1", 0, 0, 0, 0);
 * console.assert(range === "Sheet1!$A$1");
 *
 * // Cell range.
 * range = worksheetRangeAbsolute("Sheet1", 0, 0, 9, 0);
 * console.assert(range === "Sheet1!$A$1:$A$10");
 *
 * // Sheetname that requires quoting.
 * range = worksheetRangeAbsolute("Sheet 1", 0, 0, 9, 0);
 * console.assert(range === "'Sheet 1'!$A$1:$A$10");
 * ```
 */
export function worksheetRangeAbsolute(sheet_name: string, first_row: number, first_col: number, last_row: number, last_col: number): string;
