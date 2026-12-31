# Migrating from 0.13 to 1.0

The API is now generated from [`rust_xlsxwriter`](https://crates.io/crates/rust_xlsxwriter) and follows its names. The TypeScript compiler finds the changes in the first two sections. The ones under [Changes at run time](#changes-at-run-time) don't cause type errors.

## Enums and colors

Enums and colors are plain values instead of objects. The enum members keep their names, and the strings are case-sensitive.

| 0.13 | 1.0 |
| --- | --- |
| `FormatBorder.Thin` | `"Thin"` |
| `new Chart(ChartType.Line)` | `new Chart("Line")` |
| `Color.red()` | `"Red"` |
| `Color.rgb(0xff0000)` | `{ RGB: 0xff0000 }` |
| `Color.theme(1, 2)` | `{ Theme: [1, 2] }` |
| `Color.parse("#FF0000")` | `"#FF0000"` |
| `TableFunction.sum()` | `"Sum"` |
| `TableFunction.custom(formula)` | `{ Custom: formula }` |

Methods that take a color also accept a string such as `"#FF0000"` and a number such as `0xff0000`. The type `Color` doesn't include these two.

`FormatBorder`, `Color` and the others are still exported, but only as types. TypeScript widens a string in an object to `string`, so the object needs a type or `as const`:

```ts
const config = { chartType: "Line" } as const;
const chart = new Chart(config.chartType);
```

0.13 also accepted the number of an enum member, such as `format.setBorder(1)` for `FormatBorder.Thin`. Use the name here as well: `format.setBorder("Thin")`.

## Renamed and removed methods

| 0.13 | 1.0 |
| --- | --- |
| `worksheet.setRangeWithFormat(0, 0, 2, 2, format)` | `worksheet.setRangeFormat(0, 0, 2, 2, format)` |
| `worksheet.writeDateWithFormat(0, 0, date, format)` | `worksheet.writeDatetimeWithFormat(0, 0, date, format)` |
| `worksheet.writeUrlWithOptions(0, 0, url, "text", "tip", format)` | `worksheet.writeUrlWithFormat(0, 0, url.clone().setText("text").setTip("tip"), format)` |
| `worksheet.writeDynamicFormula(0, 0, 2, 0, formula)` | `worksheet.writeDynamicArrayFormula(0, 0, 2, 0, formula)` |
| `worksheet.writeDynamicFormulaWithFormat(0, 0, 2, 0, formula, format)` | `worksheet.writeDynamicArrayFormulaWithFormat(0, 0, 2, 0, formula, format)` |
| `ExcelDateTime.fromYMD(2026, 1, 2)` | `ExcelDateTime.fromYmd(2026, 1, 2)` |
| `ExcelDateTime.fromHMS(3, 4, 5)` | `ExcelDateTime.fromHms(3, 4, 5)` |
| `ExcelDateTime.fromHMSMilli(3, 4, 5, 6)` | `ExcelDateTime.fromHmsMilli(3, 4, 5, 6)` |
| `date.andHMS(3, 4, 5)` | `date.andHms(3, 4, 5)` |
| `date.andHMSMilli(3, 4, 5, 6)` | `date.andHmsMilli(3, 4, 5, 6)` |
| `ExcelDateTime.fromTimestamp(1767323045n)` | `ExcelDateTime.fromTimestamp(1767323045)` |
| `note.setFormat(new Format().setFontName("Arial").setFontSize(9))` | `note.setFontName("Arial").setFontSize(9)` |
| `Chart.newColumnStacked()` | `Chart.newDoughnut()` |

- `writeDynamicFormula()` and `writeDynamicFormulaWithFormat()` still exist, but take a single cell.
- `Chart.newColumnStacked()` created a doughnut chart. Use `new Chart("ColumnStacked")` for a stacked column chart.
- `Note.setFontFamily()` is removed without a replacement.

## Changes at run time

- **Errors** are thrown as `Error` objects instead of strings. The former string is in `error.message`.
- **`addTable()` and `defineName()`** ignored errors and left out the table or the name. They now throw the error. For example, a table needs at least one data row, so skip `addTable()` when there is no data.
- **Integer arguments**, such as rows, columns, sizes in pixels, the rotation and the print scale, have to be whole numbers in the supported range. A value such as `1.9` or `NaN` was converted to another number and now throws an error. Round calculated sizes, for example `chart.setWidth(Math.round(width))`.
- **Color strings** have to be a color name or six hex digits. `"#F00"` became another color and now throws an error.
- **An invalid `Date`** was written as 1970-01-01 and now throws an error.
- **Setters of `Table`, `TableColumn`, `ChartPoint` and `ChartLayout`** returned a changed copy and left the original as it was. They now change the original as well, so a call like `table.setHeaderRow(false)` has an effect if its return value isn't used. Use `clone()` to create variants of an object:

```ts
const base = new TableColumn().setFormat(format);
const price = base.clone().setHeader("Price");
const rent = base.clone().setHeader("Rent");
```

- **Setters of the other chart formatting classes**, such as `ChartFont` and `ChartFormat`, already changed the original but returned a separate copy. The returned object now shares its state with the original.

## Changes in the output

These come from the update of `rust_xlsxwriter` from 0.105 to 0.107. Its [changelog](https://github.com/jmcnamara/rust_xlsxwriter/blob/main/CHANGELOG.md) lists the other fixes.

- `Chart.pushSeries()` keeps the marker and the line that are set on a series. Before, the defaults of the chart type replaced them, so markers can now appear in a line chart and lines in a scatter chart. Use `ChartMarker.setNone()` to hide the markers.
- `groupRowsCollapsed()` sets the collapsed mark on the row above the group if `groupSymbolsAbove(true)` is used.
