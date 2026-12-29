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

## Renamed and removed methods

| 0.13 | 1.0 |
| --- | --- |
| `worksheet.setRangeWithFormat(0, 0, 2, 2, format)` | `worksheet.setRangeFormat(0, 0, 2, 2, format)` |
| `worksheet.writeDateWithFormat(0, 0, date, format)` | `worksheet.writeDatetimeWithFormat(0, 0, date, format)` |
| `worksheet.writeUrlWithOptions(0, 0, url, "text", "tip", format)` | `worksheet.writeUrlWithFormat(0, 0, url.setText("text").setTip("tip"), format)` |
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
- **Rows, columns and sizes in pixels** have to be whole numbers in the supported range. A value such as `1.9` or `NaN` was converted to another number and now throws an error. Round calculated sizes, for example `chart.setWidth(Math.round(width))`.
- **Color strings** have to be a color name or six hex digits. `"#F00"` became another color and now throws an error.
- **An invalid `Date`** was written as 1970-01-01 and now throws an error.
- **Setters of `Table`, `TableColumn` and the chart formatting classes**, such as `ChartFormat` and `ChartFont`, returned a copy. They now return an object that shares its state with the original, like `Format` already did. Use `clone()` for a separate copy:

```ts
const base = new ChartFont().setSize(9);
const title = base.clone().setBold();
```

## Changes in the output

These come from the update of `rust_xlsxwriter` from 0.105 to 0.107:

- `Chart.pushSeries()` keeps the marker and the line that are set on a series. Before, the defaults of the chart type replaced them, so markers can now appear in a line chart. Use `ChartMarker.setNone()` to hide them.
- `groupRowsCollapsed()` and `groupColumnsCollapsed()` set the collapsed mark on the correct row or column.
