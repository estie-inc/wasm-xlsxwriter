# Migrating from 0.13 to 1.0

The API is now generated from [`rust_xlsxwriter`](https://crates.io/crates/rust_xlsxwriter) and follows its names. The TypeScript compiler finds the changes in the first two sections. The ones under [Changes at run time](#changes-at-run-time) don't cause type errors.

## Enums

Enum members are now strings with the same names. The strings are case-sensitive. `Color` and `TableFunction`, which were classes with static methods, are now plain values as well:

| 0.13 | 1.0 |
| --- | --- |
| `FormatBorder.Thin` | `"Thin"` |
| `ChartType.Line` | `"Line"` |
| `Color.red()` | `"Red"` |
| `Color.rgb(0xff0000)` | `{ RGB: 0xff0000 }` |
| `Color.theme(1, 2)` | `{ Theme: [1, 2] }` |
| `Color.parse("#FF0000")` | `"#FF0000"` |
| `TableFunction.sum()` | `"Sum"` |
| `TableFunction.custom(formula)` | `{ Custom: formula }` |

`FormatBorder`, `Color` and the others are still exported, but only as types. TypeScript widens a string in an object to `string`, so the object needs a type or `as const`:

```ts
const config = { chartType: "Line" } as const;
const chart = new Chart(config.chartType);
```

## Methods

### Renamed

The arguments are the same as before.

| Class | 0.13 | 1.0 |
| --- | --- | --- |
| `Worksheet` | `setRangeWithFormat` | `setRangeFormat` |
| `Worksheet` | `writeDateWithFormat` | `writeDatetimeWithFormat` |
| `ExcelDateTime` | `fromYMD` | `fromYmd` |
| `ExcelDateTime` | `fromHMS` | `fromHms` |
| `ExcelDateTime` | `fromHMSMilli` | `fromHmsMilli` |
| `ExcelDateTime` | `andHMS` | `andHms` |
| `ExcelDateTime` | `andHMSMilli` | `andHmsMilli` |

### Changed arguments

- `Worksheet.writeDynamicFormula` and `writeDynamicFormulaWithFormat` take a single cell instead of a range. For a range, use `writeDynamicArrayFormula` and `writeDynamicArrayFormulaWithFormat`.
- `ExcelDateTime.fromTimestamp` takes a `number` instead of a `bigint`.

### Removed

| Class | 0.13 | Replacement |
| --- | --- | --- |
| `Worksheet` | `writeUrlWithOptions` | `writeUrlWithFormat` with `Url.setText` and `Url.setTip` |
| `Note` | `setFormat` | `setFontName`, `setFontSize` and `setBackgroundColor` |
| `Note` | `setFontFamily` | None |
| `Chart` | `newColumnStacked` | `new Chart("ColumnStacked")`. The old method created a doughnut chart. |

## Changes at run time

- **Errors** are now `Error` objects. In 0.13, they were strings. The same text is in `error.message`.
- **`addTable` and `defineName`** now throw their errors. In 0.13, they ignored them and left out the table or the name. For example, a table needs at least one data row, so skip `addTable` when there is no data.
- **Integer arguments**, such as rows, columns, sizes in pixels, the rotation and the print scale, now have to be whole numbers in the supported range. Other values, such as `1.9` or `NaN`, throw an error. In 0.13, they were converted to another number. Round calculated sizes, for example `chart.setWidth(Math.round(width))`.
- **Color strings** now have to be a color name or six hex digits. Other strings, such as `"#F00"`, throw an error. In 0.13, `"#F00"` became a different color.
- **An invalid `Date`** now throws an error. In 0.13, it was written as 1970-01-01.
- **Setters of `Table`, `TableColumn`, `ChartPoint` and `ChartLayout`** now change the object that they are called on. In 0.13, they left it as it was and returned a changed copy. A call like `table.setHeaderRow(false)` therefore has an effect even if its return value isn't used. Use `clone()` to create variants of an object:

```ts
const base = new TableColumn().setFormat(format);
const price = base.clone().setHeader("Price");
const rent = base.clone().setHeader("Rent");
```

- **Setters of the other chart formatting classes**, such as `ChartFont` and `ChartFormat`, now return an object that shares its state with the original. In 0.13, the returned object was a separate copy.
