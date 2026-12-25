Write a value to a cell.

The type of the cell depends on the type of the value:

- `string`: a string. An empty string writes nothing.
- `number`: a number. See {@link Worksheet#writeNumber} for `NaN` and
  `Infinity`.
- `boolean`: a boolean.
- `Date`: the UTC date and time as a number. Use
  {@link Worksheet#writeWithFormat} with a number format to display it as a date.
- {@link ExcelDateTime}: the date and time as a number, in the same way.
- {@link Formula}: a formula.
- {@link Url}: a hyperlink.
- {@link RichString}: a string with several formats.
- `undefined` and `null`: nothing is written, and the cell keeps its value.

# Parameters

- `row`: The zero indexed row number.
- `col`: The zero indexed column number.
- `data`: The {@link ExcelData} value to write.
