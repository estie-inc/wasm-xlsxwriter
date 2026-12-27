Write a value with a format to a cell.

The type of the cell depends on the type of the value:

- `string`: a string. An empty string writes a blank cell with the format.
- `number`: a number. See {@link Worksheet#writeNumber} for `NaN` and
  `Infinity`.
- `boolean`: a boolean.
- `Date`: the UTC date and time as a number. The format needs a number format
  such as `"yyyy-mm-dd"` to display it as a date.
- {@link ExcelDateTime}: the date and time as a number, in the same way.
- {@link Formula}: a formula.
- {@link Url}: a hyperlink.
- {@link RichString}: a string with several formats.
- `undefined` and `null`: a blank cell with the format.
