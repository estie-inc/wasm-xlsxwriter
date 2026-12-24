## Datetimes in Excel

Datetimes in Excel are serial dates with days counted from an epoch (usually
1900-01-01) and where the time is a percentage/decimal of the milliseconds
in the day. Both the date and time are stored in the same number. For
example, 2023/01/01 12:00:00 is stored as 44927.5.

Datetimes in Excel must also be formatted with a number format like
`"yyyy/mm/dd hh:mm"` or otherwise they will appear as numbers (which
technically they are).

Excel has no timezones. A JavaScript `Date` is written as its UTC date and
time, so `new Date(2023, 0, 25)`, which is midnight in the local timezone, can
appear as a different date. Use `new Date(Date.UTC(2023, 0, 25))` or
`ExcelDateTime.fromYmd(2023, 1, 25)` to write the date itself.

Excel can also save dates in a text ISO 8601 format when the file is saved
using the "Strict Open XML Spreadsheet" option in the "Save" dialog. However
this is rarely used in practice and isn't supported by `wasm-xlsxwriter`.

## `chrono` and `jiff` vs. `ExcelDateTime`

# Serializing dates with `serde`
