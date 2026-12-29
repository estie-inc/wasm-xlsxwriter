# Benchmarks

This compares wasm-xlsxwriter with the three most downloaded npm packages that write xlsx files, as of December 2026:

| Library | Version | Weekly downloads |
| --- | --- | ---: |
| [exceljs](https://www.npmjs.com/package/exceljs) | 4.4.0 | 30.1M |
| [xlsx](https://www.npmjs.com/package/xlsx) (SheetJS) | 0.18.5 | 12.4M |
| [write-excel-file](https://www.npmjs.com/package/write-excel-file) | 4.1.24 | 4.5M |

`main.js` writes the same worksheet with each library: 10 columns with five strings, four numbers and a date that has a number format. It runs in Node.js and saves the file to memory.

| Rows | Library | Time (ms) | Peak memory (MB) | File size (MB) |
| ---: | --- | ---: | ---: | ---: |
| 10,000 | wasm-xlsxwriter | 104 | 65.4 | 0.6 |
| 10,000 | exceljs | 309 | 259.4 | 0.6 |
| 10,000 | xlsx | 156 | 98.4 | 1.5 |
| 10,000 | write-excel-file | 157 | 60.3 | 0.8 |
| 100,000 | wasm-xlsxwriter | 918 | 234.3 | 6.4 |
| 100,000 | exceljs | 3029 | 1636.6 | 6.3 |
| 100,000 | xlsx | 1706 | 517.6 | 15.2 |
| 100,000 | write-excel-file | 1421 | 385.6 | 7.9 |

- The numbers are the median of five runs on an Apple M3 Pro with Node.js 24. Each run is a new process.
- The time covers the calls to the library, from the rows to the finished file. Loading the library isn't included.
- The peak memory is the growth of the process from the start of these calls.
- The version of wasm-xlsxwriter is 1.0.0.
- `xlsx` runs with `compression: true` since it doesn't compress files by default.

To run it, build the package and install the other libraries in the root of the repository:

```bash
npm run build
npm install --no-save exceljs@4.4.0 write-excel-file@4.1.24 xlsx@0.18.5
node benchmarks/main.js
```
