# Benchmarks

This compares wasm-xlsxwriter with the three most downloaded npm packages that write xlsx files, as of December 2026:

| Library | Version | Weekly downloads |
| --- | --- | ---: |
| [exceljs](https://www.npmjs.com/package/exceljs) | 4.4.0 | 28.9M |
| [xlsx](https://www.npmjs.com/package/xlsx) (SheetJS) | 0.20.3 | 11.8M |
| [write-excel-file](https://www.npmjs.com/package/write-excel-file) | 4.1.24 | 4.4M |

It is maintained by the authors of wasm-xlsxwriter. If another library can be used in a better way, please open an issue or a pull request.

## Results

- `xlsx` is the fastest for 100,000 rows of mixed data or text, and wasm-xlsxwriter for 100,000 rows of numbers.
- wasm-xlsxwriter uses the least memory for 100,000 rows, and write-excel-file for 1,000 rows.
- exceljs and wasm-xlsxwriter write the smallest files.

### Mixed data

Five columns of text, four of numbers and one of dates.

| Rows | Library | Time (ms) | Fastest to slowest run (ms) | Peak memory (MB) | File size (MB) |
| ---: | --- | ---: | ---: | ---: | ---: |
| 1,000 | exceljs | 50 | 50 to 51 | 39 | 0.1 |
| 1,000 | wasm-xlsxwriter | 22 | 22 to 22 | 17 | 0.1 |
| 1,000 | write-excel-file | 29 | 28 to 29 | 13 | 0.1 |
| 1,000 | xlsx | 20 | 20 to 21 | 15 | 0.2 |
| 10,000 | exceljs | 309 | 308 to 333 | 202 | 0.6 |
| 10,000 | wasm-xlsxwriter | 103 | 100 to 107 | 61 | 0.6 |
| 10,000 | write-excel-file | 157 | 156 to 203 | 63 | 0.8 |
| 10,000 | xlsx | 104 | 103 to 131 | 91 | 1.5 |
| 100,000 | exceljs | 3036 | 2993 to 3109 | 1561 | 6.3 |
| 100,000 | wasm-xlsxwriter | 928 | 921 to 1011 | 252 | 6.4 |
| 100,000 | write-excel-file | 1421 | 1416 to 1540 | 345 | 7.9 |
| 100,000 | xlsx | 865 | 859 to 904 | 356 | 15.2 |

### Numbers

Nine columns of numbers and one of dates.

| Rows | Library | Time (ms) | Fastest to slowest run (ms) | Peak memory (MB) | File size (MB) |
| ---: | --- | ---: | ---: | ---: | ---: |
| 100,000 | exceljs | 2667 | 2561 to 2708 | 1173 | 4.4 |
| 100,000 | wasm-xlsxwriter | 649 | 647 to 653 | 192 | 4.0 |
| 100,000 | write-excel-file | 1013 | 1009 to 1024 | 284 | 5.7 |
| 100,000 | xlsx | 754 | 744 to 766 | 334 | 11.4 |

### Text

Nine columns of text, where every cell is different, and one of dates.

| Rows | Library | Time (ms) | Fastest to slowest run (ms) | Peak memory (MB) | File size (MB) |
| ---: | --- | ---: | ---: | ---: | ---: |
| 100,000 | exceljs | 4105 | 4029 to 4246 | 1597 | 6.3 |
| 100,000 | wasm-xlsxwriter | 1477 | 1474 to 1496 | 292 | 6.2 |
| 100,000 | write-excel-file | 2133 | 2120 to 2154 | 625 | 7.4 |
| 100,000 | xlsx | 945 | 935 to 962 | 411 | 10.5 |

### Streaming

exceljs and wasm-xlsxwriter also have an API that writes the file while the rows are added. This uses the mixed data.

| Rows | Library | Time (ms) | Fastest to slowest run (ms) | Peak memory (MB) | File size (MB) |
| ---: | --- | ---: | ---: | ---: | ---: |
| 1,000 | exceljs | 34 | 33 to 38 | 16 | 0.1 |
| 1,000 | wasm-xlsxwriter | 20 | 20 to 21 | 15 | 0.1 |
| 10,000 | exceljs | 167 | 165 to 168 | 41 | 0.7 |
| 10,000 | wasm-xlsxwriter | 84 | 83 to 85 | 18 | 0.7 |
| 100,000 | exceljs | 1391 | 1380 to 1408 | 183 | 7.6 |
| 100,000 | wasm-xlsxwriter | 743 | 728 to 753 | 91 | 6.5 |

## How it is measured

- Before the measurement, `main.js` reads a file from each library and checks that the rows and the date format are the same.
- The libraries run with their default options, except for these:
  - `xlsx` uses `dense`, which its documentation describes for large datasets, and `compression`, since it doesn't compress files by default.
  - The streaming API of exceljs uses `useStyles`, which the date format needs.
- The numbers are the median of ten runs on an Apple M3 Pro with Node.js 24. Each run is a new process, and the libraries take turns.
- The time covers the calls to the library, from the rows to the finished file in memory. Loading the library isn't included.
- The peak memory is the growth of the process during these calls. It includes garbage that isn't collected yet, so a library may also work with less.
- The version of wasm-xlsxwriter is 1.0.0.

The results depend on the data and the machine, and browsers aren't measured. The features differ as well. For example, exceljs and `xlsx` can also read files, and wasm-xlsxwriter only writes them.

## How to run it

Build the package and install the other libraries in the root of the repository. The npm registry only has older versions of `xlsx`, so it comes from the SheetJS site.

```bash
npm run build
npm install --no-save exceljs@4.4.0 write-excel-file@4.1.24 https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz
node benchmarks/main.js
```
