// Hidden methods of rust_xlsxwriter that the converted tests call. The published type definitions leave them out.

import type { ChartFont, ExcelDateTime, Format, Image, Integer, Note, Worksheet } from "wasm-xlsxwriter/web";

declare module "wasm-xlsxwriter/web" {
  interface Chart {
    setAxisIds(axis_id1: Integer, axis_id2: Integer): void;
    setAxis2Ids(axis_id1: Integer, axis_id2: Integer): void;
  }
  interface ChartFont {
    setDefaultBold(enable: boolean): ChartFont;
  }
  interface Image {
    setVmlName(name: string): Image;
  }
  interface Note {
    setFontFamily(font_family: Integer): Note;
    setFormat(format: string | Format): Note;
  }
  interface Workbook {
    registerFormat(format: Format): void;
    populateStringTable(string: string, index: Integer): void;
  }
  interface Worksheet {
    writeDateWithFormat(row: Integer, col: Integer, date: Date | ExcelDateTime, format: Format): Worksheet;
    writeTimeWithFormat(row: Integer, col: Integer, time: Date | ExcelDateTime, format: Format): Worksheet;
    formatDxfIndex(format: Format): number;
  }
}
