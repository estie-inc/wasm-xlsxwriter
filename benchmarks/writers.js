import { createRequire } from "node:module";

// Each function loads its library and returns a function that writes a file, so
// that the time to load the library can be left out.
const DATE_FORMAT = "yyyy-mm-dd";

export const inMemory = {
  exceljs: async () => {
    const { default: ExcelJS } = await import("exceljs");
    return (header, rows) => {
      const workbook = new ExcelJS.Workbook();
      const worksheet = workbook.addWorksheet("Sheet1");
      worksheet.getColumn(header.length).numFmt = DATE_FORMAT;
      worksheet.addRow(header);
      worksheet.addRows(rows);
      return workbook.xlsx.writeBuffer();
    };
  },

  "wasm-xlsxwriter": async () => {
    const { Format, Workbook } = await import("wasm-xlsxwriter");
    return (header, rows) => {
      const workbook = new Workbook();
      const worksheet = workbook.addWorksheet();
      worksheet.setColumnFormat(header.length - 1, new Format().setNumFormat(DATE_FORMAT));
      worksheet.writeRow(0, 0, header);
      worksheet.writeRowMatrix(1, 0, rows);
      return workbook.saveToBufferSync();
    };
  },

  "write-excel-file": async () => {
    const { default: writeExcelFile } = await import("write-excel-file/node");
    return (header, rows) => writeExcelFile([header, ...rows], { dateFormat: DATE_FORMAT }).toBuffer();
  },

  xlsx: async () => {
    const XLSX = createRequire(import.meta.url)("xlsx");
    return (header, rows) => {
      const workbook = XLSX.utils.book_new();
      const options = { dateNF: DATE_FORMAT, dense: true };
      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([header, ...rows], options), "Sheet1");
      return XLSX.write(workbook, { type: "buffer", bookType: "xlsx", compression: true });
    };
  },
};

export const streaming = {
  exceljs: async () => {
    const { default: ExcelJS } = await import("exceljs");
    const { PassThrough } = await import("node:stream");
    const { buffer } = await import("node:stream/consumers");
    return async (header, rows) => {
      const stream = new PassThrough();
      const file = buffer(stream);
      const workbook = new ExcelJS.stream.xlsx.WorkbookWriter({ stream, useStyles: true });
      const worksheet = workbook.addWorksheet("Sheet1");
      worksheet.getColumn(header.length).numFmt = DATE_FORMAT;
      worksheet.addRow(header).commit();
      for (const row of rows) worksheet.addRow(row).commit();
      await workbook.commit();
      return file;
    };
  },

  "wasm-xlsxwriter": async () => {
    const { Format, Workbook } = await import("wasm-xlsxwriter");
    return (header, rows) => {
      const chunks = [];
      const workbook = new Workbook();
      workbook.startStreaming((chunk) => chunks.push(chunk));
      const worksheet = workbook.addWorksheetWithStreaming();
      worksheet.setColumnFormat(header.length - 1, new Format().setNumFormat(DATE_FORMAT));
      worksheet.writeRow(0, 0, header);
      for (let i = 0; i < rows.length; i += 1000) {
        worksheet.writeRowMatrix(i + 1, 0, rows.slice(i, i + 1000));
      }
      workbook.finishStreaming();
      return Buffer.concat(chunks);
    };
  },
};
