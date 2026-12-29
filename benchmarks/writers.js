// Each function writes the header and the rows to an xlsx file in memory with
// the API that its library offers for rows of plain values.
const DATE_FORMAT = "yyyy-mm-dd";

export const writers = {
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

  xlsx: async () => {
    const { default: XLSX } = await import("xlsx");
    return (header, rows) => {
      const workbook = XLSX.utils.book_new();
      const worksheet = XLSX.utils.aoa_to_sheet([header, ...rows], { cellDates: true, dateNF: DATE_FORMAT });
      XLSX.utils.book_append_sheet(workbook, worksheet, "Sheet1");
      return XLSX.write(workbook, { type: "buffer", bookType: "xlsx", compression: true });
    };
  },

  "write-excel-file": async () => {
    const { default: writeExcelFile } = await import("write-excel-file/node");
    return (header, rows) => writeExcelFile([header, ...rows], { dateFormat: DATE_FORMAT }).toBuffer();
  },
};
