import { Workbook, Format, Formula, RichString, type ExcelData } from "wasm-xlsxwriter/web";
import { describe, test, beforeAll, expect } from "vitest";
import { initWasModule, readXlsx, readXlsxFile } from "./common";

beforeAll(async () => {
  await initWasModule();
});

describe("xlsx-wasm test", () => {
  test("write primitive", async () => {
    // Arrange
    const workbook = new Workbook();

    // Act
    const worksheet = workbook.addWorksheet();
    worksheet.write(0, 0, "日本語");
    worksheet.write(1, 0, true);

    worksheet.write(2, 0, 3.14159265);
    worksheet.write(3, 0, 987654321);

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsxFile("./expected/write_primitive.xlsx");
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("write formula", async () => {
    // Arrange
    const workbook = new Workbook();

    // Act
    const worksheet = workbook.addWorksheet();
    worksheet.write(0, 0, new Formula("=PI()"));

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsxFile("./expected/write_formula.xlsx");
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("write date", async () => {
    // Arrange
    const workbook = new Workbook();

    // Act
    const worksheet = workbook.addWorksheet();
    const format = new Format().setNumFormat("yyyy/m/d h:mm");
    worksheet.writeWithFormat(
      0,
      0,
      new Date(Date.UTC(1904, 1, 1, 12, 34, 56)),
      format
    );
    worksheet.writeWithFormat(
      1,
      0,
      new Date(Date.UTC(2030, 8, 30, 23, 59, 59)),
      format
    );

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsxFile("./expected/write_date.xlsx");
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("write columns and rows", async () => {
    // Arrange
    const workbook = new Workbook();
    const items = [true, "some text", 10000];

    // Act
    const worksheet = workbook.addWorksheet();
    worksheet.writeRow(0, 0, items);
    worksheet.writeColumn(1, 0, items);

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsxFile("./expected/write_column.xlsx");
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("write column and row matrix", async () => {
    // Arrange
    const workbook = new Workbook();
    const matrix = [
      [true, "text1", 10000],
      [false, "text2", 20000],
    ];

    // Act
    const worksheet = workbook.addWorksheet();
    // write matrix as is
    worksheet.writeRowMatrix(0, 0, matrix);
    // write transposed matrix
    worksheet.writeColumnMatrix(4, 4, matrix);

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsxFile("./expected/write_matrix.xlsx");
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("write rich string", async () => {
    // Arrange
    const workbook = new Workbook();
    const richStr1 = new RichString()
      .append(new Format(), "Hello, ")
      .append(new Format().setBold(), "World!");
    const richStr2 = new RichString();
    richStr2.append(new Format().setItalic(), "Bonjour, ");
    richStr2.append(new Format(), "le!");

    // Act
    const worksheet = workbook.addWorksheet();
    worksheet.write(0, 0, richStr1);
    worksheet.write(1, 0, richStr2);
    worksheet.writeWithFormat(2, 0, richStr2, new Format().setItalic());

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsxFile("./expected/write_rich_string.xlsx");
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("freeze header", async () => {
    // Arrange
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    worksheet.write(0, 0, "Hello");
    worksheet.write(1, 0, "world");
    worksheet.write(2, 0, "Should be at top after hello row when opening");
    worksheet.write(3, 0, "Another row");

    // Act
    worksheet.setFreezePanes(1, 0);
    worksheet.setFreezePanesTopCell(2, 0);

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsxFile("./expected/write_freeze_panes.xlsx");
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("write row and column matrices write the same cells as write", async () => {
    // Arrange
    const matrix: ExcelData[][] = [
      ["日本語", 3.14159265, true, "line one\nline two"],
      ["emoji 😀 and 𝄞", -987654321, false, ""],
      [undefined, -0, NaN, "  padded  ", Infinity],
      // Two lone surrogates next to each other stay two cells.
      ["\uD83D", "\uDE00", new Formula("=PI()")],
      [],
      [new Date(Date.UTC(2024, 0, 2)), "x".repeat(32767)],
    ];
    const workbook = new Workbook();
    const expectedBook = new Workbook();

    // Act
    const worksheet = workbook.addWorksheet();
    worksheet.writeRowMatrix(3, 2, matrix);
    worksheet.writeColumnMatrix(10, 9, matrix);
    const expectedSheet = expectedBook.addWorksheet();
    matrix.forEach((values, i) =>
      values.forEach((value, j) => expectedSheet.write(3 + i, 2 + j, value))
    );
    matrix.forEach((values, i) =>
      values.forEach((value, j) => expectedSheet.write(10 + j, 9 + i, value))
    );

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsx(expectedBook.saveToBufferSync());
    expect(actual).matchXlsx(expected);
  });
});

describe("xlsx-wasm test", () => {
  test("write bigint", () => {
    const worksheet = new Workbook().addWorksheet();

    // @ts-expect-error ExcelData does not include bigint
    expect(() => worksheet.write(0, 0, 10n)).toThrow('TypeError("Cannot write bigint to a cell")');
  });
});

describe("xlsx-wasm test", () => {
  test("write an invalid date throws an Error", () => {
    const worksheet = new Workbook().addWorksheet();
    const date = new Date("not a date");

    expect(() => worksheet.write(0, 0, date)).toThrow("InvalidDateError");
    expect(() => worksheet.writeDatetime(0, 0, date)).toThrow("InvalidDateError");
  });
});

describe("xlsx-wasm test", () => {
  test("write outside the worksheet limits throws an Error", () => {
    const worksheet = new Workbook().addWorksheet();

    const write = () => worksheet.write(2_000_000, 0, 1);
    expect(write).toThrow(Error);
    expect(write).toThrow("XlsxError(RowColumnLimitError)");
  });
});
