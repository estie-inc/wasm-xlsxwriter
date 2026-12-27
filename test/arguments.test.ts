import {
  ChartErrorBars,
  ChartSeries,
  DataValidation,
  ExcelDateTime,
  Format,
  Formula,
  RichString,
  Workbook,
} from "wasm-xlsxwriter/web";
import { describe, test, beforeAll, expect } from "vitest";
import { initWasModule, readXlsx } from "./common";

beforeAll(async () => {
  await initWasModule();
});

describe("colors", () => {
  test.each(["#FF9966", "FF9966", 0xff9966])("%s is written as FF9966", async (color) => {
    const workbook = new Workbook();
    workbook.addWorksheet().writeWithFormat(0, 0, "a", new Format().setFontColor(color));

    const { files } = await readXlsx(workbook.saveToBufferSync());

    expect(files.get("xl/styles.xml")).toContain('<color rgb="FFFF9966"/>');
  });

  test.each(["#F00", "#FF9966AA", "#GG9966", "red", -1, 1.5, NaN])("%s throws", (color) => {
    expect(() => new Format().setFontColor(color)).toThrow("TypeError");
  });
});

describe("integers", () => {
  test.each([1.9, NaN, Infinity, -1, 2 ** 32])("the row %s throws", (row) => {
    const worksheet = new Workbook().addWorksheet();

    expect(() => worksheet.write(row, 0, "a")).toThrow("expected a whole number");
  });

  test("the last row and column of a worksheet can be written", () => {
    const worksheet = new Workbook().addWorksheet();

    expect(() => worksheet.write(1_048_575, 16_383, "a")).not.toThrow();
  });

  test("numbers in arrays and rules are checked", () => {
    const worksheet = new Workbook().addWorksheet();

    expect(() => worksheet.setPageBreaks([1.5])).toThrow("expected a whole number");
    expect(() => new ChartSeries().setValues(["Sheet1", 0, 0, 1.5, 0])).toThrow("expected a whole number");
    expect(() => new DataValidation().allowWholeNumber({ GreaterThan: 1.5 })).toThrow(
      "expected a whole number"
    );
    expect(() => new DataValidation().allowDecimalNumber({ GreaterThan: 1.5 })).not.toThrow();
  });
});

describe("a workbook can be saved after a value is rejected", () => {
  test("object without a prototype", () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    const bare: object = Object.create(null);

    // @ts-expect-error ExcelData does not include other objects
    expect(() => worksheet.write(0, 0, bare)).toThrow("Cannot write object");
    expect(() => workbook.saveToBufferSync()).not.toThrow();
  });

  test("rich string part that is not a pair", () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();

    // @ts-expect-error the parts are [format, text] pairs
    expect(() => worksheet.writeRichString(0, 0, [undefined])).toThrow("expected [format, text] pairs");
    expect(() => workbook.saveToBufferSync()).not.toThrow();
  });
});

describe("rules that take two values", () => {
  test("a missing pair throws and leaves the object usable", () => {
    const validation = new DataValidation();
    const errorBars = new ChartErrorBars();

    // @ts-expect-error Between takes a pair
    expect(() => validation.allowDecimalNumber({ Between: undefined })).toThrow("expected an array");
    // @ts-expect-error Custom takes a pair
    expect(() => errorBars.setType({ Custom: undefined })).toThrow("expected an array");
    expect(() => validation.ignoreBlank(true)).not.toThrow();
    expect(() => errorBars.setEndCap(true)).not.toThrow();
  });
});

describe("dates in data validations", () => {
  test("dates, times and formulas are written", async () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    const validations = [
      new DataValidation().allowDate({
        Between: [new Date(Date.UTC(2025, 0, 1)), ExcelDateTime.fromYmd(2025, 12, 12)],
      }),
      new DataValidation().allowDateFormula({ GreaterThan: new Formula("=B1") }),
      new DataValidation().allowTime({ LessThan: ExcelDateTime.fromHms(12, 0, 0) }),
      new DataValidation().allowTimeFormula({ EqualTo: "=B2" }),
    ];
    validations.forEach((validation, row) =>
      worksheet.addDataValidation(row, 0, row, 0, validation)
    );

    const { files } = await readXlsx(workbook.saveToBufferSync());

    const sheet = files.get("xl/worksheets/sheet1.xml") ?? "";
    expect(sheet.match(/<formula\d>[^<]*/g)).toEqual([
      "<formula1>45658",
      "<formula2>46003",
      "<formula1>B1",
      "<formula1>0.5",
      "<formula1>B2",
    ]);
  });
});

describe("rich strings", () => {
  test("a copy does not share its parts", async () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    const original = new RichString().append(new Format(), "a").append(new Format().setBold(), "b");
    original.clone().append(new Format(), "c");
    worksheet.write(0, 0, original);

    const { files } = await readXlsx(workbook.saveToBufferSync());

    const strings = files.get("xl/sharedStrings.xml") ?? "";
    expect(strings.match(/<t>[^<]*/g)).toEqual(["<t>a", "<t>b"]);
  });
});
