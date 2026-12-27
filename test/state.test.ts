import {
  Chart,
  ChartFont,
  ChartPoint,
  ChartSeries,
  ExcelDateTime,
  Format,
  Table,
  TableColumn,
  Workbook,
} from "wasm-xlsxwriter/web";
import { describe, test, beforeAll, expect } from "vitest";
import { initWasModule, readXlsx } from "./common";

beforeAll(async () => {
  await initWasModule();
});

describe("objects passed to methods stay usable", () => {
  test("a format can be passed to several methods", () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    const bold = new Format().setBold();

    worksheet.writeWithFormat(0, 0, "a", bold);
    worksheet.setColumnFormat(1, bold);
    worksheet.writeWithFormat(0, 2, "b", bold.setItalic());

    expect(() => workbook.saveToBufferSync()).not.toThrow();
  });

  test("table columns can be reused after setColumns", () => {
    const column = new TableColumn().setHeader("Name");
    new Table().setColumns([column]);

    expect(() => column.setHeader("Other")).not.toThrow();
  });

  test("chart points and fonts can be reused across charts", () => {
    const points = [new ChartPoint(), new ChartPoint()];
    const font = new ChartFont().setBold();
    for (let i = 0; i < 2; i++) {
      const chart = new Chart("Pie");
      chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$2").setPoints(points));
      chart.title().setName("Title").setFont(font);
    }

    expect(() => points[0]?.clone()).not.toThrow();
    expect(() => font.setItalic()).not.toThrow();
  });

  test("an object passed to its own method throws instead of aborting", () => {
    const chart = new Chart("Column");

    expect(() => chart.combine(chart)).toThrow(/already in use/);
    expect(() => chart.setWidth(400)).not.toThrow();
  });

  test("a format passed to its own merge stays usable", () => {
    const format = new Format().setBold();

    expect(() => format.merge(format)).toThrow(/already in use/);
    expect(() => format.setItalic()).not.toThrow();
  });
});

describe("setters change the object they are called on", () => {
  test("a table name applies without using the return value", async () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    worksheet.writeRow(0, 0, ["Name"]);
    worksheet.writeRow(1, 0, ["a"]);
    const table = new Table();
    table.setName("Products");
    worksheet.addTable(0, 0, 1, 0, table);

    const { files } = await readXlsx(workbook.saveToBufferSync());

    expect(files.get("xl/tables/table1.xml")).toContain('name="Products"');
  });

  test("a child object writes to its parent", async () => {
    const workbook = new Workbook();
    const worksheet = workbook.addWorksheet();
    worksheet.writeColumn(0, 0, [1, 2, 3]);
    const chart = new Chart("Column");
    chart.pushSeries(new ChartSeries().setValues("Sheet1!$A$1:$A$3"));
    const axis = chart.xAxis();
    axis.setName("Months");
    worksheet.insertChart(4, 0, chart);

    const { files } = await readXlsx(workbook.saveToBufferSync());

    expect(files.get("xl/charts/chart1.xml")).toContain("Months");
  });
});

describe("dates", () => {
  test("adding a time to a date returns a new object", () => {
    const day = ExcelDateTime.fromYmd(2024, 1, 1);
    const start = day.andHms(9, 0, 0);
    const end = day.andHmsMilli(18, 0, 0, 0);

    expect([day, start, end].map((date) => date.toExcel())).toEqual([45292, 45292.375, 45292.75]);
  });
});

describe("worksheets", () => {
  test("returns the sheets of the workbook in the order they were added", () => {
    const workbook = new Workbook();
    workbook.addWorksheet().setName("a");
    workbook.addChartsheet().setName("b");

    const worksheets = workbook.worksheets();
    worksheets[0]?.setName("renamed");
    worksheets.reverse();

    expect(workbook.worksheets().map((worksheet) => worksheet.name())).toEqual(["renamed", "b"]);
  });
});
