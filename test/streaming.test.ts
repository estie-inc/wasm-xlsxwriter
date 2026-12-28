import { Format, Workbook, Worksheet } from "wasm-xlsxwriter/web";
import { afterEach, beforeAll, describe, expect, test, vi } from "vitest";
import { initWasModule, readXlsx } from "./common";

beforeAll(async () => {
  await initWasModule();
});

const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
afterEach(() => {
  const calls = [...warn.mock.calls];
  warn.mockClear();
  expect(calls).toEqual([]);
});

function startStreaming() {
  const chunks: Uint8Array[] = [];
  const workbook = new Workbook();
  workbook.startStreaming((chunk) => chunks.push(chunk));
  return { workbook, chunks };
}

// The optional spans attribute needs the columns of the rows that follow, so
// it isn't written in streaming mode.
async function readWithoutSpans(buf: Uint8Array) {
  const { files } = await readXlsx(buf);
  return new Map([...files].map(([name, xml]) => [name, xml.replace(/ spans="[\d:]+"/g, "")]));
}

// Puts the strings of xl/sharedStrings.xml into the cells, which is how
// addWorksheetWithStreaming() stores them.
function inlineStrings(files: Map<string, string>, name: string) {
  const strings = [...(files.get("xl/sharedStrings.xml") ?? "").matchAll(/<si>(.*?)<\/si>/g)].map((match) => match[1]);
  return files
    .get(name)
    ?.replace(/ t="s"><v>(\d+)<\/v>/g, (_, index) => ` t="inlineStr"><is>${strings[Number(index)]}</is>`);
}

async function readSheet(chunks: Uint8Array[], index: number) {
  const { files } = await readXlsx(Buffer.concat(chunks));
  return files.get(`xl/worksheets/sheet${index}.xml`);
}

function writeRows(worksheet: Worksheet, name: string) {
  worksheet.setName(name);
  worksheet.setColumnWidth(0, 20);
  worksheet.setFreezePanes(1, 0);
  worksheet.writeRow(0, 0, ["name", "price", "date"]);
  worksheet.writeRowMatrix(1, 0, [
    [name, 1.5],
    [name, 2],
  ]);
  worksheet.writeWithFormat(3, 2, new Date(Date.UTC(2026, 0, 1)), new Format().setNumFormat("yyyy-mm-dd"));
  worksheet.mergeRange(3, 0, 3, 1, name, new Format());
}

function createRows(count: number): [string, number][] {
  return Array.from({ length: count }, (_, row) => [`name ${row}`, Math.sqrt(row)]);
}

describe("streaming", () => {
  test("writes the same cells and formats as saveToBufferSync", async () => {
    // Arrange
    const standard = new Workbook();
    const { workbook, chunks } = startStreaming();

    // Act
    for (const name of ["a", "b"]) {
      writeRows(standard.addWorksheet(), name);
      writeRows(workbook.addWorksheetWithStreaming().setUsedRange(0, 0, 3, 2), name);
    }
    workbook.finishStreaming();

    // Assert
    const expected = await readWithoutSpans(standard.saveToBufferSync());
    const actual = await readWithoutSpans(Buffer.concat(chunks));
    for (const name of ["xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml", "xl/styles.xml", "xl/workbook.xml"]) {
      expect(actual.get(name)).toBe(inlineStrings(expected, name));
    }
  });

  test("writes the same file as saveToBufferSync with shared strings", async () => {
    // Arrange
    const standard = new Workbook();
    const { workbook, chunks } = startStreaming();

    // Act
    for (const name of ["a", "b"]) {
      writeRows(standard.addWorksheet(), name);
      writeRows(workbook.addWorksheetWithLowMemoryStreaming().setUsedRange(0, 0, 3, 2), name);
    }
    workbook.finishStreaming();

    // Assert
    expect(await readWithoutSpans(Buffer.concat(chunks))).toEqual(await readWithoutSpans(standard.saveToBufferSync()));
  });

  test("passes the rows to the sink while they are written", () => {
    // Arrange
    const { workbook, chunks } = startStreaming();
    const worksheet = workbook.addWorksheetWithStreaming();
    const size = () => chunks.reduce((sum, chunk) => sum + chunk.length, 0);

    // Act
    worksheet.writeRowMatrix(0, 0, createRows(20_000));
    const written = size();
    workbook.finishStreaming();

    // Assert
    expect(written / size()).toBeGreaterThan(0.8);
  });

  test("can be read from a ReadableStream", async () => {
    // Arrange
    const rows = createRows(2_500);
    const stream = new ReadableStream<Uint8Array>({
      async start(controller) {
        const workbook = new Workbook();
        workbook.startStreaming((chunk) => controller.enqueue(chunk));
        const worksheet = workbook.addWorksheetWithStreaming();
        for (let row = 0; row < rows.length; row += 1000) {
          worksheet.writeRowMatrix(row, 0, rows.slice(row, row + 1000));
          await new Promise((resolve) => setTimeout(resolve));
        }
        workbook.finishStreaming();
        controller.close();
      },
    });

    // Act
    const buf = await new Response(stream).arrayBuffer();

    // Assert
    const sheet = await readSheet([new Uint8Array(buf)], 1);
    expect(sheet?.match(/<t>[^<]*<\/t>/g)).toEqual(rows.map(([name]) => `<t>${name}</t>`));
  });

  test("can be mixed with a standard worksheet", async () => {
    // Arrange
    const { workbook, chunks } = startStreaming();
    const summary = workbook.addWorksheet();
    const rows = workbook.addWorksheetWithStreaming();

    // Act
    rows.writeColumn(0, 0, [1, 2, 3]);
    summary.write(1, 0, "count");
    summary.write(0, 0, 3);
    workbook.finishStreaming();

    // Assert
    expect(await readSheet(chunks, 1)).toContain('<c r="A1"><v>3</v></c>');
    expect(await readSheet(chunks, 2)).toContain('<c r="A3"><v>3</v></c>');
  });

  test("warns about calls that are ignored", async () => {
    // Arrange
    const { workbook, chunks } = startStreaming();
    const first = workbook.addWorksheetWithStreaming();

    // Act
    first.write(0, 0, "header");
    first.write(1, 0, "row");
    first.write(0, 1, "previous row");
    first.setColumnWidth(0, 20);
    workbook.addWorksheetWithStreaming();
    first.write(2, 0, "finished worksheet");
    workbook.finishStreaming();

    // Assert
    const sheet = await readSheet(chunks, 1);
    expect(sheet?.match(/<t>[^<]*<\/t>/g)).toEqual(["<t>header</t>", "<t>row</t>"]);
    expect(sheet).not.toContain("<cols>");
    expect(warn.mock.calls).toEqual([
      [expect.stringContaining("previously written row 0")],
      [expect.stringContaining("must be called before writing cell data")],
      [expect.stringContaining("previously written row 2")],
    ]);
    warn.mockClear();
  });

  test("throws from the method that is writing when the sink throws", () => {
    // Arrange
    const sink = () => {
      throw new Error("disk full");
    };
    const large = new Workbook();
    large.startStreaming(sink);
    const small = new Workbook();
    small.startStreaming(sink);

    // Act & Assert
    const worksheet = large.addWorksheetWithStreaming();
    expect(() => worksheet.writeRowMatrix(0, 0, createRows(20_000))).toThrow("disk full");

    small.addWorksheetWithStreaming().write(0, 0, 1);
    expect(() => small.finishStreaming()).toThrow("disk full");
  });

  test("throws when the methods are called in the wrong order", () => {
    expect(() => new Workbook().addWorksheetWithStreaming()).toThrow("StreamingError");
    expect(() => new Workbook().finishStreaming()).toThrow("StreamingError");

    const { workbook } = startStreaming();
    expect(() => workbook.startStreaming(() => {})).toThrow("StreamingError");
    expect(() => workbook.saveToBufferSync()).toThrow("StreamingError");
  });
});
