import { Format, Workbook, Worksheet } from "wasm-xlsxwriter/web";
import { beforeAll, beforeEach, describe, expect, test, vi } from "vitest";
import { initWasModule, readXlsx } from "./common";

beforeAll(async () => {
  await initWasModule();
});

const warn = vi.spyOn(console, "warn");
beforeEach(() => {
  warn.mockReset().mockImplementation(() => {});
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

describe("streaming", () => {
  test("writes the same file as saveToBufferSync", async () => {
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

  test("calls the sink before the workbook is finished", () => {
    // Arrange
    const { workbook, chunks } = startStreaming();
    const worksheet = workbook.addWorksheetWithStreaming();

    // Act
    for (let row = 0; row < 20_000; row++) worksheet.writeRow(row, 0, [`name ${row}`, Math.sqrt(row)]).free();

    // Assert
    expect(chunks.length).toBeGreaterThan(1);
    workbook.finishStreaming();
  });

  test("keeps the output of interleaved workbooks apart", async () => {
    // Arrange
    const a = startStreaming();
    const b = startStreaming();
    const sheetA = a.workbook.addWorksheetWithStreaming();
    const sheetB = b.workbook.addWorksheetWithStreaming();

    // Act
    for (let row = 0; row < 200; row++) {
      sheetA.write(row, 0, "a");
      sheetB.write(row, 0, "b");
    }
    a.workbook.finishStreaming();
    b.workbook.finishStreaming();

    // Assert
    expect((await readSheet(a.chunks, 1))?.match(/<t>a<\/t>/g)).toHaveLength(200);
    expect((await readSheet(b.chunks, 1))?.match(/<t>b<\/t>/g)).toHaveLength(200);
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
    expect(warn).not.toHaveBeenCalled();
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
  });

  test("throws the error of the sink", () => {
    // Arrange
    const workbook = new Workbook();
    workbook.startStreaming(() => {
      throw new Error("disk full");
    });
    workbook.addWorksheetWithStreaming().write(0, 0, 1);

    // Act & Assert
    expect(() => workbook.finishStreaming()).toThrow("disk full");
  });

  test("throws when the methods are called in the wrong order", () => {
    expect(() => new Workbook().addWorksheetWithStreaming()).toThrow("StreamingError");
    expect(() => new Workbook().finishStreaming()).toThrow("StreamingError");

    const { workbook } = startStreaming();
    expect(() => workbook.startStreaming(() => {})).toThrow("StreamingError");
    expect(() => workbook.saveToBufferSync()).toThrow("StreamingError");
  });
});
