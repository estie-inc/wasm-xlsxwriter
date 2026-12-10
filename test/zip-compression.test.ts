import { Workbook } from "wasm-xlsxwriter/web";
import { describe, test, beforeAll, expect } from "vitest";
import unzipper from "unzipper";
import { initWasModule, readXlsx } from "./common";

beforeAll(async () => {
  await initWasModule();
});

function saveWithLevel(level?: number): Uint8Array {
  const workbook = new Workbook();
  if (level !== undefined) {
    workbook.setZipCompressionLevel(level);
  }
  const worksheet = workbook.addWorksheet();
  for (let row = 0; row < 2000; row++) {
    worksheet.writeNumber(row, 0, row * 1.5);
    worksheet.writeString(row, 1, `Item ${row % 37}`);
  }
  return workbook.saveToBufferSync();
}

async function worksheetCompressedSize(buf: Uint8Array): Promise<number> {
  const dir = await unzipper.Open.buffer(Buffer.from(buf));
  const sheet = dir.files.find((f) => f.path === "xl/worksheets/sheet1.xml");
  if (sheet === undefined) {
    throw new Error("xl/worksheets/sheet1.xml not found");
  }
  return sheet.compressedSize;
}

describe("xlsx-wasm test", () => {
  test("zip compression level changes the size, not the content", async () => {
    // Arrange & Act
    const fastest = saveWithLevel(1);
    const smallest = saveWithLevel(9);
    const byDefault = saveWithLevel();

    // Assert
    expect(await readXlsx(fastest)).matchXlsx(await readXlsx(byDefault));
    expect(await readXlsx(smallest)).matchXlsx(await readXlsx(byDefault));
    expect(fastest.length).toBeGreaterThan(smallest.length);
  });

  test("zip compression level outside 1 to 9 is ignored", async () => {
    // Arrange & Act
    const byDefault = await worksheetCompressedSize(saveWithLevel());
    const zero = await worksheetCompressedSize(saveWithLevel(0));
    const ten = await worksheetCompressedSize(saveWithLevel(10));

    // Assert
    expect(zero).toBe(byDefault);
    expect(ten).toBe(byDefault);
  });
});
