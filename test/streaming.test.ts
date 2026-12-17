import { Workbook } from "wasm-xlsxwriter/web";
import { describe, test, beforeAll, expect } from "vitest";
import { initWasModule, readXlsx } from "./common";

beforeAll(async () => {
  await initWasModule();
});

const concat = (chunks: Uint8Array[]) => {
  const out = new Uint8Array(chunks.reduce((n, c) => n + c.length, 0));
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
};

const startStreaming = (name: string) => {
  const chunks: Uint8Array[] = [];
  const workbook = new Workbook();
  workbook.startStreaming((chunk: Uint8Array) => chunks.push(chunk), 1024);
  const worksheet = workbook.addWorksheetWithStreaming();
  worksheet.writeRow(0, 0, ["name", "row"]);
  return { workbook, worksheet, chunks, name };
};

describe("streaming", () => {
  test("write rows to the sink as they are completed", async () => {
    const s = startStreaming("a");
    for (let row = 1; row <= 3; row++) s.worksheet.writeRow(row, 0, [s.name, row]);
    s.workbook.finishStreaming();

    const sheet = (await readXlsx(concat(s.chunks))).files.get("xl/worksheets/sheet1.xml");
    expect(sheet).toContain('<c r="A4" t="inlineStr"><is><t>a</t></is></c><c r="B4"><v>3</v></c>');
  });

  test("keep the output of interleaved workbooks apart", async () => {
    const a = startStreaming("a");
    const b = startStreaming("b");
    for (let row = 1; row <= 200; row++) {
      a.worksheet.writeRow(row, 0, [a.name, row]);
      b.worksheet.writeRow(row, 0, [b.name, row]);
    }
    a.workbook.finishStreaming();
    b.workbook.finishStreaming();

    const sheetA = (await readXlsx(concat(a.chunks))).files.get("xl/worksheets/sheet1.xml");
    const sheetB = (await readXlsx(concat(b.chunks))).files.get("xl/worksheets/sheet1.xml");
    expect(sheetA).toContain('<c r="A201" t="inlineStr"><is><t>a</t></is></c>');
    expect(sheetA).not.toContain("<t>b</t>");
    expect(sheetB).toContain('<c r="A201" t="inlineStr"><is><t>b</t></is></c>');
    expect(sheetB).not.toContain("<t>a</t>");
  });
});
