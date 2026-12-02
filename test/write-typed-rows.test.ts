import { Workbook } from "wasm-xlsxwriter/web";
import { describe, test, beforeAll, expect } from "vitest";
import { initWasModule, readXlsx } from "./common";

beforeAll(async () => {
  await initWasModule();
});

type Cell = number | string | boolean | undefined;

// Packs rows of plain values into the typed arrays writeTypedRows takes.
function pack(rows: Cell[][]) {
  const columns = Math.max(1, ...rows.map((row) => row.length));
  const kinds = new Uint8Array(rows.length * columns);
  const numbers: number[] = [];
  const texts: string[] = [];
  rows.forEach((row, r) => {
    row.forEach((value, c) => {
      const at = r * columns + c;
      if (typeof value === "number") {
        kinds[at] = 1;
        numbers.push(value);
      } else if (typeof value === "string") {
        kinds[at] = 2;
        texts.push(value);
      } else if (value === true) {
        kinds[at] = 3;
      } else if (value === false) {
        kinds[at] = 4;
      }
    });
  });
  return {
    columns,
    kinds,
    numbers: Float64Array.from(numbers),
    text: texts.join(""),
    lengths: Uint32Array.from(texts, (t) => t.length),
  };
}

const rows: Cell[][] = [
  ["Name", "Amount", "Paid", "Note"],
  ["日本語", 3.14159265, true, "line one\nline two"],
  ["emoji 😀 and 𝄞", -987654321, false, ""],
  [undefined, 0, undefined, "  padded  "],
  ["=1+1", 1e21, true],
  ["\uD800 lone surrogate", undefined, undefined, "x".repeat(32767)],
];

describe("xlsx-wasm test", () => {
  test("write typed rows writes what writeRowMatrix writes", async () => {
    // Arrange
    const expectedBook = new Workbook();
    expectedBook.addWorksheet().writeRowMatrix(2, 1, rows);
    const workbook = new Workbook();
    const packed = pack(rows);

    // Act
    workbook
      .addWorksheet()
      .writeTypedRows(2, 1, packed.columns, packed.kinds, packed.numbers, packed.text, packed.lengths);

    // Assert
    const actual = await readXlsx(workbook.saveToBufferSync());
    const expected = await readXlsx(expectedBook.saveToBufferSync());
    expect(actual).matchXlsx(expected);
  });

  test("write typed rows rejects arrays that do not match the kinds", () => {
    const worksheet = new Workbook().addWorksheet();
    const none = new Float64Array();
    const noLengths = new Uint32Array();

    expect(() =>
      worksheet.writeTypedRows(0, 0, 0, new Uint8Array([1]), Float64Array.of(1), "", noLengths),
    ).toThrow(/columns must be at least 1/);
    expect(() =>
      worksheet.writeTypedRows(0, 0, 1, new Uint8Array([9]), none, "", noLengths),
    ).toThrow(/unknown cell kind: 9/);
    expect(() =>
      worksheet.writeTypedRows(0, 0, 1, new Uint8Array([1]), none, "", noLengths),
    ).toThrow(/fewer numbers than kinds/);
    expect(() =>
      worksheet.writeTypedRows(0, 0, 1, new Uint8Array([2]), none, "abc", Uint32Array.of(5)),
    ).toThrow(/text lengths do not match the text/);
    expect(() =>
      worksheet.writeTypedRows(0, 0, 1, new Uint8Array([1]), Float64Array.of(1, 2), "", noLengths),
    ).toThrow(/more numbers or text than kinds/);
  });
});
