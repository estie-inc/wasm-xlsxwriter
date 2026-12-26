import { Workbook } from "wasm-xlsxwriter/web";
import { describe, test, beforeAll, beforeEach, afterEach, expect, vi } from "vitest";
import { initWasModule } from "./common";

beforeAll(async () => {
  await initWasModule();
});

describe("xlsx-wasm test", () => {
  // spy console.error to test panic hook
  let consoleErrorSpy: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    consoleErrorSpy = vi.spyOn(console, 'error').mockImplementation(() => {});
  });

  afterEach(() => {
    consoleErrorSpy.mockRestore();
  });

  test("panic hook test", async () => {
    // Arrange
    // rust_xlsxwriter drops page break 0 and then panics on the empty list.
    const worksheet = new Workbook().addWorksheet();

    // Act
    try {
      worksheet.setPageBreaks([0]);
    } catch (e) {
      // ignore
    }

    // Assert
    expect(consoleErrorSpy).toHaveBeenCalledOnce();
    expect(consoleErrorSpy.mock.calls[0]?.[0]).toContain("panicked at");
  });
});
