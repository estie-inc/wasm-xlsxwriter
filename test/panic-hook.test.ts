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
    // Writing a BigInt hits a todo!() in the wrapper, which triggers the panic hook.
    // (Since rust_xlsxwriter 0.105, an empty image buffer returns an error instead
    // of panicking.)
    const worksheet = new Workbook().addWorksheet();

    // Act
    try {
      worksheet.write(0, 0, 10n as unknown as number);
    } catch (e) {
      // ignore
    }

    // Assert
    expect(consoleErrorSpy).toHaveBeenCalledOnce();
    expect(consoleErrorSpy.mock.calls[0]?.[0]).toContain("BigInt is not supported yet");
  });
});
