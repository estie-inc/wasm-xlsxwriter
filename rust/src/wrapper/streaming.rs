use std::io::{self, BufWriter, Write};

use js_sys::{Function, Uint8Array};
use wasm_bindgen::prelude::*;

use super::WasmResult;
use crate::generated::{Workbook, Worksheet};

struct SinkWriter(Function);

impl Write for SinkWriter {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        self.0
            .call1(&JsValue::UNDEFINED, &Uint8Array::from(buf))
            .map_err(|e| io::Error::other(format!("{e:?}")))?;
        Ok(buf.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[wasm_bindgen]
impl Workbook {
    /// Start saving the workbook in streaming mode.
    ///
    /// The rows of a worksheet added with
    /// {@link Workbook#addWorksheetWithStreaming} are passed to `sink` as parts
    /// of the xlsx file while they are written, instead of staying in wasm
    /// memory. Call {@link Workbook#finishStreaming} after the last row to write
    /// the rest of the file.
    ///
    /// `sink` is called synchronously, and a promise it returns is not awaited.
    /// If it throws, the method that was writing throws as well and the file is
    /// incomplete.
    ///
    /// {@link Workbook#useZipLargeFile} and
    /// {@link Workbook#setZipCompressionLevel} must be called before this
    /// method, and {@link Workbook#saveToBufferSync} can't be used after it.
    ///
    /// Every write returns a {@link Worksheet} that holds wasm memory until it
    /// is garbage collected, so write many rows with a few calls of
    /// {@link Worksheet#writeRowMatrix}, or call `free()` on what the write
    /// returns.
    ///
    /// # Examples
    ///
    /// ```ts
    /// const workbook = new Workbook();
    /// const chunks: Uint8Array[] = [];
    /// workbook.startStreaming((chunk) => chunks.push(chunk));
    ///
    /// const worksheet = workbook.addWorksheetWithStreaming();
    /// worksheet.setColumnWidth(0, 22);
    /// worksheet.writeRowMatrix(0, 0, [["Name", "Price"], ["Apple", 1.5]]);
    /// worksheet.writeRowMatrix(2, 0, [["Orange", 2]]);
    ///
    /// workbook.finishStreaming();
    /// ```
    #[wasm_bindgen(js_name = "startStreaming")]
    pub fn start_streaming(
        &self,
        #[wasm_bindgen(unchecked_param_type = "(chunk: Uint8Array) => void")] sink: Function,
    ) -> WasmResult<()> {
        let writer = BufWriter::new(SinkWriter(sink));
        Ok(self.lock()?.save_to_writer_start(writer)?)
    }

    /// Add a worksheet that is written to the sink of
    /// {@link Workbook#startStreaming} row by row.
    ///
    /// - Rows must be written in order. A write to a row before the last one
    ///   written is ignored.
    /// - Settings of the whole worksheet, such as column widths and freeze
    ///   panes, must be made before the first row is written. Later ones are
    ///   ignored. {@link Worksheet#autofit} can't be used, since it needs the
    ///   cells.
    /// - Adding another streaming worksheet finishes this one. Later changes to
    ///   it are ignored.
    /// - {@link Worksheet#setFormulaResult} changes the last row written, even if
    ///   it is called for another row. Use {@link Formula#setResult} instead.
    ///
    /// Most ignored calls are reported with `console.warn()`, but changes to the
    /// format of a cell or the height of a row that has been written are not.
    /// Use {@link Worksheet#writeBlank} to format empty cells, since
    /// {@link Worksheet#setCellFormat} only works on the last row written.
    ///
    /// Tables and charts can't read the cells of this worksheet:
    ///
    /// - Add a table before its rows, and set the column names with
    ///   {@link TableColumn#setHeader}.
    /// - A chart is saved without most of the cached values of its data. Keep the
    ///   data in a worksheet added with {@link Workbook#addWorksheet} if they
    ///   are needed.
    ///
    /// The height, format and visibility of each row stay in memory. Use
    /// {@link Worksheet#setDefaultRowHeight} if all rows have the same height.
    ///
    /// Worksheets added with {@link Workbook#addWorksheet} don't have these
    /// restrictions and can be used in the same workbook. They stay in memory
    /// until {@link Workbook#finishStreaming}.
    #[wasm_bindgen(js_name = "addWorksheetWithStreaming")]
    pub fn add_worksheet_with_streaming(&self) -> WasmResult<Worksheet> {
        let mut workbook = self.lock()?;
        workbook.add_worksheet_with_streaming()?;
        Ok(self.worksheet_at(workbook.worksheets().len() - 1))
    }

    /// Add a streaming worksheet that stores each distinct string once.
    ///
    /// This is the same as {@link Workbook#addWorksheetWithStreaming} except
    /// that the strings are kept in memory until
    /// {@link Workbook#finishStreaming}. The file is smaller when many strings
    /// are repeated.
    #[wasm_bindgen(js_name = "addWorksheetWithLowMemoryStreaming")]
    pub fn add_worksheet_with_low_memory_streaming(&self) -> WasmResult<Worksheet> {
        let mut workbook = self.lock()?;
        workbook.add_worksheet_with_low_memory_streaming()?;
        Ok(self.worksheet_at(workbook.worksheets().len() - 1))
    }

    /// Write the rest of the xlsx file to the sink of
    /// {@link Workbook#startStreaming}.
    ///
    /// The file is incomplete until this method returns.
    #[wasm_bindgen(js_name = "finishStreaming")]
    pub fn finish_streaming(&self) -> WasmResult<()> {
        Ok(self.lock()?.save_to_writer_finish()?)
    }
}
