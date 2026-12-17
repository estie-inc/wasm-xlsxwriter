use std::cell::{Cell, RefCell};
use std::collections::HashMap;
use std::io::{self, BufWriter, Write};
use std::sync::Arc;

use wasm_bindgen::prelude::*;

use super::{workbook::Workbook, worksheet::Worksheet, WasmResult};

// `save_to_writer_start()` needs a `Send` writer, which a `js_sys::Function`
// isn't, so each writer holds an id and the sink functions stay here.
thread_local! {
    static SINKS: RefCell<HashMap<u32, js_sys::Function>> = RefCell::new(HashMap::new());
    static NEXT_SINK_ID: Cell<u32> = const { Cell::new(0) };
}

struct JsSinkWriter {
    id: u32,
}

impl Write for JsSinkWriter {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        SINKS.with(|sinks| {
            let sinks = sinks.borrow();
            let sink = sinks
                .get(&self.id)
                .ok_or_else(|| io::Error::other("streaming sink was removed"))?;
            sink.call1(&JsValue::NULL, &js_sys::Uint8Array::from(buf))
                .map_err(|e| io::Error::other(format!("{e:?}")))?;
            Ok(buf.len())
        })
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[wasm_bindgen]
impl Workbook {
    /// Start writing the xlsx file to `sink` in streaming mode.
    ///
    /// `sink` is called with a `Uint8Array` each time `chunkSize` bytes of the
    /// file are ready. Add a streaming worksheet with
    /// {@link Workbook#addWorksheetWithStreaming}, write its rows in order and
    /// call {@link Workbook#finishStreaming} to write the rest of the file.
    ///
    /// **Experimental**: this API may change.
    #[wasm_bindgen(js_name = "startStreaming")]
    pub fn start_streaming(&mut self, sink: js_sys::Function, chunk_size: usize) -> WasmResult<()> {
        let id = NEXT_SINK_ID.with(|next| {
            let id = next.get();
            next.set(id.wrapping_add(1));
            id
        });
        SINKS.with(|sinks| sinks.borrow_mut().insert(id, sink));
        let result = self
            .inner
            .lock()
            .unwrap()
            .save_to_writer_start(BufWriter::with_capacity(chunk_size, JsSinkWriter { id }));
        match result {
            Ok(()) => {
                self.sink_id = Some(id);
                Ok(())
            }
            Err(e) => {
                SINKS.with(|sinks| sinks.borrow_mut().remove(&id));
                Err(e.into())
            }
        }
    }

    /// Add a worksheet whose rows are written to the output as they are
    /// completed. Only one streaming worksheet is supported per workbook.
    ///
    /// **Experimental**: this API may change.
    #[wasm_bindgen(js_name = "addWorksheetWithStreaming")]
    pub fn add_worksheet_with_streaming(&mut self) -> WasmResult<Worksheet> {
        self.inner.lock().unwrap().add_worksheet_with_streaming()?;
        let index = self.next_sheet_index;
        self.next_sheet_index += 1;
        Ok(Worksheet {
            workbook: Arc::clone(&self.inner),
            index,
        })
    }

    /// Write the rest of the xlsx file to the sink passed to
    /// {@link Workbook#startStreaming}.
    ///
    /// **Experimental**: this API may change.
    #[wasm_bindgen(js_name = "finishStreaming")]
    pub fn finish_streaming(&mut self) -> WasmResult<()> {
        let result = self.inner.lock().unwrap().save_to_writer_finish();
        if let Some(id) = self.sink_id.take() {
            SINKS.with(|sinks| sinks.borrow_mut().remove(&id));
        }
        Ok(result?)
    }
}
