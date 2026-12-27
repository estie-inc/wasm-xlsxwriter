use log::{LevelFilter, Log, Metadata, Record};
use wasm_bindgen::prelude::*;

#[wasm_bindgen]
extern "C" {
    #[wasm_bindgen(js_namespace = console, js_name = "warn")]
    fn console_warn(message: &str);
}

struct ConsoleLogger;

impl Log for ConsoleLogger {
    fn enabled(&self, _: &Metadata) -> bool {
        true
    }

    fn log(&self, record: &Record) {
        console_warn(&record.args().to_string());
    }

    fn flush(&self) {}
}

/// Send the warnings of rust_xlsxwriter to `console.warn()`.
pub(super) fn init() {
    if log::set_logger(&ConsoleLogger).is_ok() {
        log::set_max_level(LevelFilter::Warn);
    }
}
