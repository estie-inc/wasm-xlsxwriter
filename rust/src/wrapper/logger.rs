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

pub(super) fn init() {
    let _ = log::set_logger(&ConsoleLogger);
    log::set_max_level(LevelFilter::Warn);
}
