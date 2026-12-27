use std::sync::{Arc, Mutex, MutexGuard};

use rust_xlsxwriter as xlsx;
use wasm_bindgen::prelude::*;
use wasm_bindgen::JsCast;

use super::{borrow, lock, Handle, WasmResult};
use crate::error::XlsxError;
use crate::generated::Format;

/// A rich string is a string that can have multiple formats.
#[derive(Clone)]
#[wasm_bindgen]
pub struct RichString {
    inner: Arc<Mutex<Vec<(xlsx::Format, String)>>>,
}

impl RichString {
    pub(crate) fn lock(&self) -> WasmResult<MutexGuard<'_, Vec<(xlsx::Format, String)>>> {
        lock(&self.inner)
    }
}

/// Read a rich string given as a `RichString` or as `[format, text]` pairs,
/// the form upstream takes for `write_rich_string()`.
pub(crate) fn rich_string_of_js(value: &JsValue) -> WasmResult<Vec<(xlsx::Format, String)>> {
    if js_sys::Array::is_array(value) {
        let invalid = || XlsxError::Type("expected [format, text] pairs".to_string());
        return js_sys::Array::from(value)
            .iter()
            .map(|pair| {
                let pair = pair.dyn_ref::<js_sys::Array>().ok_or_else(invalid)?;
                let format = borrow::<Format>(&pair.get(0))?.ok_or_else(invalid)?;
                let text = pair.get(1).as_string().ok_or_else(invalid)?;
                let format = format.lock()?.clone();
                Ok((format, text))
            })
            .collect();
    }
    match borrow::<RichString>(value)? {
        Some(rich_string) => Ok(rich_string.lock()?.clone()),
        None => Err(XlsxError::Type(
            "expected a RichString or [format, text] pairs".to_string(),
        )),
    }
}

impl Handle for RichString {
    type Inner = Vec<(xlsx::Format, String)>;
    const HANDLE: &'static str = "__handle_RichString";

    fn lock_inner(&self) -> WasmResult<MutexGuard<'_, Self::Inner>> {
        self.lock()
    }
}

#[wasm_bindgen]
impl RichString {
    /// Create a new RichString struct.
    #[wasm_bindgen(constructor)]
    pub fn new() -> RichString {
        RichString {
            inner: Arc::new(Mutex::new(vec![])),
        }
    }

    /// Add a new part to the rich string.
    #[wasm_bindgen]
    pub fn append(&self, format: &Format, string: String) -> WasmResult<RichString> {
        let format = format.lock()?.clone();
        self.lock()?.push((format, string));
        Ok(self.clone())
    }

    /// Create a copy that does not share state with this object.
    #[wasm_bindgen(js_name = "clone")]
    pub fn deep_clone(&self) -> WasmResult<RichString> {
        Ok(RichString {
            inner: Arc::new(Mutex::new(self.lock()?.clone())),
        })
    }

    #[doc(hidden)]
    #[wasm_bindgen(js_name = "__handle_RichString", skip_typescript)]
    pub fn __handle(&self) -> RichString {
        self.clone()
    }
}
