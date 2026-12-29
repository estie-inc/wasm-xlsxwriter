mod excel_data;
mod logger;
mod rich_string;
mod streaming;
mod values;
mod workbook;

pub(crate) use excel_data::{ExcelData, JsExcelData, JsExcelDataArray, JsExcelDataMatrix};
pub(crate) use rich_string::rich_string_of_js;
pub(crate) use values::{
    cell_rule_of_js, chart_error_bars_type_of_js, conditional_format_of_js,
    conditional_format_value_of_js, custom_property_value_of_js, data_validation_rule_of_js,
    filter_value_of_js, number_of_js, pivot_table_source_of_js, table_function_of_js,
};

use std::sync::{Mutex, MutexGuard};

use js_sys::{Date, Function, Reflect};
use rust_xlsxwriter as xlsx;
use wasm_bindgen::convert::TryFromJsValue;
use wasm_bindgen::prelude::*;
use wasm_bindgen::JsCast;

use crate::error::XlsxError;
use crate::generated::{
    ChartFormat, ChartGradientFill, ChartLine, ChartPatternFill, ChartRange, ChartSolidFill, Color,
    ExcelDateTime, ShapeFormat, ShapeGradientFill, ShapeLine, ShapePatternFill, ShapeSolidFill,
};

pub(crate) type WasmResult<T> = std::result::Result<T, XlsxError>;

/// Lock a wrapper's state. Wasm runs on one thread, so the lock is only ever
/// held while another call on the same object is in progress, such as when an
/// object is passed as an argument to its own method.
pub(crate) fn lock<T>(mutex: &Mutex<T>) -> WasmResult<MutexGuard<'_, T>> {
    mutex
        .try_lock()
        .map_err(|_| XlsxError::Internal("the object is already in use by this call".to_string()))
}

/// A wrapper that can be read from a `JsValue` without consuming the JS
/// object. wasm-bindgen detaches a JS object when it is converted into its
/// Rust struct, so the JS object first creates a new object that shares the
/// same state, and that new object is the one converted.
pub(crate) trait Handle: TryFromJsValue {
    type Inner;

    /// Name of the hidden method that creates the shared object. It is unique
    /// per type, so its presence also tells which type the value is.
    const HANDLE: &'static str;

    fn lock_inner(&self) -> WasmResult<MutexGuard<'_, Self::Inner>>;
}

/// Get the wrapper behind `value`, or `None` when `value` is not a `T`.
pub(crate) fn borrow<T: Handle>(value: &JsValue) -> WasmResult<Option<T>> {
    if !value.is_object() {
        return Ok(None);
    }
    let method = Reflect::get(value, &JsValue::from_str(T::HANDLE)).map_err(js_error)?;
    let Some(method) = method.dyn_ref::<Function>() else {
        return Ok(None);
    };
    let handle = method.call0(value).map_err(js_error)?;
    T::try_from_js_value(handle).map(Some).map_err(js_error)
}

pub(crate) fn char_of_js(text: &str) -> WasmResult<char> {
    let mut chars = text.chars();
    match (chars.next(), chars.next()) {
        (Some(c), None) => Ok(c),
        _ => Err(XlsxError::Type("expected a single character".to_string())),
    }
}

pub(crate) fn borrow_each<T: Handle>(values: Vec<JsValue>) -> WasmResult<Vec<T>> {
    values
        .iter()
        .map(|value| {
            borrow::<T>(value)?
                .ok_or_else(|| XlsxError::Type(format!("expected {}", type_name::<T>())))
        })
        .collect()
}

/// A date and time given as a JS `Date` or an `ExcelDateTime`.
pub(crate) enum DateTimeArg {
    Excel(xlsx::ExcelDateTime),
    Chrono(chrono::NaiveDateTime),
}

impl xlsx::IntoExcelDateTime for DateTimeArg {
    fn to_excel_serial_date(&self) -> f64 {
        match self {
            DateTimeArg::Excel(datetime) => datetime.to_excel_serial_date(),
            DateTimeArg::Chrono(datetime) => datetime.to_excel_serial_date(),
        }
    }
}

impl xlsx::IntoCustomDateTime for DateTimeArg {
    fn utc_datetime(self) -> String {
        match self {
            DateTimeArg::Excel(datetime) => (&datetime).utc_datetime(),
            DateTimeArg::Chrono(datetime) => (&datetime).utc_datetime(),
        }
    }
}

pub(crate) fn datetime_of_js(value: &JsValue) -> WasmResult<DateTimeArg> {
    if let Some(date) = value.dyn_ref::<Date>() {
        return naive_datetime(date).map(DateTimeArg::Chrono);
    }
    match borrow::<ExcelDateTime>(value)? {
        Some(datetime) => Ok(DateTimeArg::Excel(datetime.lock()?.clone())),
        None => Err(XlsxError::Type(
            "expected a Date or an ExcelDateTime".to_string(),
        )),
    }
}

/// Convert a JS number to an integer type, without wrapping around or
/// rounding.
pub(crate) fn integer<T: TryFrom<i64>>(value: f64) -> WasmResult<T> {
    T::try_from(value as i64)
        .ok()
        .filter(|_| value.fract() == 0.0)
        .ok_or_else(|| {
            XlsxError::Type(format!(
                "expected a whole number in the supported range, got {value}"
            ))
        })
}

/// Read a chart range given in any form upstream accepts as `IntoChartRange`:
/// a string, a `ChartRange`, or a `[sheet, row, col]` or
/// `[sheet, first_row, first_col, last_row, last_col]` array. A string that is
/// not a range is kept as a plain name, as upstream does for `&str`.
pub(crate) fn chart_range_of_js(value: &JsValue) -> WasmResult<xlsx::ChartRange> {
    if let Some(text) = value.as_string() {
        return Ok(xlsx::ChartRange::new_from_string(&text));
    }
    if js_sys::Array::is_array(value) {
        let items = js_sys::Array::from(value);
        let invalid = || {
            XlsxError::Type(
                "expected [sheet, row, col] or [sheet, first_row, first_col, last_row, last_col]"
                    .to_string(),
            )
        };
        let sheet = items.get(0).as_string().ok_or_else(invalid)?;
        let number = |i: u32| items.get(i).as_f64().ok_or_else(invalid);
        return match items.length() {
            3 => {
                let (row, col) = (integer(number(1)?)?, integer(number(2)?)?);
                Ok(xlsx::ChartRange::new_from_range(&sheet, row, col, row, col))
            }
            5 => Ok(xlsx::ChartRange::new_from_range(
                &sheet,
                integer(number(1)?)?,
                integer(number(2)?)?,
                integer(number(3)?)?,
                integer(number(4)?)?,
            )),
            _ => Err(invalid()),
        };
    }
    match borrow::<ChartRange>(value)? {
        Some(range) => Ok(range.lock()?.clone()),
        None => Err(XlsxError::Type(
            "expected a string, a ChartRange or a range array".to_string(),
        )),
    }
}

/// Read a value given as a string, or as a wrapper of a type that upstream
/// also builds from a string.
pub(crate) fn owned_or_str<T>(
    value: &JsValue,
    from_str: fn(&str) -> T::Inner,
) -> WasmResult<T::Inner>
where
    T: Handle,
    T::Inner: Clone,
{
    if let Some(text) = value.as_string() {
        return Ok(from_str(&text));
    }
    match borrow::<T>(value)? {
        Some(wrapper) => Ok(wrapper.lock_inner()?.clone()),
        None => Err(XlsxError::Type(format!(
            "expected a string or {}",
            type_name::<T>()
        ))),
    }
}

/// Read any of the chart format types upstream accepts as `IntoChartFormat`.
pub(crate) fn chart_format_of_js(value: &JsValue) -> WasmResult<xlsx::ChartFormat> {
    use xlsx::IntoChartFormat;
    if let Some(format) = borrow::<ChartFormat>(value)? {
        return Ok(format.lock()?.clone());
    }
    if let Some(line) = borrow::<ChartLine>(value)? {
        return Ok((&mut *line.lock()?).new_chart_format());
    }
    if let Some(fill) = borrow::<ChartSolidFill>(value)? {
        return Ok((&mut *fill.lock()?).new_chart_format());
    }
    if let Some(fill) = borrow::<ChartPatternFill>(value)? {
        return Ok((&mut *fill.lock()?).new_chart_format());
    }
    if let Some(fill) = borrow::<ChartGradientFill>(value)? {
        return Ok((&mut *fill.lock()?).new_chart_format());
    }
    Err(XlsxError::Type(
        "expected a chart format, line or fill".to_string(),
    ))
}

/// Read any of the shape format types upstream accepts as `IntoShapeFormat`.
pub(crate) fn shape_format_of_js(value: &JsValue) -> WasmResult<xlsx::ShapeFormat> {
    use xlsx::IntoShapeFormat;
    if let Some(format) = borrow::<ShapeFormat>(value)? {
        return Ok(format.lock()?.clone());
    }
    if let Some(line) = borrow::<ShapeLine>(value)? {
        return Ok((&*line.lock()?).new_shape_format());
    }
    if let Some(fill) = borrow::<ShapeSolidFill>(value)? {
        return Ok((&*fill.lock()?).new_shape_format());
    }
    if let Some(fill) = borrow::<ShapePatternFill>(value)? {
        return Ok((&*fill.lock()?).new_shape_format());
    }
    if let Some(fill) = borrow::<ShapeGradientFill>(value)? {
        return Ok((&*fill.lock()?).new_shape_format());
    }
    Err(XlsxError::Type(
        "expected a shape format, line or fill".to_string(),
    ))
}

/// Read a color given as a `Color` value, an RGB number such as `0xFF9966`,
/// or an HTML color string such as `"#FF9966"`.
pub(crate) fn color_of_js(value: &JsValue) -> WasmResult<xlsx::Color> {
    if let Some(rgb) = value.as_f64() {
        return Ok(xlsx::Color::RGB(integer(rgb)?));
    }
    match <Color as tsify::Tsify>::from_js(value.clone()) {
        Ok(color) => Ok(color.into()),
        Err(error) => match value.as_string() {
            Some(text) => {
                let digits = text.strip_prefix('#').unwrap_or(&text);
                match u32::from_str_radix(digits, 16) {
                    Ok(rgb) if digits.len() == 6 => Ok(xlsx::Color::RGB(rgb)),
                    _ => Err(XlsxError::Type(format!("unknown color {text:?}"))),
                }
            }
            None => Err(XlsxError::Type(error.to_string())),
        },
    }
}

/// Convert a JS `Date` to the UTC date and time it represents.
pub(crate) fn naive_datetime(date: &Date) -> WasmResult<chrono::NaiveDateTime> {
    let millis = date.get_time();
    if millis.is_nan() {
        return Err(XlsxError::InvalidDate);
    }
    chrono::DateTime::from_timestamp_millis(millis as i64)
        .map(|datetime| datetime.naive_utc())
        .ok_or(XlsxError::InvalidDate)
}

fn js_error(value: JsValue) -> XlsxError {
    XlsxError::Type(format!("{value:?}"))
}

fn type_name<T>() -> &'static str {
    let name = std::any::type_name::<T>();
    name.rsplit_once("::").map_or(name, |(_, last)| last)
}

// This runs once when the wasm module is instantiated
// https://rustwasm.github.io/wasm-bindgen/reference/attributes/on-rust-exports/start.html
#[wasm_bindgen(start)]
pub fn start() {
    console_error_panic_hook::set_once();
    logger::init();
}
