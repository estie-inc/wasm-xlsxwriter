use js_sys::{Array, Date, Object, Reflect};
use rust_xlsxwriter as xlsx;
use wasm_bindgen::prelude::*;
use wasm_bindgen::JsCast;

use super::{
    borrow, chart_range_of_js, datetime_of_js, integer, js_error, naive_datetime, owned_or_str,
    DateTimeArg, WasmResult,
};
use crate::error::XlsxError;
use crate::generated::{
    ConditionalFormat2ColorScale, ConditionalFormat3ColorScale, ConditionalFormatAverage,
    ConditionalFormatBlank, ConditionalFormatCell, ConditionalFormatDataBar, ConditionalFormatDate,
    ConditionalFormatDuplicate, ConditionalFormatError, ConditionalFormatFormula,
    ConditionalFormatIconSet, ConditionalFormatText, ConditionalFormatTop, ExcelDateTime, Formula,
};

#[wasm_bindgen(typescript_custom_section)]
const TS_TYPES: &'static str = r#"
/**
 * A whole number. A value with a fraction, or one outside the range of the
 * parameter, throws an error.
 */
export type Integer = number;

/**
 * A value of a conditional format rule. Strings are compared as text, and
 * a `Date` is compared as the Excel serial date of its UTC date and time.
 */
export type ConditionalFormatValue = number | string | boolean | Formula | Date | ExcelDateTime;

/**
 * The rule of a {@link ConditionalFormatCell}, such as `{ GreaterThan: 5 }`
 * or `{ Between: [1, 10] }`.
 */
export type ConditionalFormatCellRule =
    | { EqualTo: ConditionalFormatValue }
    | { NotEqualTo: ConditionalFormatValue }
    | { GreaterThan: ConditionalFormatValue }
    | { GreaterThanOrEqualTo: ConditionalFormatValue }
    | { LessThan: ConditionalFormatValue }
    | { LessThanOrEqualTo: ConditionalFormatValue }
    | { Between: [ConditionalFormatValue, ConditionalFormatValue] }
    | { NotBetween: [ConditionalFormatValue, ConditionalFormatValue] };

/**
 * The rule of a {@link DataValidation}, such as `{ GreaterThan: 5 }` or
 * `{ Between: [1, 10] }`. The value type depends on the kind of validation.
 */
export type DataValidationRule<T> =
    | { EqualTo: T }
    | { NotEqualTo: T }
    | { GreaterThan: T }
    | { GreaterThanOrEqualTo: T }
    | { LessThan: T }
    | { LessThanOrEqualTo: T }
    | { Between: [T, T] }
    | { NotBetween: [T, T] };

/**
 * The type of {@link ChartErrorBars}. `Custom` takes the ranges of the plus
 * and minus values.
 */
export type ChartErrorBarsType =
    | "StandardError"
    | { FixedValue: number }
    | { Percentage: number }
    | { StandardDeviation: number }
    | { Custom: [ChartRangeLike, ChartRangeLike] };

/**
 * A range given as a string such as `"Sheet1!$A$1:$A$5"`, a {@link ChartRange},
 * or a `[sheet, row, col]` or `[sheet, first_row, first_col, last_row, last_col]`
 * array.
 */
export type ChartRangeLike = string | ChartRange | [string, Integer, Integer] | [string, Integer, Integer, Integer, Integer];

/**
 * The function in the total row of a {@link TableColumn}, such as `"Sum"` or
 * `{ Custom: "SUM([Column5])" }`.
 */
export type TableFunction =
    | "None"
    | "Average"
    | "Count"
    | "CountNumbers"
    | "Max"
    | "Min"
    | "Sum"
    | "StdDev"
    | "Var"
    | { Custom: string | Formula };

/** Any of the conditional format types. */
export type ConditionalFormat =
    | ConditionalFormat2ColorScale
    | ConditionalFormat3ColorScale
    | ConditionalFormatAverage
    | ConditionalFormatBlank
    | ConditionalFormatCell
    | ConditionalFormatDataBar
    | ConditionalFormatDate
    | ConditionalFormatDuplicate
    | ConditionalFormatError
    | ConditionalFormatFormula
    | ConditionalFormatIconSet
    | ConditionalFormatText
    | ConditionalFormatTop;
"#;

pub(crate) fn number_of_js(value: &JsValue) -> WasmResult<f64> {
    value
        .as_f64()
        .ok_or_else(|| XlsxError::Type("expected a number".to_string()))
}

fn array_of_js(value: &JsValue) -> WasmResult<&Array> {
    value
        .dyn_ref::<Array>()
        .ok_or_else(|| XlsxError::Type("expected an array".to_string()))
}

/// Read a value written as `"Name"` or `{ Name: payload }`.
fn tagged(value: &JsValue) -> WasmResult<(String, JsValue)> {
    if let Some(name) = value.as_string() {
        return Ok((name, JsValue::UNDEFINED));
    }
    let invalid = || XlsxError::Type("expected a string or an object with one key".to_string());
    let object = value.dyn_ref::<Object>().ok_or_else(invalid)?;
    let keys = Object::keys(object);
    if keys.length() != 1 {
        return Err(invalid());
    }
    let key = keys.get(0);
    let name = key.as_string().ok_or_else(invalid)?;
    let payload = Reflect::get(value, &key).map_err(js_error)?;
    Ok((name, payload))
}

macro_rules! rule_of_js {
    ($rule:ident, $value:expr, $item:expr) => {{
        let (name, payload) = tagged($value)?;
        let pair = || -> WasmResult<_> {
            let items = array_of_js(&payload)?;
            Ok((($item)(&items.get(0))?, ($item)(&items.get(1))?))
        };
        Ok(match name.as_str() {
            "EqualTo" => xlsx::$rule::EqualTo(($item)(&payload)?),
            "NotEqualTo" => xlsx::$rule::NotEqualTo(($item)(&payload)?),
            "GreaterThan" => xlsx::$rule::GreaterThan(($item)(&payload)?),
            "GreaterThanOrEqualTo" => xlsx::$rule::GreaterThanOrEqualTo(($item)(&payload)?),
            "LessThan" => xlsx::$rule::LessThan(($item)(&payload)?),
            "LessThanOrEqualTo" => xlsx::$rule::LessThanOrEqualTo(($item)(&payload)?),
            "Between" => {
                let (first, second) = pair()?;
                xlsx::$rule::Between(first, second)
            }
            "NotBetween" => {
                let (first, second) = pair()?;
                xlsx::$rule::NotBetween(first, second)
            }
            other => {
                return Err(XlsxError::Type(format!(
                    "unknown {} {other:?}",
                    stringify!($rule)
                )))
            }
        })
    }};
}

pub(crate) fn conditional_format_value_of_js(
    value: &JsValue,
) -> WasmResult<xlsx::ConditionalFormatValue> {
    if let Some(number) = value.as_f64() {
        return Ok(number.into());
    }
    if let Some(text) = value.as_string() {
        return Ok(text.into());
    }
    if let Some(flag) = value.as_bool() {
        return Ok(flag.into());
    }
    if let Some(date) = value.dyn_ref::<Date>() {
        return Ok(naive_datetime(date)?.into());
    }
    if let Some(formula) = borrow::<Formula>(value)? {
        return Ok(formula.lock()?.clone().into());
    }
    match borrow::<ExcelDateTime>(value)? {
        Some(datetime) => Ok(datetime.lock()?.clone().into()),
        None => Err(XlsxError::Type(
            "expected a number, string, boolean, Formula, Date or ExcelDateTime".to_string(),
        )),
    }
}

pub(crate) fn cell_rule_of_js(
    value: &JsValue,
) -> WasmResult<xlsx::ConditionalFormatCellRule<xlsx::ConditionalFormatValue>> {
    rule_of_js!(
        ConditionalFormatCellRule,
        value,
        conditional_format_value_of_js
    )
}

pub(crate) fn data_validation_rule_of_js<T: xlsx::IntoDataValidationValue>(
    value: &JsValue,
    item: impl Fn(&JsValue) -> WasmResult<T>,
) -> WasmResult<xlsx::DataValidationRule<T>> {
    rule_of_js!(DataValidationRule, value, item)
}

impl xlsx::IntoDataValidationValue for DateTimeArg {
    fn to_string_value(&self) -> String {
        match self {
            DateTimeArg::Excel(datetime) => datetime.to_string_value(),
            DateTimeArg::Chrono(datetime) => datetime.to_string_value(),
        }
    }
}

pub(crate) fn table_function_of_js(value: &JsValue) -> WasmResult<xlsx::TableFunction> {
    let (name, payload) = tagged(value)?;
    Ok(match name.as_str() {
        "None" => xlsx::TableFunction::None,
        "Average" => xlsx::TableFunction::Average,
        "Count" => xlsx::TableFunction::Count,
        "CountNumbers" => xlsx::TableFunction::CountNumbers,
        "Max" => xlsx::TableFunction::Max,
        "Min" => xlsx::TableFunction::Min,
        "Sum" => xlsx::TableFunction::Sum,
        "StdDev" => xlsx::TableFunction::StdDev,
        "Var" => xlsx::TableFunction::Var,
        "Custom" => xlsx::TableFunction::Custom(owned_or_str::<Formula>(&payload, |text| {
            xlsx::Formula::from(text)
        })?),
        other => return Err(XlsxError::Type(format!("unknown TableFunction {other:?}"))),
    })
}

pub(crate) fn chart_error_bars_type_of_js(value: &JsValue) -> WasmResult<xlsx::ChartErrorBarsType> {
    let (name, payload) = tagged(value)?;
    Ok(match name.as_str() {
        "StandardError" => xlsx::ChartErrorBarsType::StandardError,
        "FixedValue" => xlsx::ChartErrorBarsType::FixedValue(number_of_js(&payload)?),
        "Percentage" => xlsx::ChartErrorBarsType::Percentage(number_of_js(&payload)?),
        "StandardDeviation" => xlsx::ChartErrorBarsType::StandardDeviation(number_of_js(&payload)?),
        "Custom" => {
            let ranges = array_of_js(&payload)?;
            xlsx::ChartErrorBarsType::Custom(
                chart_range_of_js(&ranges.get(0))?,
                chart_range_of_js(&ranges.get(1))?,
            )
        }
        other => {
            return Err(XlsxError::Type(format!(
                "unknown ChartErrorBarsType {other:?}"
            )))
        }
    })
}

pub(crate) enum FilterValue {
    Number(f64),
    Text(String),
}

impl xlsx::IntoFilterData for FilterValue {
    fn new_filter_data(&self, criteria: xlsx::FilterCriteria) -> xlsx::FilterData {
        match self {
            FilterValue::Number(number) => number.new_filter_data(criteria),
            FilterValue::Text(text) => text.as_str().new_filter_data(criteria),
        }
    }
}

pub(crate) fn filter_value_of_js(value: &JsValue) -> WasmResult<FilterValue> {
    if let Some(number) = value.as_f64() {
        return Ok(FilterValue::Number(number));
    }
    value
        .as_string()
        .map(FilterValue::Text)
        .ok_or_else(|| XlsxError::Type("expected a string or a number".to_string()))
}

pub(crate) enum CustomPropertyValue {
    Text(String),
    Integer(i32),
    Number(f64),
    Bool(bool),
    DateTime(DateTimeArg),
}

impl xlsx::IntoCustomProperty for CustomPropertyValue {
    fn new_custom_property(self, name: impl Into<String>) -> xlsx::CustomProperty {
        match self {
            CustomPropertyValue::Text(text) => text.new_custom_property(name),
            CustomPropertyValue::Integer(number) => number.new_custom_property(name),
            CustomPropertyValue::Number(number) => number.new_custom_property(name),
            CustomPropertyValue::Bool(flag) => flag.new_custom_property(name),
            CustomPropertyValue::DateTime(DateTimeArg::Excel(datetime)) => {
                (&datetime).new_custom_property(name)
            }
            CustomPropertyValue::DateTime(DateTimeArg::Chrono(datetime)) => {
                (&datetime).new_custom_property(name)
            }
        }
    }
}

/// Whole numbers in the `i32` range are stored as integer properties and
/// other numbers as real number properties, as upstream does for `i32` and
/// `f64`.
pub(crate) fn custom_property_value_of_js(value: &JsValue) -> WasmResult<CustomPropertyValue> {
    if let Some(number) = value.as_f64() {
        return Ok(match i32::try_from(number as i64) {
            Ok(integer) if f64::from(integer) == number => CustomPropertyValue::Integer(integer),
            _ => CustomPropertyValue::Number(number),
        });
    }
    if let Some(text) = value.as_string() {
        return Ok(CustomPropertyValue::Text(text));
    }
    if let Some(flag) = value.as_bool() {
        return Ok(CustomPropertyValue::Bool(flag));
    }
    datetime_of_js(value).map(CustomPropertyValue::DateTime)
}

pub(crate) enum PivotTableSource {
    Text(String),
    Range(
        String,
        xlsx::RowNum,
        xlsx::ColNum,
        xlsx::RowNum,
        xlsx::ColNum,
    ),
}

impl xlsx::IntoPivotTableSource for PivotTableSource {
    fn new_pivot_table_source(
        &self,
    ) -> Result<
        (
            String,
            xlsx::RowNum,
            xlsx::ColNum,
            xlsx::RowNum,
            xlsx::ColNum,
        ),
        String,
    > {
        match self {
            PivotTableSource::Text(text) => text.new_pivot_table_source(),
            PivotTableSource::Range(sheet, first_row, first_col, last_row, last_col) => {
                (sheet.as_str(), *first_row, *first_col, *last_row, *last_col)
                    .new_pivot_table_source()
            }
        }
    }
}

pub(crate) fn pivot_table_source_of_js(value: &JsValue) -> WasmResult<PivotTableSource> {
    if let Some(text) = value.as_string() {
        return Ok(PivotTableSource::Text(text));
    }
    let invalid = || {
        XlsxError::Type(
            "expected a range string or [sheet, first_row, first_col, last_row, last_col]"
                .to_string(),
        )
    };
    if !Array::is_array(value) {
        return Err(invalid());
    }
    let items = Array::from(value);
    let number = |i: u32| items.get(i).as_f64().ok_or_else(invalid);
    Ok(PivotTableSource::Range(
        items.get(0).as_string().ok_or_else(invalid)?,
        integer(number(1)?)?,
        integer(number(2)?)?,
        integer(number(3)?)?,
        integer(number(4)?)?,
    ))
}

pub(crate) struct AnyConditionalFormat(Box<dyn xlsx::ConditionalFormat + Send + Sync>);

impl xlsx::ConditionalFormat for AnyConditionalFormat {
    fn validate(&self) -> Result<(), xlsx::XlsxError> {
        self.0.validate()
    }

    fn rule(&self, dxf_index: Option<u32>, priority: u32, range: &str, guid: &str) -> String {
        self.0.rule(dxf_index, priority, range, guid)
    }

    fn x14_rule(&self, priority: u32, guid: &str) -> String {
        self.0.x14_rule(priority, guid)
    }

    fn format_as_mut(&mut self) -> Option<&mut xlsx::Format> {
        self.0.format_as_mut()
    }

    fn format_index(&self) -> Option<u32> {
        self.0.format_index()
    }

    fn multi_range(&self) -> String {
        self.0.multi_range()
    }

    fn has_x14_extensions(&self) -> bool {
        self.0.has_x14_extensions()
    }

    fn has_x14_only(&self) -> bool {
        self.0.has_x14_only()
    }

    fn box_clone(&self) -> Box<dyn xlsx::ConditionalFormat + Sync + Send> {
        self.0.box_clone()
    }
}

pub(crate) fn conditional_format_of_js(value: &JsValue) -> WasmResult<AnyConditionalFormat> {
    macro_rules! any_of {
        ($($wrapper:ident)*) => {
            $(
                if let Some(format) = borrow::<$wrapper>(value)? {
                    return Ok(AnyConditionalFormat(Box::new(format.lock()?.clone())));
                }
            )*
        };
    }
    any_of!(
        ConditionalFormat2ColorScale ConditionalFormat3ColorScale ConditionalFormatAverage ConditionalFormatBlank
        ConditionalFormatCell ConditionalFormatDataBar ConditionalFormatDate ConditionalFormatDuplicate
        ConditionalFormatError ConditionalFormatFormula ConditionalFormatIconSet ConditionalFormatText
        ConditionalFormatTop
    );
    Err(XlsxError::Type("expected a conditional format".to_string()))
}
