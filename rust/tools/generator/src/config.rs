//! Decisions the generator cannot derive from the upstream API.

/// Upstream structs that get no wrapper, with the reason.
pub const NOT_WRAPPED: &[(&str, &str)] = &[
    ("Comment", "internal type behind Note"),
    (
        "ConditionalFormatValue",
        "conversion target of conditional format rules",
    ),
    (
        "CustomProperty",
        "conversion target of DocProperties::set_custom_property",
    ),
    ("FilterData", "conversion target of FilterCondition"),
];

pub fn is_wrapped(type_name: &str) -> bool {
    !NOT_WRAPPED.iter().any(|(name, _)| *name == type_name)
}

/// An upstream type or trait whose values are read from a `JsValue` by a
/// function in `rust/src/wrapper`.
pub struct Conversion {
    /// The type, or the trait that the parameter is bound by.
    pub upstream: &'static str,
    pub ts_type: &'static str,
    pub function: &'static str,
    pub pass: Pass,
}

/// How a converted value is passed to the upstream method.
pub enum Pass {
    Owned,
    Ref,
    RefMut,
}

const CONVERSIONS: &[Conversion] = &[
    Conversion {
        upstream: "ChartErrorBarsType",
        ts_type: "ChartErrorBarsType",
        function: "chart_error_bars_type_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "Color",
        ts_type: "Color | Integer | (string & {})",
        function: "color_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "ConditionalFormat",
        ts_type: "ConditionalFormat",
        function: "conditional_format_of_js",
        pass: Pass::Ref,
    },
    Conversion {
        upstream: "ConditionalFormatCellRule",
        ts_type: "ConditionalFormatCellRule",
        function: "cell_rule_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "ConditionalFormatValue",
        ts_type: "ConditionalFormatValue",
        function: "conditional_format_value_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "IntoChartFormat",
        ts_type: "ChartFormat | ChartLine | ChartSolidFill | ChartPatternFill | ChartGradientFill",
        function: "chart_format_of_js",
        pass: Pass::RefMut,
    },
    Conversion {
        upstream: "IntoChartRange",
        ts_type: "ChartRangeLike",
        function: "chart_range_of_js",
        pass: Pass::Ref,
    },
    Conversion {
        upstream: "IntoCustomDateTime",
        ts_type: "Date | ExcelDateTime",
        function: "datetime_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "IntoCustomProperty",
        ts_type: "string | number | boolean | Date | ExcelDateTime",
        function: "custom_property_value_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "IntoExcelDateTime",
        ts_type: "Date | ExcelDateTime",
        function: "datetime_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "IntoFilterData",
        ts_type: "string | number",
        function: "filter_value_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "IntoPivotTableSource",
        ts_type: "string | [string, Integer, Integer, Integer, Integer]",
        function: "pivot_table_source_of_js",
        pass: Pass::Owned,
    },
    Conversion {
        upstream: "IntoShapeFormat",
        ts_type: "ShapeFormat | ShapeLine | ShapeSolidFill | ShapePatternFill | ShapeGradientFill",
        function: "shape_format_of_js",
        pass: Pass::Ref,
    },
    Conversion {
        upstream: "TableFunction",
        ts_type: "TableFunction",
        function: "table_function_of_js",
        pass: Pass::Owned,
    },
];

pub fn conversion(upstream: &str) -> Option<&'static Conversion> {
    CONVERSIONS.iter().find(|c| c.upstream == upstream)
}

/// Upstream methods implemented by hand in `rust/src/wrapper`.
pub const HAND_WRITTEN: &[(&str, &str)] = &[
    (
        "Workbook::add_chartsheet",
        "worksheets are addressed by index",
    ),
    (
        "Workbook::add_worksheet",
        "worksheets are addressed by index",
    ),
    (
        "Workbook::add_worksheet_with_low_memory_streaming",
        "worksheets are addressed by index",
    ),
    (
        "Workbook::add_worksheet_with_streaming",
        "worksheets are addressed by index",
    ),
    ("Workbook::save_to_buffer", "exposed as saveToBufferSync"),
    (
        "Workbook::save_to_writer_finish",
        "exposed as finishStreaming",
    ),
    (
        "Workbook::save_to_writer_start",
        "exposed as startStreaming",
    ),
    (
        "Workbook::worksheet_from_index",
        "worksheets are addressed by index",
    ),
    (
        "Workbook::worksheet_from_name",
        "worksheets are addressed by index",
    ),
    ("Workbook::worksheets", "worksheets are addressed by index"),
];

/// Upstream methods that are not exposed to JavaScript.
pub const EXCLUDED: &[(&str, &str)] = &[
    (
        "Chart::add_series",
        "returns a reference into the chart that cannot be fetched again",
    ),
    ("ChartArea::new", "reached through Chart.chartArea()"),
    ("ChartPlotArea::new", "reached through Chart.plotArea()"),
    ("Image::new", "reads a file path"),
    ("Workbook::add_custom_ui", "reads a file path"),
    ("Workbook::add_vba_project", "reads a file path"),
    (
        "Workbook::add_vba_project_with_signature",
        "reads a file path",
    ),
    (
        "Workbook::push_worksheet",
        "worksheets are created by addWorksheet",
    ),
    ("Workbook::save", "writes a file path"),
    ("Workbook::save_to_writer", "takes a Rust writer"),
    ("Workbook::use_custom_theme", "reads a file path"),
    (
        "Workbook::worksheets_mut",
        "returns the Rust list of worksheets; use worksheets",
    ),
    ("Worksheet::new", "worksheets are created by addWorksheet"),
    (
        "Worksheet::new_chartsheet",
        "worksheets are created by addChartsheet",
    ),
];

pub fn is_constructor(type_name: &str, method: &str) -> bool {
    rust2js::CONSTRUCTORS.contains(&(type_name, method))
}

/// Types whose methods return a new object instead of changing the receiver.
const VALUE_TYPES: &[&str] = &["ExcelDateTime"];

pub fn is_value_type(type_name: &str) -> bool {
    VALUE_TYPES.contains(&type_name)
}

pub fn hand_written(type_name: &str, method: &str) -> Option<&'static str> {
    lookup(HAND_WRITTEN, type_name, method)
}

pub fn excluded(type_name: &str, method: &str) -> Option<&'static str> {
    lookup(EXCLUDED, type_name, method)
}

fn lookup(table: &[(&str, &'static str)], type_name: &str, method: &str) -> Option<&'static str> {
    table
        .iter()
        .find(|(key, _)| key.split_once("::") == Some((type_name, method)))
        .map(|(_, reason)| *reason)
}
