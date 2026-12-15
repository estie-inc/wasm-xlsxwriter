//! Decisions the generator cannot derive from the upstream API.

/// Upstream structs that get no wrapper, with the reason.
pub const NOT_WRAPPED: &[(&str, &str)] = &[
    ("Comment", "deprecated alias of Note"),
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

/// Upstream enums the generator cannot mirror, and how JavaScript passes
/// them instead.
pub const HAND_WRITTEN_ENUMS: &[(&str, &str)] = &[
    (
        "ChartErrorBarsType",
        "TypeScript type and conversion written by hand",
    ),
    (
        "ConditionalFormatCellRule",
        "TypeScript type and conversion written by hand",
    ),
    (
        "DataValidationRule",
        "TypeScript type and conversion written by hand",
    ),
    (
        "TableFunction",
        "TypeScript type and conversion written by hand",
    ),
];

pub fn hand_written_enum(name: &str) -> Option<&'static str> {
    HAND_WRITTEN_ENUMS
        .iter()
        .find(|(n, _)| *n == name)
        .map(|(_, reason)| *reason)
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
    ("Workbook::save_to_buffer", "exposed as saveToBufferSync"),
    (
        "Workbook::worksheet_from_index",
        "worksheets are addressed by index",
    ),
    (
        "Workbook::worksheet_from_name",
        "worksheets are addressed by index",
    ),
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
        "Workbook::worksheets",
        "returns Rust worksheet references; use worksheetFromIndex",
    ),
    (
        "Workbook::worksheets_mut",
        "returns Rust worksheet references; use worksheetFromIndex",
    ),
    ("Worksheet::new", "worksheets are created by addWorksheet"),
    (
        "Worksheet::new_chartsheet",
        "worksheets are created by addChartsheet",
    ),
];

/// Methods hidden from the upstream docs that are exposed anyway.
pub const EXPOSED_HIDDEN: &[&str] = &[
    "Note::set_font_family",
    "Note::set_format",
    "Worksheet::write_date_with_format",
    "Worksheet::write_url_with_options",
];

pub fn is_exposed_hidden(type_name: &str, method: &str) -> bool {
    EXPOSED_HIDDEN
        .iter()
        .any(|key| key.split_once("::") == Some((type_name, method)))
}

/// Upstream functions exposed as the JavaScript constructor, besides `new`.
const CONSTRUCTORS: &[(&str, &str)] = &[("Image", "new_from_buffer")];

pub fn is_constructor(type_name: &str, method: &str) -> bool {
    CONSTRUCTORS.contains(&(type_name, method))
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
