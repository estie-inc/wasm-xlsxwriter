use std::collections::{BTreeMap, HashSet};

use regex::Regex;
use syn::Item;

use crate::translate::{Api, Layout, Translator};

/// Translate a single Rust expression, such as `Chart::new(ChartType::Area)`,
/// into JavaScript.
pub fn expression(api: &Api, code: &str) -> Result<String, String> {
    let expr = syn::parse_str(code).map_err(|e| format!("parse: {e}"))?;
    Translator::new(api).expr(&expr)
}

/// Translate a Rust example of the rust_xlsxwriter documentation into
/// JavaScript. Statements on lines that rustdoc hides stay hidden, and the
/// comments and blank lines between the shown statements are kept.
pub fn example(api: &Api, code: &str) -> Result<String, String> {
    let has_main = code.contains("fn main");
    let offset = usize::from(!has_main);
    let mut source = String::new();
    if !has_main {
        source.push_str("fn main() {\n");
    }
    let mut shows_imports = false;
    let mut layout = Layout {
        hidden: HashSet::new(),
        blanks: HashSet::new(),
        comments: BTreeMap::new(),
        trailing: BTreeMap::new(),
    };
    let trailing = Regex::new(r"[;,]\s+(//\s.*)$").map_err(|e| e.to_string())?;
    for (index, line) in code.lines().enumerate() {
        let number = index + 1 + offset;
        let trimmed = line.trim_start();
        let shown = if trimmed == "#" || trimmed.starts_with("# ") {
            layout.hidden.insert(number);
            trimmed.get(2..).unwrap_or_default().to_string()
        } else if trimmed.starts_with("##") {
            line.replacen("##", "#", 1)
        } else {
            line.to_string()
        };
        if !layout.hidden.contains(&number) {
            let text = shown.trim();
            shows_imports |= text.starts_with("use ");
            if text.is_empty() {
                layout.blanks.insert(number);
            } else if text.starts_with("//") {
                layout.comments.insert(number, text.to_string());
            } else if let Some(comment) = trailing.captures(text) {
                layout.trailing.insert(number, comment[1].to_string());
            }
        }
        source.push_str(&shown);
        source.push('\n');
    }
    if !has_main {
        source.push_str("}\n");
    }

    let file = syn::parse_file(&source).map_err(|e| format!("parse: {e}"))?;
    let mut main = None;
    for item in &file.items {
        match item {
            Item::Use(_) => {}
            Item::Fn(function) if function.sig.ident == "main" => main = Some(function),
            _ => return Err("example defines items besides main".to_string()),
        }
    }
    let main = main.ok_or("example without main")?;

    let mut translator = Translator::for_example(api, &layout);
    let body = translator.function_body(&main.block)?;
    if !translator.helpers.is_empty() || !translator.inputs.is_empty() {
        return Err("uses files or test helpers".to_string());
    }
    let mut lines: Vec<String> = body
        .iter()
        .map(|line| line.strip_prefix("  ").unwrap_or(line).to_string())
        .collect();
    if shows_imports {
        let names: Vec<&str> = translator.imports.iter().map(String::as_str).collect();
        lines.insert(0, String::new());
        lines.insert(
            0,
            format!(
                "import {{ {} }} from \"wasm-xlsxwriter\";",
                names.join(", ")
            ),
        );
        if translator.reads_files {
            lines.insert(0, "import { readFileSync } from \"node:fs\";".to_string());
        }
    }
    while lines.first().is_some_and(|l| l.is_empty()) {
        lines.remove(0);
    }
    while lines.last().is_some_and(|l| l.is_empty()) {
        lines.pop();
    }
    if lines.is_empty() {
        return Err("example shows no statements".to_string());
    }
    Ok(lines.join("\n"))
}
