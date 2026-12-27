use std::cell::{Cell, RefCell};
use std::collections::{BTreeMap, BTreeSet};

use anyhow::{bail, Result};
use heck::ToLowerCamelCase;
use regex::{Captures, Regex};

use crate::config::conversion;
use crate::handwritten::{sections, Handwritten};

/// The regular expressions that rewrite rustdoc text into JSDoc text.
struct Patterns {
    trait_bound: Regex,
    trait_name: Regex,
    method_link: Regex,
    error_link: Regex,
    type_link: Regex,
    code_link: Regex,
    method_name: Regex,
    method_code: Regex,
    crate_link: Regex,
    crate_reference: Regex,
    code_definition: Regex,
    relative_link: Regex,
    reference_suffix: Regex,
    path_code: Regex,
    rust_code: Regex,
    tuple_code: Regex,
    primitive: Regex,
    struct_word: Regex,
    library_name: Regex,
    rust_date_item: Regex,
    rust_name: Regex,
}

impl Patterns {
    fn new() -> Result<Patterns, regex::Error> {
        Ok(Patterns {
            trait_bound: Regex::new(
                r"that\s+(?:implements?|supports?)\s+(?:the\s+)?\[`(Into\w+)`\](?:\s+trait)?",
            )?,
            trait_name: Regex::new(r"\[`(Into\w+)`\](?:\(crate::\w+\))?")?,
            method_link: Regex::new(
                r"\[`([A-Z][A-Za-z0-9]*)::([a-z_][a-z0-9_]*)(?:\(\))?`\](\()?",
            )?,
            error_link: Regex::new(r"\[`XlsxError::(\w+)`\]")?,
            type_link: Regex::new(r"\[`([A-Z][A-Za-z0-9]*)`\](\()?")?,
            code_link: Regex::new(r"\[(`[^`\]]+`)\]\([^)\s]*\)")?,
            method_name: Regex::new(r"`([a-z][a-z0-9]*(?:_[a-z0-9]+)+)`")?,
            method_code: Regex::new(r"`([a-z]+\.)?([a-z][a-z0-9]*(?:_[a-z0-9]+)+)\(([a-z]*)\)`")?,
            crate_link: Regex::new(
                r"\[((?:[^\[\]]|\[[^\[\]]*\])*)\]\(([A-Za-z_][\w:]*(?:\(\))?(?:#[\w-]+)?)\)",
            )?,
            crate_reference: Regex::new(r"(?m)^(\s*\[[^\]]+\]:\s*(?:\n\s*)?)(crate::\S+)$")?,
            code_definition: Regex::new(
                r"(?m)^[ \t]*\[`[A-Z][A-Za-z0-9]*(?:::[a-z_][a-z0-9_]*\(\))?`\]:[ \t]*(?:\n[ \t]*)?\S+\n?",
            )?,
            relative_link: Regex::new(r"(\]\(|\]:\s*)(?:\.\./)?([a-z_]+)/index\.html(#[\w-]+)?")?,
            reference_suffix: Regex::new(r"(\[`[^`\]]+`\])\[[^\]\s]*\]")?,
            path_code: Regex::new(r"`([A-Z][A-Za-z0-9]*)::([a-z_][a-z0-9_]*)\(\)`")?,
            rust_code: Regex::new(r"\[`(\w+::[^`]+)`\]|`(\w+::[^`]+)`")?,
            tuple_code: Regex::new(r#"`\((["'][^`()]*)\)`"#)?,
            primitive: Regex::new(
                r"\[?`(&str|&String|String|str|f32|f64|i8|i16|i32|i64|u8|u16|u32|u64|usize|isize|bool)`\]?",
            )?,
            struct_word: Regex::new(r"(\{@link [^}]+\} |`[A-Z]\w*` |^|[\s(])struct\b")?,
            library_name: Regex::new(r"`rust_xlsxwriter`(?: (?:crate|library))?")?,
            rust_date_item: Regex::new(
                r"(?m)^\s*(?:- \[?`(?:chrono|jiff)::[^\n]*|\[`(?:chrono|jiff)::[^\]]*`\]:\s*\n?\s*https?://\S+)\n",
            )?,
            rust_name: Regex::new(r"\w+::\w+|\b[a-z][a-z0-9]*(?:_\w+)+\(")?,
        })
    }
}

/// Where a `crate::` link of rustdoc points in the JavaScript documentation.
enum Target {
    Method(String, String),
    Type(String),
    Url(String),
    None,
}

/// The upstream item a doc comment belongs to, which names its page on docs.rs.
#[derive(Clone, Copy)]
pub enum Page<'a> {
    Struct(&'a str),
    Enum(&'a str),
    Method(&'a str, &'a str),
    Field(&'a str, &'a str),
    Variant(&'a str, &'a str),
    Function(&'a str),
    Alias(&'a str),
}

impl Page<'_> {
    /// The JavaScript name of the item, such as `Worksheet.writeRow`.
    fn item(self) -> String {
        match self {
            Page::Struct(name) | Page::Enum(name) | Page::Alias(name) => name.to_string(),
            Page::Method(ty, name) => format!("{ty}.{}", name.to_lower_camel_case()),
            Page::Field(ty, name) | Page::Variant(ty, name) => format!("{ty}.{name}"),
            Page::Function(name) => name.to_lower_camel_case(),
        }
    }
}

/// Converts the rustdoc comments of `rust_xlsxwriter` into JSDoc text, with
/// the Rust examples translated into JavaScript.
pub struct Docs {
    api: rust2js::Api,
    re: Patterns,
    version: String,
    modules: BTreeMap<String, String>,
    pub handwritten: Handwritten,
    pub translated: Cell<usize>,
    pub linked: Cell<usize>,
    /// Names in the converted text that JavaScript does not have.
    unresolved: RefCell<BTreeSet<String>>,
}

impl Docs {
    pub fn new(
        api: rust2js::Api,
        version: &str,
        modules: BTreeMap<String, String>,
        handwritten: Handwritten,
    ) -> Result<Docs, regex::Error> {
        Ok(Docs {
            api,
            re: Patterns::new()?,
            version: version.to_string(),
            modules,
            handwritten,
            translated: Cell::new(0),
            linked: Cell::new(0),
            unresolved: RefCell::default(),
        })
    }

    /// Fail when the converted text names something that JavaScript does not
    /// have.
    pub fn check_resolved(&self) -> Result<()> {
        let unresolved: Vec<String> = self.unresolved.borrow().iter().cloned().collect();
        if !unresolved.is_empty() {
            bail!(
                "the documentation names what JavaScript does not have, \
                 reword it in rust/tools/generator/docs:\n{}",
                unresolved.join("\n")
            );
        }
        Ok(())
    }

    fn unresolved(&self, page: Page, name: &str) {
        self.unresolved
            .borrow_mut()
            .insert(format!("{}: {name}", page.item()));
    }

    pub fn convert(&self, docs: &str, page: Page) -> String {
        let item = page.item();
        let converted: Vec<String> = sections(&self.handwritten.reword(docs))
            .iter()
            .map(
                |section| match self.handwritten.section(&item, &section.heading) {
                    Some(text) => text,
                    None => self.translate(&section.text, page),
                },
            )
            .filter(|text| !text.is_empty())
            .collect();
        let converted = converted.join("\n\n");
        for name in self.re.rust_name.find_iter(&converted) {
            self.unresolved(page, name.as_str());
        }
        converted
    }

    /// Convert the prose, and translate the code blocks between it.
    fn translate(&self, docs: &str, page: Page) -> String {
        let mut out = String::new();
        let mut prose = String::new();
        let mut block: Option<(String, Vec<&str>)> = None;
        for line in docs.lines() {
            let Some(fence) = line.trim_start().strip_prefix("```") else {
                if let Some((_, lines)) = block.as_mut() {
                    lines.push(line);
                } else {
                    prose.push_str(line);
                    prose.push('\n');
                }
                continue;
            };
            match block.take() {
                None => {
                    out.push_str(&self.prose(&prose, page));
                    prose.clear();
                    block = Some((fence.trim().to_string(), Vec::new()));
                }
                Some((lang, lines)) => {
                    for line in self.code_block(&lang, &lines, page) {
                        out.push_str(&line);
                        out.push('\n');
                    }
                }
            }
        }
        out.push_str(&self.prose(&prose, page));
        squeeze_blank_lines(&out)
    }

    fn prose(&self, docs: &str, page: Page) -> String {
        let re = &self.re;
        let text = re.rust_date_item.replace_all(docs, "");
        let text = re.code_definition.replace_all(&text, "");
        let text = re
            .trait_bound
            .replace_all(&text, |c: &Captures| match type_code(&c[1]) {
                Some(code) => format!("of type {code}"),
                None => c[0].to_string(),
            });
        let text = re.trait_name.replace_all(&text, |c: &Captures| {
            type_code(&c[1]).unwrap_or_else(|| c[0].to_string())
        });
        let text = re.crate_reference.replace_all(&text, |c: &Captures| {
            let anchor = c[2].find('#').map_or("", |i| &c[2][i..]);
            let url = match self.target(&c[2]) {
                Target::Url(url) => url,
                Target::Method(ty, method) => self.url(Page::Method(&ty, &method)),
                Target::Type(ty) => format!("{}{anchor}", self.url(Page::Struct(&ty))),
                Target::None => self.module_url("index.html"),
            };
            format!("{}{url}", &c[1])
        });
        let text = re.relative_link.replace_all(&text, |c: &Captures| {
            let anchor = c.get(3).map_or("", |m| m.as_str());
            let url = self.module_url(&format!("{}/index.html{anchor}", &c[2]));
            format!("{}{url}", &c[1])
        });
        let text = re.crate_link.replace_all(&text, |c: &Captures| {
            let label = &c[1];
            let code =
                label.starts_with('`') && label.ends_with('`') && label.matches('`').count() == 2;
            match self.target(&c[2]) {
                Target::Method(ty, method) if code => self.method_link(&ty, &method, page),
                Target::Method(ty, method) => match self.method_target(&ty, &method) {
                    Some(target) => format!("{{@link {target} | {label}}}"),
                    None => label.to_string(),
                },
                Target::Type(ty) if code => format!("{{@link {ty}}}"),
                Target::Type(ty) => format!("{{@link {ty} | {label}}}"),
                Target::Url(url) => format!("[{label}]({url})"),
                Target::None => label.to_string(),
            }
        });
        let text = re.reference_suffix.replace_all(&text, "$1");
        let text = re
            .method_link
            .replace_all(&text, |c: &Captures| match c.get(3) {
                Some(_) => c[0].to_string(),
                None => self.method_link(&c[1], &c[2], page),
            });
        let text = re.error_link.replace_all(&text, "`$1`");
        let text = re.type_link.replace_all(&text, |c: &Captures| {
            if c.get(2).is_some() {
                c[0].to_string()
            } else if self.api.types.contains(&c[1]) {
                format!("{{@link {}}}", &c[1])
            } else {
                format!("`{}`", &c[1])
            }
        });
        let text = re.code_link.replace_all(&text, "$1");
        let text = re
            .path_code
            .replace_all(&text, |c: &Captures| self.method_link(&c[1], &c[2], page));
        let text = re.rust_code.replace_all(&text, |c: &Captures| {
            let code = c.get(1).or(c.get(2)).map_or("", |m| m.as_str());
            match rust2js::expression(&self.api, code) {
                Ok(code) => format!("`{code}`"),
                Err(_) => c[0].to_string(),
            }
        });
        let text = re.tuple_code.replace_all(&text, "`[$1]`");
        let text = re.method_code.replace_all(&text, |c: &Captures| {
            let object = c.get(1).map_or("", |m| m.as_str());
            let name = c[2].to_lower_camel_case();
            if !self.is_callable(&name) {
                self.unresolved(page, &name);
            }
            format!("`{object}{name}({})`", &c[3])
        });
        let text = re.method_name.replace_all(&text, |c: &Captures| {
            let name = c[1].to_lower_camel_case();
            if self.is_callable(&name) {
                format!("`{name}`")
            } else {
                c[0].to_string()
            }
        });
        let text = re.primitive.replace_all(&text, |c: &Captures| match &c[1] {
            "&str" | "&String" | "String" | "str" => "`string`",
            "bool" => "`boolean`",
            _ => "`number`",
        });
        let text = re.struct_word.replace_all(&text, |c: &Captures| {
            if c[1].starts_with(['{', '`']) {
                format!("{}class", &c[1])
            } else {
                format!("{}object", &c[1])
            }
        });
        let text = re.library_name.replace_all(&text, |c: &Captures| {
            if c[0].ends_with("library") || c[0].ends_with("crate") {
                "`wasm-xlsxwriter` library".to_string()
            } else {
                "`wasm-xlsxwriter`".to_string()
            }
        });
        text.into_owned()
    }

    /// Whether JavaScript has a method or a function of this name.
    fn is_callable(&self, name: &str) -> bool {
        let api = &self.api;
        api.methods.contains(name)
            || api.functions.contains(name)
            || api
                .statics
                .iter()
                .any(|path| path.ends_with(&format!(".{name}")))
    }

    /// The TypeDoc target of a method, which is the class for a constructor,
    /// or None when the JavaScript API does not have the method.
    fn method_target(&self, ty: &str, method: &str) -> Option<String> {
        let js_name = method.to_lower_camel_case();
        if (method == "new" || method == "default") && self.api.constructors.contains(ty) {
            Some(ty.to_string())
        } else if self.api.members.contains(&format!("{ty}#{js_name}")) {
            Some(format!("{ty}#{js_name}"))
        } else if self.api.statics.contains(&format!("{ty}.{js_name}")) {
            Some(format!("{ty}.{js_name}"))
        } else {
            None
        }
    }

    fn method_link(&self, ty: &str, method: &str, page: Page) -> String {
        match self.method_target(ty, method) {
            Some(target) if target == ty => format!("{{@link {ty} | `new {ty}()`}}"),
            Some(target) => format!("{{@link {target}}}"),
            None => {
                let name = format!("{ty}.{}()", method.to_lower_camel_case());
                self.unresolved(page, &name);
                format!("`{name}`")
            }
        }
    }

    fn module_url(&self, path: &str) -> String {
        format!(
            "https://docs.rs/rust_xlsxwriter/{}/rust_xlsxwriter/{path}",
            self.version
        )
    }

    /// Resolve a rustdoc path such as `crate::Worksheet::write()` or
    /// `crate::chart#combined-charts`.
    fn target(&self, path: &str) -> Target {
        let path = path.trim_start_matches("crate::");
        let (path, anchor) = path.split_once('#').unwrap_or((path, ""));
        let path = path.trim_end_matches("()");
        let segments: Vec<&str> = path.split("::").filter(|s| !s.is_empty()).collect();
        let is_type = |s: &&str| s.starts_with(|c: char| c.is_ascii_uppercase());
        match segments.as_slice() {
            [.., ty, method] if is_type(ty) && !is_type(method) => {
                if self.api.types.contains(*ty) {
                    Target::Method(ty.to_string(), method.to_string())
                } else {
                    Target::None
                }
            }
            [.., ty] if is_type(ty) => {
                if self.api.types.contains(*ty) {
                    Target::Type(ty.to_string())
                } else {
                    Target::None
                }
            }
            [] => Target::None,
            modules => {
                let anchor = if anchor.is_empty() {
                    String::new()
                } else {
                    format!("#{anchor}")
                };
                Target::Url(self.module_url(&format!("{}/index.html{anchor}", modules.join("/"))))
            }
        }
    }

    fn url(&self, page: Page) -> String {
        let (item, path) = match page {
            Page::Struct(name) => (name, format!("struct.{name}.html")),
            Page::Enum(name) => (name, format!("enum.{name}.html")),
            Page::Method(ty, name) => (ty, format!("struct.{ty}.html#method.{name}")),
            Page::Field(ty, name) => (ty, format!("struct.{ty}.html#structfield.{name}")),
            Page::Variant(ty, name) => (ty, format!("enum.{ty}.html#variant.{name}")),
            Page::Function(name) => (name, format!("fn.{name}.html")),
            Page::Alias(name) => (name, format!("type.{name}.html")),
        };
        match self.modules.get(item) {
            Some(module) => self.module_url(&format!("{module}/{path}")),
            None => self.module_url(&path),
        }
    }

    /// The JavaScript translation of a Rust code block, or a link to the Rust
    /// example when it cannot be translated. Shell commands are dropped, and in
    /// blocks of other languages only the lines that are Rust statements are
    /// translated.
    fn code_block(&self, lang: &str, lines: &[&str], page: Page) -> Vec<String> {
        if lang == "bash" {
            return Vec::new();
        }
        if !matches!(lang, "" | "rust" | "ignore") {
            let mut kept = vec![format!("```{lang}")];
            kept.extend(lines.iter().map(|line| {
                let indent = &line[..line.len() - line.trim_start().len()];
                line.split_once(';')
                    .and_then(|(code, rest)| {
                        let code = rust2js::expression(&self.api, code).ok()?;
                        Some(format!("{indent}{code};{rest}"))
                    })
                    .unwrap_or_else(|| line.to_string())
            }));
            kept.push("```".to_string());
            return kept;
        }
        match rust2js::example(&self.api, &lines.join("\n")) {
            Ok(code) => {
                self.translated.set(self.translated.get() + 1);
                let mut kept = vec!["```ts".to_string()];
                kept.extend(code.lines().map(|line| {
                    if line.trim_start().starts_with("//") {
                        self.prose(line, page)
                    } else {
                        line.to_string()
                    }
                }));
                kept.push("```".to_string());
                kept
            }
            Err(_) => {
                self.linked.set(self.linked.get() + 1);
                vec![format!(
                    "See the Rust example in the [rust_xlsxwriter documentation]({}).",
                    self.url(page)
                )]
            }
        }
    }
}

/// The TypeScript type of the values that implement an upstream conversion
/// trait, as rustdoc code that links to the type when it has a name.
fn type_code(trait_name: &str) -> Option<String> {
    let ts_type = match trait_name {
        "IntoExcelData" => "ExcelData",
        name => conversion(name)?.ts_type,
    };
    if ts_type.chars().all(char::is_alphanumeric) {
        Some(format!("[`{ts_type}`]"))
    } else {
        Some(format!("`{ts_type}`"))
    }
}

fn squeeze_blank_lines(text: &str) -> String {
    let mut out: Vec<&str> = Vec::new();
    for line in text.lines() {
        if line.trim().is_empty() && out.last().is_none_or(|l| l.trim().is_empty()) {
            continue;
        }
        out.push(line.trim_end());
    }
    while out.last().is_some_and(|l| l.is_empty()) {
        out.pop();
    }
    out.join("\n")
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;

    use super::{Docs, Handwritten, Page};

    fn docs() -> Result<Docs, regex::Error> {
        let mut api = rust2js::Api::default();
        for name in ["Format", "Color", "Workbook", "Worksheet"] {
            api.types.insert(name.to_string());
            api.classes.insert(name.to_string());
        }
        api.enums
            .extend(["Color", "FormatAlign"].map(str::to_string));
        api.constructors.insert("Workbook".to_string());
        api.methods
            .extend(["addWorksheet", "setAlign", "setBold", "setPageOrder"].map(str::to_string));
        for member in [
            "Format#setBold",
            "Worksheet#addTable",
            "Workbook#addWorksheet",
        ] {
            api.members.insert(member.to_string());
        }
        let modules = BTreeMap::from([("Worksheet".to_string(), "worksheet".to_string())]);
        Docs::new(api, "0.105.0", modules, Handwritten::default())
    }

    #[test]
    fn converts_links_and_names() -> Result<(), regex::Error> {
        let text = "- [`Format::set_bold()`]: Bold.\n\nSee [`Format::set_bold()`] and [`Color`], a sub struct.\n\nUse [`FormatAlign::Center`] with `set_align()`.";
        assert_eq!(
            docs()?.convert(text, Page::Struct("Format")),
            "- {@link Format#setBold}: Bold.\n\nSee {@link Format#setBold} and {@link Color}, a sub object.\n\nUse `\"Center\"` with `setAlign()`."
        );
        Ok(())
    }

    #[test]
    fn converts_rust_terms() -> Result<(), regex::Error> {
        let text = "Takes dates that implement [`IntoExcelDateTime`], such as `(\"Sheet1\", 0, 0)`.\n\n\
                    - [`XlsxError::ParameterError`] - Raised for `Color::RGB(0xFF)` and [`f64::NAN`].";
        assert_eq!(
            docs()?.convert(text, Page::Struct("Format")),
            "Takes dates of type `Date | ExcelDateTime`, such as `[\"Sheet1\", 0, 0]`.\n\n\
             - `ParameterError` - Raised for `{ RGB: 0xFF }` and `NaN`."
        );
        Ok(())
    }

    #[test]
    fn resolves_crate_links() -> Result<(), regex::Error> {
        let text = "[`Worksheet::add_table()`](crate::Worksheet::add_table) and [Charts](crate::chart#combined-charts).";
        assert_eq!(
            docs()?.convert(text, Page::Struct("Worksheet")),
            "{@link Worksheet#addTable} and \
             [Charts](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/chart/index.html#combined-charts)."
        );
        Ok(())
    }

    #[test]
    fn resolves_reference_definitions_and_relative_links() -> Result<(), regex::Error> {
        let text = "See [`Workbook::add_worksheet()`] and [outlines](../worksheet/index.html#outlines).\n\n\
                    [`Workbook::add_worksheet()`]: crate::Workbook::add_worksheet\n\
                    [`Jiff`]: https://docs.rs/jiff\n\
                    [Categories]: crate::Format#number-format-categories";
        assert_eq!(
            docs()?.convert(text, Page::Struct("Workbook")),
            "See {@link Workbook#addWorksheet} and \
             [outlines](https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/worksheet/index.html#outlines).\n\n\
             [Categories]: \
             https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/struct.Format.html#number-format-categories"
        );
        Ok(())
    }

    #[test]
    fn translates_examples_and_keeps_text_blocks() -> Result<(), regex::Error> {
        let text = "Intro.\n\n```\n# use rust_xlsxwriter::Workbook;\n# fn main() {\nlet mut workbook = Workbook::new();\n\
                    // Add a worksheet.\nlet worksheet = workbook.add_worksheet();\n# }\n```\n\n```text\n=SUM(A1)\nworkbook.add_worksheet();\n```";
        assert_eq!(
            docs()?.convert(text, Page::Struct("Workbook")),
            "Intro.\n\n```ts\nconst workbook = new Workbook();\n// Add a worksheet.\nconst worksheet = workbook.addWorksheet();\n```\n\n\
             ```text\n=SUM(A1)\nworkbook.addWorksheet();\n```"
        );
        Ok(())
    }

    #[test]
    fn keeps_the_layout_of_text_blocks() -> Result<(), regex::Error> {
        let text = "```text\n    // Global.\n    workbook.add_worksheet(); // Sheet1\n```";
        assert_eq!(
            docs()?.convert(text, Page::Struct("Workbook")),
            "```text\n    // Global.\n    workbook.addWorksheet(); // Sheet1\n```"
        );
        Ok(())
    }

    #[test]
    fn converts_names_in_code() -> Result<(), regex::Error> {
        let docs = docs()?;
        assert_eq!(
            docs.convert(
                "Use `format.set_bold()` or `set_page_order(false)`, not `set_align` or `page_order`.",
                Page::Struct("Format")
            ),
            "Use `format.setBold()` or `setPageOrder(false)`, not `setAlign` or `page_order`."
        );
        assert!(docs.check_resolved().is_ok());
        Ok(())
    }

    #[test]
    fn reports_names_that_javascript_does_not_have() -> Result<(), regex::Error> {
        let docs = docs()?;
        docs.convert(
            "See [`Workbook::save()`] and `set_bg_color()`.\n\n```text\nworkbook.define_name(\"A\")?;\n```",
            Page::Method("Workbook", "new"),
        );
        let error = docs
            .check_resolved()
            .map_or_else(|e| e.to_string(), |()| String::new());
        assert!(error.ends_with(
            "Workbook.new: Workbook.save()\nWorkbook.new: define_name(\nWorkbook.new: setBgColor"
        ));
        Ok(())
    }

    #[test]
    fn keeps_the_layout_of_examples() -> Result<(), regex::Error> {
        let text = "```\nlet workbook = Workbook::new()\n    .add_worksheet()\n    .add_worksheet(); // Sheet2\n\
                    let data = [\n    1,\n    // The rest.\n    2,\n];\n```";
        assert_eq!(
            docs()?.convert(text, Page::Struct("Workbook")),
            "```ts\nconst workbook = new Workbook()\n  .addWorksheet()\n  .addWorksheet(); // Sheet2\n\
             const data = [\n  1,\n  // The rest.\n  2,\n];\n```"
        );
        Ok(())
    }

    #[test]
    fn links_examples_that_cannot_be_translated() -> Result<(), regex::Error> {
        let text = "```\nlet worksheet = Worksheet::new();\n```";
        assert_eq!(
            docs()?.convert(text, Page::Method("Worksheet", "new")),
            "See the Rust example in the [rust_xlsxwriter documentation]\
             (https://docs.rs/rust_xlsxwriter/0.105.0/rust_xlsxwriter/worksheet/struct.Worksheet.html#method.new)."
        );
        Ok(())
    }
}
