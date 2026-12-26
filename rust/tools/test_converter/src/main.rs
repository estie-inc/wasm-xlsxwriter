//! Convert the integration tests of rust_xlsxwriter into vitest tests.
//!
//! Usage: `cargo run -- <path to a rust_xlsxwriter checkout>`. The checkout
//! should be at the version locked in `rust/Cargo.lock`.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::fmt::Write as _;
use std::fs;
use std::path::{Path, PathBuf};

use anyhow::{bail, Context, Result};
use regex::Regex;
use syn::{Expr, Item, Meta};

use rust2js::{read_api, read_sources, Api, Translator};

/// Features of rust_xlsxwriter enabled in the wasm build.
const FEATURES: &[&str] = &["wasm", "chrono"];

const HEADER: &str =
    "// Converted from the rust_xlsxwriter integration tests by rust/tools/test_converter.
// Do not edit by hand.
//
// SPDX-License-Identifier: MIT OR Apache-2.0
//
";

struct Case {
    name: String,
    unique: String,
    function: String,
    ignore_files: Vec<String>,
    ignore_elements: Vec<(String, String)>,
    ignore_spans: bool,
}

impl Case {
    fn options(&self) -> String {
        let mut options = Vec::new();
        if !self.ignore_files.is_empty() {
            let files: Vec<String> = self.ignore_files.iter().map(|f| json(f)).collect();
            options.push(format!("ignoreFiles: [{}]", files.join(", ")));
        }
        if !self.ignore_elements.is_empty() {
            let elements: Vec<String> = self
                .ignore_elements
                .iter()
                .map(|(f, p)| format!("{}: {}", json(f), json(p)))
                .collect();
            options.push(format!("ignoreElements: {{ {} }}", elements.join(", ")));
        }
        if self.ignore_spans {
            options.push("ignoreSpans: true".to_string());
        }
        if options.is_empty() {
            String::new()
        } else {
            format!(", {{ {} }}", options.join(", "))
        }
    }
}

struct Converted {
    stem: String,
    functions: Vec<String>,
    cases: Vec<Case>,
    /// Functions that could not be converted, with the reason.
    failed: HashMap<String, String>,
    imports: BTreeSet<String>,
    helpers: BTreeSet<String>,
    inputs: BTreeSet<String>,
}

enum Outcome {
    Converted(Converted),
    Skipped {
        stem: String,
        cases: usize,
        reason: String,
    },
}

fn main() -> Result<()> {
    let upstream = PathBuf::from(
        std::env::args()
            .nth(1)
            .context("usage: test_converter <rust_xlsxwriter checkout>")?,
    );
    let repo = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../..")
        .canonicalize()?;
    let out_dir = repo.join("test/upstream");
    let mut sources = read_sources(&repo.join("rust/src/generated"))?;
    sources.extend(read_sources(&repo.join("rust/src/wrapper"))?);
    let api = read_api(
        &sources,
        &fs::read_to_string(repo.join("docs/coverage.md"))?,
    )?;
    let tests_dir = upstream.join("tests/integration");
    let copyright = Regex::new(r"(?m)^// Copyright .*$")?;

    let mut groups: BTreeMap<String, Vec<Outcome>> = BTreeMap::new();
    let mut copyrights: BTreeMap<String, BTreeSet<String>> = BTreeMap::new();
    for stem in enabled_modules(&tests_dir.join("main.rs"))? {
        let source = fs::read_to_string(tests_dir.join(format!("{stem}.rs")))?;
        let outcome = convert_file(&api, &stem, &source);
        let group = group_of(&stem);
        copyrights
            .entry(group.clone())
            .or_default()
            .extend(copyright.find_iter(&source).map(|m| m.as_str().to_string()));
        groups.entry(group).or_default().push(outcome);
    }

    clean(&out_dir)?;
    let mut inputs = BTreeSet::new();
    let mut skipped = Vec::new();
    let mut converted_cases = 0;
    for (group, outcomes) in &groups {
        fs::write(
            out_dir.join(format!("{group}.test.ts")),
            render_group(outcomes, &copyrights[group]),
        )?;
        for outcome in outcomes {
            match outcome {
                Outcome::Converted(c) => {
                    for case in &c.cases {
                        match c.skip_reason(case) {
                            Some(reason) => skipped.push((case.title(), 1, reason)),
                            None => {
                                converted_cases += 1;
                                inputs.insert(format!("{}.xlsx", case.name));
                            }
                        }
                    }
                    inputs.extend(c.inputs.iter().cloned());
                }
                Outcome::Skipped {
                    stem,
                    cases,
                    reason,
                } => skipped.push((stem.clone(), *cases, reason.clone())),
            }
        }
    }

    let input_dir = out_dir.join("input");
    for input in &inputs {
        let target = input_dir.join(input);
        if let Some(parent) = target.parent() {
            fs::create_dir_all(parent)?;
        }
        fs::copy(upstream.join("tests/input").join(input), &target)
            .with_context(|| input.clone())?;
    }
    for license in ["LICENSE_MIT", "LICENSE_Apache2.0"] {
        fs::copy(upstream.join(license), out_dir.join(license))?;
    }
    fs::write(
        out_dir.join("README.md"),
        render_readme(converted_cases, &skipped),
    )?;
    let skipped_cases: usize = skipped.iter().map(|(_, cases, _)| cases).sum();
    println!("converted {converted_cases} cases, skipped {skipped_cases} cases");
    Ok(())
}

/// Modules of tests/integration/main.rs whose `cfg` holds for the wasm build.
fn enabled_modules(main_rs: &Path) -> Result<Vec<String>> {
    let file = syn::parse_file(&fs::read_to_string(main_rs)?)?;
    let mut modules = Vec::new();
    for item in file.items {
        if let Item::Mod(module) = item {
            let name = module.ident.to_string();
            if name != "common" && module.attrs.iter().all(cfg_enabled) {
                modules.push(name);
            }
        }
    }
    Ok(modules)
}

fn cfg_enabled(attr: &syn::Attribute) -> bool {
    if !attr.path().is_ident("cfg") {
        return true;
    }
    match attr.parse_args::<Meta>() {
        Ok(meta) => eval_cfg(&meta),
        Err(_) => false,
    }
}

fn eval_cfg(meta: &Meta) -> bool {
    match meta {
        Meta::NameValue(nv) if nv.path.is_ident("feature") => match &nv.value {
            Expr::Lit(syn::ExprLit {
                lit: syn::Lit::Str(s),
                ..
            }) => FEATURES.contains(&s.value().as_str()),
            _ => false,
        },
        Meta::List(list) => {
            let nested = list.parse_args_with(
                syn::punctuated::Punctuated::<Meta, syn::Token![,]>::parse_terminated,
            );
            let Ok(nested) = nested else { return false };
            if list.path.is_ident("not") {
                !nested.iter().all(eval_cfg)
            } else if list.path.is_ident("any") {
                nested.iter().any(eval_cfg)
            } else {
                nested.iter().all(eval_cfg)
            }
        }
        _ => false,
    }
}

fn group_of(stem: &str) -> String {
    let prefix: String = stem.chars().take_while(|c| !c.is_ascii_digit()).collect();
    prefix.trim_end_matches('_').to_string()
}

fn convert_file(api: &Api, stem: &str, source: &str) -> Outcome {
    match convert(api, stem, source) {
        Ok(converted) if converted.functions.is_empty() => {
            let mut reasons: Vec<&String> = converted.failed.values().collect();
            reasons.sort();
            reasons.dedup();
            let reason = reasons
                .iter()
                .map(|r| format!("not converted: {r}"))
                .collect::<Vec<_>>()
                .join("; ");
            Outcome::Skipped {
                stem: stem.to_string(),
                cases: converted.cases.len(),
                reason,
            }
        }
        Ok(converted) => Outcome::Converted(converted),
        Err(e) => Outcome::Skipped {
            stem: stem.to_string(),
            cases: 0,
            reason: format!("not converted: {e}"),
        },
    }
}

/// Convert the functions that the `TestRunner` chains of a file call, leaving
/// out the cases whose function is disabled by `cfg` in the wasm build.
fn convert(api: &Api, stem: &str, source: &str) -> Result<Converted> {
    let file = syn::parse_file(source)?;
    let disabled: HashSet<String> = file
        .items
        .iter()
        .filter_map(|item| match item {
            Item::Fn(function) if !function.attrs.iter().all(cfg_enabled) => {
                Some(function.sig.ident.to_string())
            }
            _ => None,
        })
        .collect();
    let mut cases = test_cases(source)?;
    cases.retain(|case| !disabled.contains(&case.function));
    let mut converted = Converted {
        stem: stem.to_string(),
        functions: Vec::new(),
        cases: Vec::new(),
        failed: HashMap::new(),
        imports: BTreeSet::new(),
        helpers: BTreeSet::new(),
        inputs: BTreeSet::new(),
    };
    let used: HashSet<&str> = cases.iter().map(|c| c.function.as_str()).collect();
    for item in &file.items {
        let Item::Fn(function) = item else { continue };
        let name = function.sig.ident.to_string();
        if !used.contains(name.as_str()) {
            continue;
        }
        let mut translator = Translator::new(api);
        match translator.function_body(&function.block) {
            Ok(body) => {
                converted.functions.push(format!(
                    "function {stem}_{name}(): Workbook {{\n{}\n}}\n",
                    body.join("\n")
                ));
                converted.imports.extend(translator.imports);
                converted.helpers.extend(translator.helpers);
                converted.inputs.extend(translator.inputs);
            }
            Err(reason) => {
                converted.failed.insert(name, reason);
            }
        }
    }
    converted.cases = cases;
    Ok(converted)
}

impl Converted {
    fn skip_reason(&self, case: &Case) -> Option<String> {
        self.failed
            .get(&case.function)
            .map(|reason| format!("not converted: {reason}"))
    }
}

impl Case {
    fn title(&self) -> String {
        if self.unique.is_empty() {
            self.name.clone()
        } else {
            format!("{} ({})", self.name, self.unique)
        }
    }
}

/// Read every `TestRunner` chain of the `#[test]` functions in a file.
fn test_cases(source: &str) -> Result<Vec<Case>> {
    let chain = Regex::new(r"(?s)common::TestRunner::new\(\)(.*?)\.initialize\(\)")?;
    let call = Regex::new(r#"(?s)\.(\w+)\(((?:"(?:[^"\\]|\\.)*"|[^()])*)\)"#)?;
    let string = Regex::new(r#""((?:[^"\\]|\\.)*)""#)?;
    let mut cases = Vec::new();
    for found in chain.captures_iter(source) {
        let mut case = Case {
            name: String::new(),
            unique: String::new(),
            function: String::new(),
            ignore_files: Vec::new(),
            ignore_elements: Vec::new(),
            ignore_spans: false,
        };
        for op in call.captures_iter(&found[1]) {
            let args: Vec<String> = string
                .captures_iter(&op[2])
                .map(|s| unescape(&s[1]))
                .collect();
            match &op[1] {
                "set_name" => case.name = single(&args, "set_name")?,
                "set_function" => case.function = op[2].trim().to_string(),
                "unique" => case.unique = single(&args, "unique")?,
                "ignore_calc_chain" => case.ignore_files.extend(
                    [
                        "xl/calcChain.xml",
                        "[Content_Types].xml",
                        "xl/_rels/workbook.xml.rels",
                    ]
                    .map(str::to_string),
                ),
                "ignore_file" => case.ignore_files.push(single(&args, "ignore_file")?),
                "ignore_elements" => match args.as_slice() {
                    [file, pattern] => case.ignore_elements.push((file.clone(), pattern.clone())),
                    _ => bail!("ignore_elements takes a file and a pattern"),
                },
                "ignore_worksheet_spans" => case.ignore_spans = true,
                "has_macros" => {}
                other => bail!("unknown TestRunner option {other}"),
            }
        }
        if case.name.is_empty() || case.function.is_empty() {
            bail!("TestRunner without a name or function");
        }
        cases.push(case);
    }
    if cases.is_empty() {
        bail!("no TestRunner");
    }
    Ok(cases)
}

fn single(args: &[String], option: &str) -> Result<String> {
    match args {
        [arg] => Ok(arg.clone()),
        _ => bail!("{option} takes one string"),
    }
}

fn unescape(text: &str) -> String {
    text.replace("\\\\", "\\").replace("\\\"", "\"")
}

fn json(text: &str) -> String {
    serde_json::Value::from(text).to_string()
}

fn render_group(outcomes: &[Outcome], copyrights: &BTreeSet<String>) -> String {
    let mut imports = BTreeSet::new();
    let mut helpers: BTreeSet<String> = BTreeSet::from(["assertMatchesExcel".to_string()]);
    for outcome in outcomes {
        if let Outcome::Converted(c) = outcome {
            imports.extend(c.imports.iter().cloned());
            helpers.extend(c.helpers.iter().cloned());
        }
    }
    let mut out = String::from(HEADER);
    for line in copyrights {
        let _ = writeln!(out, "{line}");
    }
    out.push('\n');
    if !imports.is_empty() {
        let _ = writeln!(
            out,
            "import {{ {} }} from \"wasm-xlsxwriter/web\";",
            imports.into_iter().collect::<Vec<_>>().join(", ")
        );
    }
    let _ = writeln!(out, "import {{ beforeAll, test }} from \"vitest\";");
    let _ = writeln!(out, "import {{ initWasModule }} from \"../common\";");
    let _ = writeln!(
        out,
        "import {{ {} }} from \"./harness\";\n",
        helpers.into_iter().collect::<Vec<_>>().join(", ")
    );
    let _ = writeln!(
        out,
        "beforeAll(async () => {{\n  await initWasModule();\n}});\n"
    );
    for outcome in outcomes {
        match outcome {
            Outcome::Converted(c) => {
                for function in &c.functions {
                    out.push_str(function);
                    out.push('\n');
                }
                for case in &c.cases {
                    let title = case.title();
                    if let Some(reason) = c.skip_reason(case) {
                        let _ = writeln!(
                            out,
                            "test.skip({}, () => {{}});\n",
                            json(&format!("{title}: {reason}"))
                        );
                        continue;
                    }
                    let options = case.options();
                    let _ = writeln!(
                        out,
                        "test({}, async () => {{\n  await assertMatchesExcel({}_{}(), {}{options});\n}});\n",
                        json(&title),
                        c.stem,
                        case.function,
                        json(&case.name)
                    );
                }
            }
            Outcome::Skipped { stem, reason, .. } => {
                let _ = writeln!(
                    out,
                    "test.skip({}, () => {{}});\n",
                    json(&format!("{stem}: {reason}"))
                );
            }
        }
    }
    out
}

fn render_readme(converted: usize, skipped: &[(String, usize, String)]) -> String {
    let mut out = String::from(
        "# Tests converted from rust_xlsxwriter\n\n\
         The `*.test.ts` files are converted from the integration tests of\n\
         [rust_xlsxwriter](https://github.com/jmcnamara/rust_xlsxwriter) by `rust/tools/test_converter`,\n\
         and `input/` holds the Excel files they compare against. Both are by John McNamara and\n\
         licensed under MIT or Apache-2.0, see `LICENSE_MIT` and `LICENSE_Apache2.0`.\n\n",
    );
    let skipped_cases: usize = skipped.iter().map(|(_, cases, _)| cases).sum();
    let _ = writeln!(
        out,
        "Converted test cases: {converted}. Skipped test cases: {skipped_cases}.\n"
    );
    let _ = writeln!(
        out,
        "| Test file or case | Reason it is skipped |\n| --- | --- |"
    );
    for (stem, _, reason) in skipped {
        let _ = writeln!(out, "| `{stem}` | {} |", reason.replace('|', "\\|"));
    }
    out
}

fn clean(out_dir: &Path) -> Result<()> {
    for entry in fs::read_dir(out_dir)? {
        let entry = entry?;
        let path = entry.path();
        let name = entry.file_name().to_string_lossy().into_owned();
        if name.ends_with(".test.ts") {
            fs::remove_file(&path)?;
        } else if name == "input" {
            fs::remove_dir_all(&path)?;
        }
    }
    Ok(())
}
