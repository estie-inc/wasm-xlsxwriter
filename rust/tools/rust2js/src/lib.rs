//! Translate Rust code that uses rust_xlsxwriter into JavaScript that uses
//! wasm-xlsxwriter.

mod translate;

use std::collections::HashSet;
use std::fs;
use std::path::Path;

use anyhow::Result;
use regex::Regex;

pub use translate::{Api, Translator, CONSTRUCTORS};

/// Read the names exported by the package, and why upstream methods are
/// missing from it.
pub fn read_api(dts: &Path, coverage: &Path) -> Result<Api> {
    let text = fs::read_to_string(dts)?;
    let class = Regex::new(r"(?ms)^export class (\w+) \{(.*?)^\}")?;
    let member = Regex::new(r"(?m)^    (static )?(\w+)\(")?;
    let enum_ = Regex::new(r#"(?m)^export type (\w+)(?:<\w+>)? =\s+\|?\s*(?:"|\{)"#)?;
    let mut api = Api {
        classes: HashSet::new(),
        enums: enum_
            .captures_iter(&text)
            .map(|c| c[1].to_string())
            .collect(),
        methods: HashSet::new(),
        statics: HashSet::new(),
        members: HashSet::new(),
        constructors: HashSet::new(),
        properties: Regex::new(r"(?m)^    (\w+): ")?
            .captures_iter(&text)
            .map(|c| c[1].to_string())
            .collect(),
        functions: Regex::new(r"(?m)^export function (\w+)\(")?
            .captures_iter(&text)
            .map(|c| c[1].to_string())
            .collect(),
        types: Regex::new(r"(?m)^export (?:type|interface|class) (\w+)")?
            .captures_iter(&text)
            .map(|c| c[1].to_string())
            .collect(),
        aliases: Regex::new(r"(?m)^export type (\w+) = (\w+);$")?
            .captures_iter(&text)
            .map(|c| (c[1].to_string(), c[2].to_string()))
            .collect(),
        missing: Default::default(),
    };
    for found in class.captures_iter(&text) {
        let name = found[1].to_string();
        for m in member.captures_iter(&found[2]) {
            match (&m.get(1), &m[2]) {
                (_, "constructor") => {
                    api.constructors.insert(name.clone());
                }
                (Some(_), method) => {
                    api.statics.insert(format!("{name}.{method}"));
                }
                (None, method) => {
                    api.methods.insert(method.to_string());
                    api.members.insert(format!("{name}#{method}"));
                }
            }
        }
        api.classes.insert(name);
    }
    let row = Regex::new(r"(?m)^\| `(\w+)\.(\w+)` \| (.+) \|$")?;
    for found in row.captures_iter(&fs::read_to_string(coverage)?) {
        api.missing
            .entry(found[2].to_string())
            .or_insert_with(|| found[3].to_string());
        api.missing
            .entry(format!("{}.{}", &found[1], &found[2]))
            .or_insert_with(|| found[3].to_string());
    }
    Ok(api)
}
