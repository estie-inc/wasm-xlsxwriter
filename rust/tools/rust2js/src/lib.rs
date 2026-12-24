//! Translate Rust code that uses rust_xlsxwriter into JavaScript that uses
//! wasm-xlsxwriter.

mod example;
mod translate;

use std::fs;
use std::path::Path;

use anyhow::Result;
use regex::Regex;

pub use example::{example, expression};
pub use translate::{Api, Translator, CONSTRUCTORS};

/// Read the names exported by the package, and why upstream methods are
/// missing from it.
pub fn read_api(dts: &Path, coverage: &Path) -> Result<Api> {
    let mut api = Api::default();
    read_declarations(&fs::read_to_string(dts)?, &mut api)?;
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

/// Add the names that TypeScript declarations export.
pub fn read_declarations(text: &str, api: &mut Api) -> Result<()> {
    let class = Regex::new(r"(?ms)^export class (\w+) \{(.*?)^\}")?;
    let member = Regex::new(r"(?m)^    (static )?(\w+)\(")?;
    let names = |pattern: &str| -> Result<Vec<String>> {
        Ok(Regex::new(pattern)?
            .captures_iter(text)
            .map(|c| c[1].to_string())
            .collect())
    };
    api.enums.extend(names(
        r#"(?m)^export type (\w+)(?:<\w+>)? =\s+\|?\s*(?:"|\{)"#,
    )?);
    api.properties.extend(names(r"(?m)^    (\w+): ")?);
    api.functions
        .extend(names(r"(?m)^export function (\w+)\(")?);
    api.types
        .extend(names(r"(?m)^export (?:type|interface|class) (\w+)")?);
    api.aliases.extend(
        Regex::new(r"(?m)^export type (\w+) = (\w+);$")?
            .captures_iter(text)
            .map(|c| (c[1].to_string(), c[2].to_string())),
    );
    for found in class.captures_iter(text) {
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
    Ok(())
}
