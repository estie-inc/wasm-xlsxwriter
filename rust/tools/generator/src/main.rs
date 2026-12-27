mod codegen;
mod config;
mod docs;
mod enums;
mod functions;
mod handwritten;
mod model;
mod report;
mod rustdoc;
mod structs;
mod types;

use std::collections::BTreeMap;
use std::fs;
use std::path::Path;

use anyhow::{Context, Result};

fn main() -> Result<()> {
    let rust_dir = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../..")
        .canonicalize()?;
    let out_dir = rust_dir.join("src/generated");
    let report_path = rust_dir.join("../docs/coverage.md");

    let krate = rustdoc::load_upstream(&rust_dir)?;
    let model = model::Model::new(&krate);
    let version = krate
        .crate_version
        .clone()
        .context("rustdoc JSON has no crate version")?;
    let undocumented = docs::Docs::new(
        rust2js::Api::default(),
        &version,
        handwritten::Handwritten::default(),
    )?;
    let exported = codegen::generate(&model, &undocumented)?;
    let mut sources = rust2js::read_sources(&rust_dir.join("src/wrapper"))?;
    sources.extend(
        exported
            .files
            .into_iter()
            .filter(|(name, _)| name != codegen::HIDDEN)
            .map(|(_, source)| source),
    );
    let coverage = report::render(&version, &model, &exported.outcomes, &undocumented);
    let api = rust2js::read_api(&sources, &coverage)?;
    let handwritten =
        handwritten::Handwritten::load(&Path::new(env!("CARGO_MANIFEST_DIR")).join("docs"))?;
    let docs = docs::Docs::new(api, &version, handwritten)?;
    let output = codegen::generate(&model, &docs)?;
    docs.handwritten.check_used()?;
    docs.check_resolved()?;
    let files = output.files;
    let report = report::render(&version, &model, &output.outcomes, &docs);

    write_files(&out_dir, &files)?;
    write_if_changed(&report_path, &report)?;
    Ok(())
}

fn existing_files(out_dir: &Path) -> Result<BTreeMap<String, String>> {
    let mut existing = BTreeMap::new();
    if !out_dir.exists() {
        return Ok(existing);
    }
    for entry in fs::read_dir(out_dir)? {
        let path = entry?.path();
        if path.extension().is_some_and(|ext| ext == "rs") {
            let name = path
                .file_name()
                .context("file name")?
                .to_string_lossy()
                .into_owned();
            existing.insert(name, fs::read_to_string(&path)?);
        }
    }
    Ok(existing)
}

fn write_files(out_dir: &Path, files: &BTreeMap<String, String>) -> Result<()> {
    fs::create_dir_all(out_dir)?;
    for name in existing_files(out_dir)?.keys() {
        if !files.contains_key(name) {
            fs::remove_file(out_dir.join(name))?;
        }
    }
    for (name, contents) in files {
        write_if_changed(&out_dir.join(name), contents)?;
    }
    Ok(())
}

/// Leaving an unchanged file alone keeps its modification time, so cargo does
/// not rebuild the crate.
fn write_if_changed(path: &Path, contents: &str) -> Result<()> {
    if fs::read_to_string(path).ok().as_deref() != Some(contents) {
        fs::write(path, contents)?;
    }
    Ok(())
}
