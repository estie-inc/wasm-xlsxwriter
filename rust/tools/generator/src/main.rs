mod codegen;
mod config;
mod docs;
mod enums;
mod functions;
mod model;
mod report;
mod rustdoc;
mod structs;
mod types;

use std::collections::BTreeMap;
use std::fs;
use std::path::Path;
use std::process::ExitCode;

use anyhow::{Context, Result};

fn main() -> Result<ExitCode> {
    let check = std::env::args().any(|arg| arg == "--check");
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
    let docs = docs::Docs::new(&version);
    let output = codegen::generate(&model, &docs)?;
    let files = output.files;
    let report = report::render(&version, &model, &output.outcomes);

    if check {
        let mut stale: Vec<String> = stale_files(&out_dir, &files)?
            .into_iter()
            .map(|file| format!("rust/src/generated/{file}"))
            .collect();
        if fs::read_to_string(&report_path).ok().as_deref() != Some(report.as_str()) {
            stale.push("docs/coverage.md".to_string());
        }
        if stale.is_empty() {
            return Ok(ExitCode::SUCCESS);
        }
        for file in stale {
            eprintln!("out of date: {file}");
        }
        eprintln!(
            "run `cargo run` in rust/tools/generator, `npm run build` and `npm run api:update`, and commit the result"
        );
        return Ok(ExitCode::FAILURE);
    }

    write_files(&out_dir, &files)?;
    fs::write(&report_path, report)?;
    Ok(ExitCode::SUCCESS)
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

fn stale_files(out_dir: &Path, files: &BTreeMap<String, String>) -> Result<Vec<String>> {
    let existing = existing_files(out_dir)?;
    let mut stale: Vec<String> = files
        .iter()
        .filter(|(name, contents)| existing.get(*name) != Some(contents))
        .map(|(name, _)| name.clone())
        .collect();
    stale.extend(
        existing
            .keys()
            .filter(|name| !files.contains_key(*name))
            .cloned(),
    );
    Ok(stale)
}

fn write_files(out_dir: &Path, files: &BTreeMap<String, String>) -> Result<()> {
    fs::create_dir_all(out_dir)?;
    for name in existing_files(out_dir)?.keys() {
        if !files.contains_key(name) {
            fs::remove_file(out_dir.join(name))?;
        }
    }
    for (name, contents) in files {
        fs::write(out_dir.join(name), contents)?;
    }
    Ok(())
}
