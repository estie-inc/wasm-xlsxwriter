use std::fs::File;
use std::io::BufReader;
use std::path::{Path, PathBuf};
use std::process::Command;

use anyhow::{bail, Context, Result};
use rustdoc_types::Crate;

/// Build the rustdoc JSON of the `rust_xlsxwriter` version locked in
/// `rust/Cargo.lock`, with the same features and target as the wasm build.
pub fn load_upstream(rust_dir: &Path) -> Result<Crate> {
    let status = Command::new("cargo")
        .current_dir(rust_dir)
        .args([
            "rustdoc",
            "--quiet",
            "-p",
            "rust_xlsxwriter",
            "--lib",
            "--target",
            "wasm32-unknown-unknown",
            "--",
            "-Z",
            "unstable-options",
            "--output-format",
            "json",
            "--document-hidden-items",
        ])
        .status()
        .context("failed to run cargo rustdoc")?;
    if !status.success() {
        bail!("cargo rustdoc failed: {status}");
    }

    let path = target_dir(rust_dir)?.join("wasm32-unknown-unknown/doc/rust_xlsxwriter.json");
    let file = File::open(&path).with_context(|| format!("failed to open {}", path.display()))?;
    let json: serde_json::Value = serde_json::from_reader(BufReader::new(file))
        .with_context(|| format!("failed to parse {}", path.display()))?;
    let format_version = &json["format_version"];
    if *format_version != rustdoc_types::FORMAT_VERSION {
        bail!(
            "rustdoc JSON format {format_version} does not match rustdoc-types {}; \
             set rustdoc-types to \"=0.{format_version}.0\" in rust/tools/generator/Cargo.toml",
            rustdoc_types::FORMAT_VERSION
        );
    }
    Ok(serde_json::from_value(json)?)
}

fn target_dir(rust_dir: &Path) -> Result<PathBuf> {
    let output = Command::new("cargo")
        .current_dir(rust_dir)
        .args(["metadata", "--format-version", "1", "--no-deps"])
        .output()
        .context("failed to run cargo metadata")?;
    if !output.status.success() {
        bail!(
            "cargo metadata failed: {}",
            String::from_utf8_lossy(&output.stderr)
        );
    }
    let metadata: serde_json::Value = serde_json::from_slice(&output.stdout)?;
    let dir = metadata["target_directory"]
        .as_str()
        .context("cargo metadata has no target_directory")?;
    Ok(PathBuf::from(dir))
}
