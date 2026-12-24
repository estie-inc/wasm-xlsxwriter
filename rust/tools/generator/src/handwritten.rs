//! Reads `rust/tools/generator/docs`, the text written by hand where the
//! upstream documentation does not hold for JavaScript.

use std::cell::RefCell;
use std::cmp::Reverse;
use std::collections::{BTreeMap, BTreeSet};
use std::fs;
use std::path::Path;

use anyhow::{bail, Context, Result};
use regex::{NoExpand, Regex};

pub struct Section {
    /// The heading line, or an empty string before the first heading.
    pub heading: String,
    /// The text of the section with its heading.
    pub text: String,
}

/// Split Markdown at its headings.
pub fn sections(markdown: &str) -> Vec<Section> {
    let mut sections = vec![Section {
        heading: String::new(),
        text: String::new(),
    }];
    let mut in_code = false;
    for line in markdown.lines() {
        if line.trim_start().starts_with("```") {
            in_code = !in_code;
        }
        let level = line.chars().take_while(|c| *c == '#').count();
        if !in_code && level > 0 && line[level..].starts_with(' ') {
            sections.push(Section {
                heading: line.to_string(),
                text: String::new(),
            });
        }
        if let Some(section) = sections.last_mut() {
            section.text.push_str(line);
            section.text.push('\n');
        }
    }
    sections
}

struct Wording {
    upstream: String,
    pattern: Regex,
    javascript: String,
}

#[derive(Default)]
pub struct Handwritten {
    /// The text of a section by item and heading. An empty text drops the
    /// upstream section.
    sections: BTreeMap<(String, String), String>,
    wordings: Vec<Wording>,
    used: RefCell<BTreeSet<String>>,
}

impl Handwritten {
    pub fn load(dir: &Path) -> Result<Handwritten> {
        let mut handwritten = Handwritten::default();
        for entry in fs::read_dir(dir)? {
            let path = entry?.path();
            let contents = fs::read_to_string(&path)?;
            let name = path
                .file_stem()
                .context("file name")?
                .to_string_lossy()
                .into_owned();
            if path.extension().is_some_and(|ext| ext == "md") {
                handwritten.add_sections(&name, &contents);
            } else {
                handwritten.add_wordings(&contents)?;
            }
        }
        Ok(handwritten)
    }

    fn add_sections(&mut self, item: &str, markdown: &str) {
        for section in sections(markdown) {
            let text = section.text.trim();
            if section.heading.is_empty() && text.is_empty() {
                continue;
            }
            let text = if text == section.heading { "" } else { text };
            self.sections
                .insert((item.to_string(), section.heading), text.to_string());
        }
    }

    /// Longer wordings come first, so that one can extend another.
    fn add_wordings(&mut self, contents: &str) -> Result<()> {
        for (upstream, javascript) in toml::from_str::<BTreeMap<String, String>>(contents)? {
            let words: Vec<String> = upstream.split_whitespace().map(regex::escape).collect();
            self.wordings.push(Wording {
                pattern: Regex::new(&words.join(r"\s+"))?,
                upstream,
                javascript,
            });
        }
        self.wordings.sort_by_key(|w| Reverse(w.upstream.len()));
        Ok(())
    }

    pub fn section(&self, item: &str, heading: &str) -> Option<String> {
        let text = self
            .sections
            .get(&(item.to_string(), heading.to_string()))?;
        self.used.borrow_mut().insert(section_name(item, heading));
        Some(text.clone())
    }

    /// Replace the wordings in upstream text, wherever its lines break.
    pub fn reword(&self, docs: &str) -> String {
        let mut text = docs.to_string();
        for wording in &self.wordings {
            if wording.pattern.is_match(&text) {
                self.used.borrow_mut().insert(wording.upstream.clone());
                text = wording
                    .pattern
                    .replace_all(&text, NoExpand(&wording.javascript))
                    .into_owned();
            }
        }
        text
    }

    /// Fail when upstream no longer has the text that is replaced.
    pub fn check_used(&self) -> Result<()> {
        let used = self.used.borrow();
        let sections = self
            .sections
            .keys()
            .map(|(item, heading)| section_name(item, heading));
        let wordings = self.wordings.iter().map(|w| w.upstream.clone());
        let unused: Vec<String> = sections
            .chain(wordings)
            .filter(|name| !used.contains(name))
            .collect();
        if !unused.is_empty() {
            bail!(
                "rust/tools/generator/docs replaces text that upstream does not have:\n{}",
                unused.join("\n")
            );
        }
        Ok(())
    }
}

fn section_name(item: &str, heading: &str) -> String {
    format!("{item}.md {heading}")
}

#[cfg(test)]
mod tests {
    use anyhow::Result;

    use super::Handwritten;

    #[test]
    fn replaces_wordings_across_lines() -> Result<()> {
        let mut handwritten = Handwritten::default();
        handwritten.add_wordings("\"a Rust\" = \"a\"\n\"a Rust string\" = \"text ($1)\"")?;
        assert_eq!(
            handwritten.reword("Takes a Rust\n  string and a Rust number."),
            "Takes text ($1) and a number."
        );
        handwritten.check_used()
    }

    #[test]
    fn reports_text_that_upstream_does_not_have() -> Result<()> {
        let mut handwritten = Handwritten::default();
        handwritten.add_sections("Worksheet.write", "Intro.\n\n# Errors\n");
        handwritten.add_wordings("\"a Rust string\" = \"a string\"")?;
        assert_eq!(
            handwritten.section("Worksheet.write", "").as_deref(),
            Some("Intro.")
        );
        let error = handwritten
            .check_used()
            .map_or_else(|e| e.to_string(), |()| String::new());
        assert!(error.contains("Worksheet.write.md # Errors\na Rust string"));
        Ok(())
    }
}
