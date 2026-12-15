use std::collections::BTreeMap;
use std::fs;
use std::path::Path;

use anyhow::{bail, Context, Result};
use quote::ToTokens;
use regex::Regex;
use syn::{Attribute, Expr, ExprLit, ImplItem, Item, Lit, Meta, Type, Visibility};

use crate::Api;

/// Read the Rust files of a directory.
pub fn read_sources(dir: &Path) -> Result<Vec<String>> {
    let mut sources = Vec::new();
    for entry in fs::read_dir(dir)? {
        let path = entry?.path();
        if path.extension().is_some_and(|ext| ext == "rs") {
            sources.push(fs::read_to_string(path)?);
        }
    }
    Ok(sources)
}

/// Read the names that `#[wasm_bindgen]` exports from the sources, and why
/// upstream methods are missing from the text of `docs/coverage.md`.
pub fn read_api(sources: &[String], coverage: &str) -> Result<Api> {
    let mut api = Api::default();
    for source in sources {
        for item in syn::parse_file(source)?.items {
            read_item(&item, &mut api)?;
        }
    }
    let row = Regex::new(r"(?m)^\| `(\w+)\.(\w+)` \| (.+) \|$")?;
    for found in row.captures_iter(coverage) {
        api.missing
            .entry(found[2].to_string())
            .or_insert_with(|| found[3].to_string());
        api.missing
            .entry(format!("{}.{}", &found[1], &found[2]))
            .or_insert_with(|| found[3].to_string());
    }
    Ok(api)
}

fn read_item(item: &Item, api: &mut Api) -> Result<()> {
    match item {
        Item::Struct(def) => {
            if let Some(args) = bindgen(&def.attrs)? {
                let name = js_name(&args, &def.ident);
                api.classes.insert(name.clone());
                api.types.insert(name);
            }
        }
        Item::Enum(def) if derives_tsify(&def.attrs)? => {
            api.enums.insert(def.ident.to_string());
            api.types.insert(def.ident.to_string());
        }
        Item::Impl(block) if bindgen(&block.attrs)?.is_some() => {
            let Type::Path(self_ty) = &*block.self_ty else {
                bail!("#[wasm_bindgen] impl of a type without a name");
            };
            let class = self_ty
                .path
                .segments
                .last()
                .context("#[wasm_bindgen] impl of an empty path")?
                .ident
                .to_string();
            for item in &block.items {
                let ImplItem::Fn(method) = item else {
                    continue;
                };
                if !matches!(method.vis, Visibility::Public(_)) {
                    continue;
                }
                let args = bindgen(&method.attrs)?.unwrap_or_default();
                if args.contains_key("skip_typescript") || args.contains_key("setter") {
                    continue;
                }
                let name = js_name(&args, &method.sig.ident);
                if args.contains_key("constructor") {
                    api.constructors.insert(class.clone());
                } else if let Some(getter) = args.get("getter") {
                    api.properties.insert(getter.clone().unwrap_or(name));
                } else if method.sig.receiver().is_some() {
                    api.members.insert(format!("{class}#{name}"));
                    api.methods.insert(name);
                } else {
                    api.statics.insert(format!("{class}.{name}"));
                }
            }
        }
        Item::Fn(function) => {
            if let Some(args) = bindgen(&function.attrs)? {
                if !args.contains_key("start") {
                    api.functions.insert(js_name(&args, &function.sig.ident));
                }
            }
        }
        Item::Const(constant) => {
            let custom = bindgen(&constant.attrs)?
                .is_some_and(|args| args.contains_key("typescript_custom_section"));
            if let (
                true,
                Expr::Lit(ExprLit {
                    lit: Lit::Str(text),
                    ..
                }),
            ) = (custom, &*constant.expr)
            {
                read_declarations(&text.value(), api)?;
            }
        }
        _ => {}
    }
    Ok(())
}

/// Read the names of hand-written TypeScript declarations.
fn read_declarations(text: &str, api: &mut Api) -> Result<()> {
    let enum_ = Regex::new(r#"(?m)^export type (\w+)(?:<\w+>)? =\s+\|?\s*(?:"|\{)"#)?;
    api.enums
        .extend(enum_.captures_iter(text).map(|c| c[1].to_string()));
    let type_ = Regex::new(r"(?m)^export (?:type|interface) (\w+)")?;
    api.types
        .extend(type_.captures_iter(text).map(|c| c[1].to_string()));
    let alias = Regex::new(r"(?m)^export type (\w+) = (\w+);$")?;
    api.aliases.extend(
        alias
            .captures_iter(text)
            .map(|c| (c[1].to_string(), c[2].to_string())),
    );
    Ok(())
}

type Args = BTreeMap<String, Option<String>>;

/// The arguments of the `#[wasm_bindgen]` attributes, with the value of each
/// one given as a string literal.
fn bindgen(attrs: &[Attribute]) -> syn::Result<Option<Args>> {
    let mut found: Option<Args> = None;
    for attr in attrs.iter().filter(|a| a.path().is_ident("wasm_bindgen")) {
        let args = found.get_or_insert_with(Args::new);
        if let Meta::List(_) = attr.meta {
            attr.parse_nested_meta(|meta| {
                let value = if meta.input.peek(syn::Token![=]) {
                    match meta.value()?.parse::<Expr>()? {
                        Expr::Lit(ExprLit {
                            lit: Lit::Str(text),
                            ..
                        }) => Some(text.value()),
                        _ => None,
                    }
                } else {
                    None
                };
                args.insert(meta.path.to_token_stream().to_string(), value);
                Ok(())
            })?;
        }
    }
    Ok(found)
}

fn js_name(args: &Args, ident: &syn::Ident) -> String {
    match args.get("js_name") {
        Some(Some(name)) => name.clone(),
        _ => ident.to_string(),
    }
}

fn derives_tsify(attrs: &[Attribute]) -> syn::Result<bool> {
    let mut tsify = false;
    for attr in attrs.iter().filter(|a| a.path().is_ident("derive")) {
        attr.parse_nested_meta(|meta| {
            tsify |= meta.path.is_ident("Tsify");
            Ok(())
        })?;
    }
    Ok(tsify)
}
