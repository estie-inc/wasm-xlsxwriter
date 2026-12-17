use std::collections::BTreeMap;
use std::fs;
use std::path::Path;

use anyhow::{bail, Context, Result};
use heck::ToLowerCamelCase;
use quote::ToTokens;
use rust2js::Api;
use syn::{Attribute, Expr, ExprLit, ImplItem, Item, Lit, Meta, Type, Visibility};

use crate::functions;
use crate::structs::Outcome;

/// The names that `#[wasm_bindgen]` exports from the generated files and the
/// hand-written wrappers, and why upstream methods are missing.
pub fn api(
    generated: &BTreeMap<String, String>,
    wrapper_dir: &Path,
    outcomes: &BTreeMap<(String, String), Outcome>,
) -> Result<Api> {
    let mut sources: Vec<String> = generated.values().cloned().collect();
    for entry in fs::read_dir(wrapper_dir)? {
        let path = entry?.path();
        if path.extension().is_some_and(|ext| ext == "rs") {
            sources.push(fs::read_to_string(path)?);
        }
    }
    let mut api = Api::default();
    for source in &sources {
        for item in syn::parse_file(source)?.items {
            read_item(&item, &mut api)?;
        }
    }

    let reasons: [fn(&Outcome) -> Option<String>; 3] = [
        |o| match o {
            Outcome::Unsupported(reason) => Some(reason.clone()),
            _ => None,
        },
        |o| match o {
            Outcome::HandWritten(reason) => Some((*reason).to_string()),
            _ => None,
        },
        |o| match o {
            Outcome::Excluded(reason) => Some((*reason).to_string()),
            _ => None,
        },
    ];
    for reason_of in reasons {
        for ((type_name, name), outcome) in outcomes {
            let Some(reason) = reason_of(outcome) else {
                continue;
            };
            if type_name == functions::KEY {
                continue;
            }
            let method = name.to_lower_camel_case();
            api.missing
                .entry(method.clone())
                .or_insert_with(|| reason.clone());
            api.missing
                .entry(format!("{type_name}.{method}"))
                .or_insert(reason);
        }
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
                rust2js::read_declarations(&text.value(), api)?;
            }
        }
        _ => {}
    }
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
