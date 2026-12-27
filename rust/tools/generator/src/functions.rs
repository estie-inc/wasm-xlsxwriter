use std::collections::{BTreeMap, BTreeSet};

use heck::ToLowerCamelCase;
use proc_macro2::TokenStream;
use quote::{format_ident, quote};

use crate::codegen::doc_attrs;
use crate::config;
use crate::docs::{Docs, Page};
use crate::model::{MethodDef, Model};
use crate::structs::{Kind, Outcome};
use crate::types::{self, Return};

/// Outcomes of functions are keyed as `functions::name`.
pub const KEY: &str = "functions";

pub struct Generated {
    pub tokens: TokenStream,
    pub outcomes: Vec<(String, Outcome)>,
}

/// Generate the upstream functions that are not methods of a type, and the
/// TypeScript declarations of the type aliases.
pub fn generate(model: &Model, kinds: &BTreeMap<String, Kind>, docs: &Docs) -> Generated {
    let is_owned = |name: &str| kinds.get(name) == Some(&Kind::Owned) && config::is_wrapped(name);
    let is_child = |_: &str| false;
    let cx = types::Context {
        model,
        is_owned: &is_owned,
        is_child: &is_child,
    };

    let mut uses = BTreeSet::new();
    let mut functions = Vec::new();
    let mut outcomes = Vec::new();
    for function in &model.functions {
        match function_tokens(&cx, docs, function, &mut uses) {
            Ok(tokens) => {
                functions.push(tokens);
                outcomes.push((function.name.clone(), Outcome::Generated));
            }
            Err(reason) => outcomes.push((function.name.clone(), Outcome::Unsupported(reason))),
        }
    }

    let aliases: String = model
        .aliases
        .iter()
        .filter(|alias| is_owned(&alias.target))
        .map(|alias| {
            let alias_docs = docs.convert(&alias.docs, Page::Alias(&alias.name));
            let alias_docs = alias_docs
                .lines()
                .map(|line| format!(" * {line}").trim_end().to_string())
                .collect::<Vec<_>>()
                .join("\n");
            format!(
                "/**\n{alias_docs}\n */\nexport type {} = {};\n",
                alias.name, alias.target
            )
        })
        .collect();
    let uses: Vec<_> = uses.iter().map(|name| format_ident!("{}", name)).collect();
    let super_import = if uses.is_empty() {
        quote!()
    } else {
        quote!(use super::{#(#uses),*};)
    };

    let tokens = quote! {
        use rust_xlsxwriter as xlsx;
        use wasm_bindgen::prelude::*;
        use crate::wrapper::WasmResult;
        #super_import

        #[wasm_bindgen(typescript_custom_section)]
        const TS_ALIASES: &'static str = #aliases;

        #(#functions)*
    };
    Generated { tokens, outcomes }
}

fn function_tokens(
    cx: &types::Context,
    docs: &Docs,
    function: &MethodDef,
    uses: &mut BTreeSet<String>,
) -> Result<TokenStream, String> {
    let sig = types::signature(cx, KEY, function)?;
    let (wasm_params, args) = sig.params(uses);
    let try_ = if sig.fallible { quote!(?) } else { quote!() };
    let rust_name = format_ident!("{}", function.name);
    let call = quote!(xlsx::#rust_name(#(#args),*) #try_);
    let (ret_type, body) = match &sig.ret {
        Return::Unit => (quote!(()), quote! { #call; Ok(()) }),
        Return::Plain(ty) => (ty.clone(), quote!(Ok(#call))),
        Return::String => (quote!(String), quote!(Ok(#call))),
        _ => return Err("unsupported return type".to_string()),
    };

    let function_docs = doc_attrs(docs, &function.docs, Page::Function(&function.name));
    let js_name = function.name.to_lower_camel_case();
    Ok(quote! {
        #function_docs
        #[wasm_bindgen(js_name = #js_name)]
        pub fn #rust_name(#(#wasm_params),*) -> WasmResult<#ret_type> {
            #body
        }
    })
}
