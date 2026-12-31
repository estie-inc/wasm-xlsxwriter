use proc_macro2::TokenStream;
use quote::{format_ident, quote};

use crate::codegen::doc_attrs;
use crate::docs::{Docs, Page};
use crate::model::{EnumDef, VariantDef};

/// Generate a Tsify enum that crosses the wasm boundary as a plain JS value
/// (`"Center"`, `{ RGB: 0xFF0000 }`) and converts into the upstream enum.
pub fn generate(e: &EnumDef, docs: &Docs) -> TokenStream {
    let name = format_ident!("{}", e.name);
    let enum_docs = doc_attrs(docs, &e.docs, Page::Enum(&e.name));
    let value_docs = value_docs(e, docs);
    let is_copy = e
        .variants
        .iter()
        .all(|v| v.fields.iter().all(|f| f.is_copy()));
    let derives = if is_copy {
        quote!(#[derive(Debug, Clone, Copy, Serialize, Deserialize, Tsify)])
    } else {
        quote!(#[derive(Debug, Clone, Serialize, Deserialize, Tsify)])
    };

    let variants = e.variants.iter().map(|v| {
        let ident = format_ident!("{}", v.name);
        if v.fields.is_empty() {
            quote! { #ident }
        } else {
            let types = v.fields.iter().map(|f| {
                let ty = format_ident!("{}", f.rust_name());
                let ts = f.ts_name();
                quote!(#[tsify(type = #ts)] #ty)
            });
            quote! { #ident(#(#types),*) }
        }
    });

    let arms = e.variants.iter().map(|v| {
        let ident = format_ident!("{}", v.name);
        if v.fields.is_empty() {
            quote! { #name::#ident => xlsx::#name::#ident }
        } else {
            let bindings: Vec<_> = (0..v.fields.len())
                .map(|i| format_ident!("v{}", i))
                .collect();
            quote! { #name::#ident(#(#bindings),*) => xlsx::#name::#ident(#(#bindings),*) }
        }
    });

    quote! {
        use rust_xlsxwriter as xlsx;
        use serde::{Deserialize, Serialize};
        use tsify::Tsify;

        #enum_docs
        #value_docs
        #derives
        pub enum #name {
            #(#variants,)*
        }

        impl From<#name> for xlsx::#name {
            fn from(value: #name) -> Self {
                match value {
                    #(#arms,)*
                }
            }
        }
    }
}

/// The values with their descriptions, which TypeScript can only show on the
/// union type. The images are left out to keep the list readable.
fn value_docs(e: &EnumDef, docs: &Docs) -> TokenStream {
    let mut lines = vec![String::new(), " # Values".to_string(), String::new()];
    for v in &e.variants {
        let text = docs.convert(&v.docs, Page::Variant(&e.name, &v.name));
        let text: Vec<&str> = text
            .split("\n\n")
            .filter(|paragraph| !paragraph.starts_with("<img"))
            .collect();
        let text = text.join("\n\n").replace('\n', "\n   ");
        let item = format!(" - `{}`: {text}", ts_value(v));
        lines.extend(item.lines().map(|line| line.trim_end().to_string()));
    }
    quote!(#(#[doc = #lines])*)
}

fn ts_value(v: &VariantDef) -> String {
    let types: Vec<&str> = v.fields.iter().map(|f| f.ts_name()).collect();
    match types.as_slice() {
        [] => format!("\"{}\"", v.name),
        [ty] => format!("{{ {}: {ty} }}", v.name),
        types => format!("{{ {}: [{}] }}", v.name, types.join(", ")),
    }
}
