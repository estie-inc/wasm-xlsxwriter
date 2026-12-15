use proc_macro2::TokenStream;
use quote::{format_ident, quote};

use crate::codegen::doc_attrs;
use crate::docs::{Docs, Page};
use crate::model::EnumDef;

/// Generate a Tsify enum that crosses the wasm boundary as a plain JS value
/// (`"Center"`, `{ RGB: 0xFF0000 }`) and converts into the upstream enum.
pub fn generate(e: &EnumDef, docs: &Docs) -> TokenStream {
    let name = format_ident!("{}", e.name);
    let enum_docs = doc_attrs(docs, &e.docs, Page::Enum(&e.name));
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
        let variant_docs = doc_attrs(docs, &v.docs, Page::Variant(&e.name, &v.name));
        if v.fields.is_empty() {
            quote! { #variant_docs #ident }
        } else {
            let types = v.fields.iter().map(|f| format_ident!("{}", f.rust_name()));
            quote! { #variant_docs #ident(#(#types),*) }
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
