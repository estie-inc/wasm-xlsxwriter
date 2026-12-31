use std::collections::{BTreeMap, BTreeSet};

use heck::ToLowerCamelCase;
use proc_macro2::TokenStream;
use quote::{format_ident, quote};
use rustdoc_types::Type;

use crate::codegen::doc_attrs;
use crate::config;
use crate::docs::{Docs, Page};
use crate::model::{MethodDef, Model, Receiver, StructDef};
use crate::types::{self, Return, Signature};

/// How a wrapper reaches the upstream value it wraps.
#[derive(Clone, PartialEq, Eq)]
pub enum Kind {
    /// The wrapper owns the value: `inner: Arc<Mutex<xlsx::T>>`.
    Owned,
    /// The value lives inside a parent and is reached through an accessor
    /// such as `Chart::title()`, so changes go straight to the parent.
    Proxy { parent: String },
    /// A worksheet inside a workbook, reached by its index.
    Worksheet,
}

/// The outcome for every upstream method, used for the coverage report.
pub enum Outcome {
    Generated,
    HandWritten(&'static str),
    Excluded(&'static str),
    Unsupported(String),
}

pub struct Generated {
    pub tokens: TokenStream,
    pub outcomes: Vec<(String, Outcome)>,
    /// Methods hidden from the upstream docs.
    pub hidden: Vec<TokenStream>,
    /// Generated types that the hidden methods refer to.
    pub hidden_uses: BTreeSet<String>,
}

pub fn kinds(model: &Model) -> BTreeMap<String, Kind> {
    let mut kinds: BTreeMap<String, Kind> = model
        .structs
        .iter()
        .map(|s| (s.name.clone(), Kind::Owned))
        .collect();
    for parent in &model.structs {
        for method in &parent.methods {
            let Some(child) = accessor_target(method) else {
                continue;
            };
            if child == "Worksheet" {
                kinds.insert(child.to_string(), Kind::Worksheet);
            } else if child != parent.name && !used_as_parameter(model, child) {
                kinds.insert(
                    child.to_string(),
                    Kind::Proxy {
                        parent: parent.name.clone(),
                    },
                );
            }
        }
    }
    kinds
}

/// `fn child(&mut self) -> &mut Child` with no other parameters.
fn accessor_target(method: &MethodDef) -> Option<&str> {
    if method.receiver != Receiver::RefMut || !method.params.is_empty() {
        return None;
    }
    match &method.output {
        Some(Type::BorrowedRef {
            is_mutable: true,
            type_,
            ..
        }) => match type_.as_ref() {
            Type::ResolvedPath(path) => Some(path.path.as_str()),
            _ => None,
        },
        _ => None,
    }
}

fn used_as_parameter(model: &Model, name: &str) -> bool {
    model.structs.iter().flat_map(|s| &s.methods).any(|m| {
        m.params.iter().any(|(_, ty)| mentions(ty, name))
            || m.bounds
                .values()
                .flatten()
                .any(|b| b.args.iter().any(|ty| mentions(ty, name)))
    })
}

fn mentions(ty: &Type, name: &str) -> bool {
    match ty {
        Type::ResolvedPath(path) => {
            path.path == name
                || matches!(path.args.as_deref(), Some(rustdoc_types::GenericArgs::AngleBracketed { args, .. })
                    if args.iter().any(|a| matches!(a, rustdoc_types::GenericArg::Type(t) if mentions(t, name))))
        }
        Type::BorrowedRef { type_, .. } | Type::Slice(type_) => mentions(type_, name),
        Type::ImplTrait(bounds) => bounds
            .iter()
            .filter_map(crate::model::bound)
            .any(|b| b.args.iter().any(|t| mentions(t, name))),
        _ => false,
    }
}

pub fn generate(
    model: &Model,
    kinds: &BTreeMap<String, Kind>,
    def: &StructDef,
    docs: &Docs,
) -> Generated {
    let kind = &kinds[&def.name];
    let name = format_ident!("{}", def.name);
    let mut uses: BTreeSet<String> = BTreeSet::new();
    let mut outcomes = Vec::new();
    let mut methods = Vec::new();

    let handle_name = format!("__handle_{}", def.name);
    if *kind == Kind::Owned {
        methods.push(quote! {
            #[doc(hidden)]
            #[wasm_bindgen(js_name = #handle_name, skip_typescript)]
            pub fn __handle(&self) -> #name {
                self.clone()
            }
        });
        for field in &def.fields {
            let ident = format_ident!("{}", field.name);
            let getter = format_ident!("field_{}", field.name);
            let setter = format_ident!("set_field_{}", field.name);
            let js_name = field.name.to_lower_camel_case();
            let ty = format_ident!("{}", field.ty.rust_name());
            let field_docs = doc_attrs(docs, &field.docs, Page::Field(&def.name, &field.name));
            methods.push(quote! {
                #field_docs
                #[wasm_bindgen(getter = #js_name)]
                pub fn #getter(&self) -> WasmResult<#ty> {
                    Ok(self.lock()?.#ident)
                }
                #[wasm_bindgen(setter = #js_name)]
                pub fn #setter(&self, value: #ty) -> WasmResult<()> {
                    self.lock()?.#ident = value;
                    Ok(())
                }
            });
        }
        if def.is_clone {
            methods.push(quote! {
                /// Create a copy that does not share state with this object.
                #[wasm_bindgen(js_name = "clone")]
                pub fn deep_clone(&self) -> WasmResult<#name> {
                    Ok(#name::from_inner(self.lock()?.clone()))
                }
            });
        }
    }

    let is_owned = |name: &str| kinds.get(name) == Some(&Kind::Owned) && config::is_wrapped(name);
    let is_child = |child: &str| matches!(kinds.get(child), Some(Kind::Proxy { parent }) if *parent == def.name);
    let cx = types::Context {
        model,
        is_owned: &is_owned,
        is_child: &is_child,
    };
    let mut hidden = Vec::new();
    let mut hidden_uses = BTreeSet::new();
    for method in &def.methods {
        if method.hidden {
            if !method.deprecated {
                hidden.extend(types::signature(&cx, &def.name, method).and_then(|sig| {
                    method_tokens(docs, def, kind, method, &sig, &mut hidden_uses)
                }));
            }
            continue;
        }
        if let Some(reason) = config::hand_written(&def.name, &method.name) {
            outcomes.push((method.name.clone(), Outcome::HandWritten(reason)));
            continue;
        }
        if let Some(reason) = config::excluded(&def.name, &method.name) {
            outcomes.push((method.name.clone(), Outcome::Excluded(reason)));
            continue;
        }
        if method.deprecated {
            outcomes.push((
                method.name.clone(),
                Outcome::Excluded("deprecated upstream"),
            ));
            continue;
        }
        match types::signature(&cx, &def.name, method)
            .and_then(|sig| method_tokens(docs, def, kind, method, &sig, &mut uses))
        {
            Ok(tokens) => {
                methods.push(tokens);
                outcomes.push((method.name.clone(), Outcome::Generated));
            }
            Err(reason) => outcomes.push((method.name.clone(), Outcome::Unsupported(reason))),
        }
    }

    let struct_docs = doc_attrs(docs, &def.docs, Page::Struct(&def.name));
    let upstream = quote!(xlsx::#name);
    let (fields, helpers, sync_imports) = match kind {
        Kind::Owned => (
            quote! { pub(crate) inner: Arc<Mutex<#upstream>>, },
            quote! {
                impl #name {
                    pub(crate) fn from_inner(inner: #upstream) -> #name {
                        #name { inner: Arc::new(Mutex::new(inner)) }
                    }

                    pub(crate) fn lock(&self) -> WasmResult<MutexGuard<'_, #upstream>> {
                        lock(&self.inner)
                    }
                }

                impl crate::wrapper::Handle for #name {
                    type Inner = #upstream;
                    const HANDLE: &'static str = #handle_name;

                    fn lock_inner(&self) -> WasmResult<MutexGuard<'_, #upstream>> {
                        self.lock()
                    }
                }
            },
            quote!(
                use std::sync::{Arc, Mutex, MutexGuard};
            ),
        ),
        Kind::Proxy { parent } => {
            let parent = format_ident!("{}", parent);
            (
                quote! {
                    pub(crate) parent: Arc<Mutex<xlsx::#parent>>,
                    pub(crate) get: fn(&mut xlsx::#parent) -> &mut #upstream,
                },
                quote!(),
                quote!(
                    use std::sync::{Arc, Mutex};
                ),
            )
        }
        Kind::Worksheet => (
            quote! {
                pub(crate) workbook: Arc<Mutex<xlsx::Workbook>>,
                pub(crate) index: usize,
            },
            quote!(),
            quote!(
                use std::sync::{Arc, Mutex};
            ),
        ),
    };
    let super_uses = uses
        .iter()
        .filter(|u| **u != def.name)
        .map(|u| format_ident!("{}", u))
        .collect::<Vec<_>>();
    let super_import = if super_uses.is_empty() {
        quote!()
    } else {
        quote!(use super::{#(#super_uses),*};)
    };

    let tokens = quote! {
        #sync_imports
        use rust_xlsxwriter as xlsx;
        use wasm_bindgen::prelude::*;
        use crate::wrapper::{lock, WasmResult};
        #super_import

        #struct_docs
        #[wasm_bindgen]
        #[derive(Clone)]
        pub struct #name {
            #fields
        }

        #helpers

        #[wasm_bindgen]
        impl #name {
            #(#methods)*
        }
    };
    Generated {
        tokens,
        outcomes,
        hidden,
        hidden_uses,
    }
}

fn method_tokens(
    docs: &Docs,
    def: &StructDef,
    kind: &Kind,
    method: &MethodDef,
    sig: &Signature,
    uses: &mut BTreeSet<String>,
) -> Result<TokenStream, String> {
    let type_name = format_ident!("{}", def.name);
    let rust_name = format_ident!("{}", method.name);
    let method_docs = if method.hidden {
        quote!()
    } else {
        doc_attrs(docs, &method.docs, Page::Method(&def.name, &method.name))
    };
    let (wasm_params, args) = sig.params(uses);
    let try_ = if sig.fallible { quote!(?) } else { quote!() };
    let call = quote!(#rust_name(#(#args),*));

    let access = |mutable: bool| -> TokenStream {
        let binding = if mutable {
            quote!(let mut inner)
        } else {
            quote!(let inner)
        };
        match kind {
            Kind::Owned => quote!(#binding = self.lock()?;),
            Kind::Proxy { .. } => quote! {
                let mut parent = lock(&self.parent)?;
                let inner = (self.get)(&mut parent);
            },
            Kind::Worksheet => quote! {
                let mut workbook = lock(&self.workbook)?;
                let inner = workbook.worksheet_from_index(self.index)?;
            },
        }
    };

    let (ret_type, body) = match (&sig.ret, method.receiver) {
        (Return::NewSelf, Receiver::None) if *kind == Kind::Owned => (
            quote!(#type_name),
            quote!(Ok(#type_name::from_inner(xlsx::#type_name::#call #try_))),
        ),
        (Return::NewSelf, Receiver::Ref | Receiver::RefMut) if *kind == Kind::Owned => {
            let access = access(method.receiver == Receiver::RefMut);
            (
                quote!(#type_name),
                quote! { #access Ok(#type_name::from_inner(inner.#call #try_)) },
            )
        }
        (Return::NewSelf, Receiver::Value) if *kind == Kind::Owned => {
            let access = access(false);
            (
                quote!(#type_name),
                quote! { #access Ok(#type_name::from_inner(inner.clone().#call #try_)) },
            )
        }
        (Return::SelfHandle, Receiver::Value) if *kind == Kind::Owned => (
            quote!(#type_name),
            quote! {
                let mut inner = self.lock()?;
                *inner = inner.clone().#call #try_;
                Ok(self.clone())
            },
        ),
        (Return::SelfHandle, Receiver::Ref | Receiver::RefMut) => {
            let access = access(method.receiver == Receiver::RefMut);
            (
                quote!(#type_name),
                quote! { #access inner.#call #try_; Ok(self.clone()) },
            )
        }
        (Return::Unit, Receiver::Ref | Receiver::RefMut) => {
            let access = access(method.receiver == Receiver::RefMut);
            (quote!(()), quote! { #access inner.#call #try_; Ok(()) })
        }
        (Return::Plain(ty), Receiver::Ref | Receiver::RefMut) => {
            let access = access(method.receiver == Receiver::RefMut);
            (ty.clone(), quote! { #access Ok(inner.#call #try_) })
        }
        (Return::String, Receiver::Ref | Receiver::RefMut) => {
            let access = access(method.receiver == Receiver::RefMut);
            (
                quote!(String),
                quote! { #access Ok(inner.#call #try_.to_string()) },
            )
        }
        (Return::Child(child), Receiver::RefMut) if *kind == Kind::Owned => {
            uses.insert(child.clone());
            let child = format_ident!("{}", child);
            (
                quote!(#child),
                quote!(Ok(#child { parent: Arc::clone(&self.inner), get: xlsx::#type_name::#rust_name })),
            )
        }
        _ => return Err("unsupported receiver and return combination".to_string()),
    };

    let attr = if method.receiver == Receiver::None
        && (method.name == "new" || config::is_constructor(&def.name, &method.name))
    {
        quote!(#[wasm_bindgen(constructor)])
    } else {
        let js_name = method.name.to_lower_camel_case();
        let skip_typescript = method.hidden.then(|| quote!(, skip_typescript));
        quote!(#[wasm_bindgen(js_name = #js_name #skip_typescript)])
    };
    let self_param = if method.receiver == Receiver::None {
        quote!()
    } else {
        quote!(&self,)
    };

    Ok(quote! {
        #method_docs
        #attr
        pub fn #rust_name(#self_param #(#wasm_params),*) -> WasmResult<#ret_type> {
            #body
        }
    })
}
