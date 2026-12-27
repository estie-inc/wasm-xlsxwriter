//! wasm-bindgen moves an exported struct passed by value, leaving the
//! JavaScript object unusable, and fails a `&mut` borrow while the same object
//! is borrowed by the call, so exported functions take such structs as `&T`.

use std::collections::HashSet;
use std::fs;
use std::path::{Path, PathBuf};

use syn::{
    Attribute, FnArg, GenericArgument, ImplItem, Item, PathArguments, ReceiverKind, Signature, Type,
};

const SOURCES: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../../src");

fn rust_files(dir: &Path, files: &mut Vec<PathBuf>) {
    for entry in fs::read_dir(dir).expect("read source directory") {
        let path = entry.expect("read directory entry").path();
        if path.is_dir() {
            rust_files(&path, files);
        } else if path.extension().is_some_and(|ext| ext == "rs") {
            files.push(path);
        }
    }
}

fn exported(attrs: &[Attribute]) -> bool {
    attrs
        .iter()
        .any(|attr| attr.path().is_ident("wasm_bindgen"))
}

fn takes_object(ty: &Type, structs: &HashSet<String>) -> bool {
    match ty {
        Type::Reference(reference) => reference.mutability.is_some(),
        Type::Slice(slice) => takes_object(&slice.elem, structs),
        Type::Path(path) => path.path.segments.last().is_some_and(|segment| {
            structs.contains(&segment.ident.to_string())
                || match &segment.arguments {
                    PathArguments::AngleBracketed(args) => args.args.iter().any(
                        |arg| matches!(arg, GenericArgument::Type(ty) if takes_object(ty, structs)),
                    ),
                    _ => false,
                }
        }),
        _ => false,
    }
}

fn violations(owner: &str, sig: &Signature, structs: &HashSet<String>, found: &mut Vec<String>) {
    for input in &sig.inputs {
        let bad = match input {
            FnArg::Receiver(receiver) => {
                !matches!(receiver.kind, ReceiverKind::Reference(_, _, None))
            }
            FnArg::Typed(arg) => takes_object(&arg.ty, structs),
        };
        if bad {
            let input = quote::quote!(#input).to_string();
            found.push(format!("{owner}::{}({input})", sig.ident));
        }
    }
}

#[test]
fn exported_functions_borrow_objects_shared() {
    let mut files = Vec::new();
    rust_files(Path::new(SOURCES), &mut files);
    let parsed: Vec<syn::File> = files
        .iter()
        .map(|path| {
            let source = fs::read_to_string(path).expect("read source file");
            syn::parse_file(&source).expect("parse source file")
        })
        .collect();

    let structs: HashSet<String> = parsed
        .iter()
        .flat_map(|file| &file.items)
        .filter_map(|item| match item {
            Item::Struct(item) if exported(&item.attrs) => Some(item.ident.to_string()),
            _ => None,
        })
        .collect();
    assert!(
        structs.contains("Workbook"),
        "no exported structs found in {SOURCES}"
    );

    let mut found = Vec::new();
    for item in parsed.iter().flat_map(|file| &file.items) {
        match item {
            Item::Impl(item) if exported(&item.attrs) => {
                let self_ty = &item.self_ty;
                let owner = quote::quote!(#self_ty).to_string();
                for member in &item.items {
                    if let ImplItem::Fn(method) = member {
                        violations(&owner, &method.sig, &structs, &mut found);
                    }
                }
            }
            Item::Fn(item) if exported(&item.attrs) => {
                violations("", &item.sig, &structs, &mut found);
            }
            _ => {}
        }
    }
    assert!(
        found.is_empty(),
        "exported functions that move or mutably borrow an object:\n{}",
        found.join("\n")
    );
}
