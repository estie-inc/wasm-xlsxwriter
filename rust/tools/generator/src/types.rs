use proc_macro2::TokenStream;
use quote::{format_ident, quote};
use rustdoc_types::Type;

use crate::config::{conversion, Conversion, Pass};
use crate::model::{Bound, MethodDef, Model, Receiver};

/// How a parameter crosses the wasm boundary and becomes the upstream
/// argument.
pub enum Param {
    /// A number or bool passed through as is. Holds the Rust type.
    Plain(TokenStream),
    /// An `i64` read from a JS number, which holds integers exactly up to
    /// 2^53.
    I64,
    /// A JS string borrowed as `&str`; upstream takes `&str`,
    /// `impl Into<String>` or `impl AsRef<str>`.
    Str,
    /// A JS string that upstream takes as an owned `String`.
    String,
    /// A `Uint8Array` borrowed as `&[u8]`.
    Bytes,
    /// A generated Tsify enum converted with `From`.
    Enum(String),
    /// A wrapper object that upstream borrows.
    Wrapper(String),
    /// A wrapper object that upstream takes by value.
    WrapperClone(String),
    /// A JS array of numbers. Holds the upstream element type.
    NumberSlice(String),
    /// A JS array of strings.
    StrSlice,
    /// A JS array of Tsify enum values.
    EnumSlice(String),
    /// A JS array of wrapper objects, borrowed without consuming them.
    WrapperSlice(String),
    /// A value read by a function written by hand.
    Converted(&'static Conversion),
    /// A JS array of values, each read by a function written by hand.
    ConvertedSlice(&'static Conversion),
    /// A string or a wrapper of a type that upstream builds from `&str`, such
    /// as `Url` or `Formula`.
    StrOrWrapper(String),
    /// A `DataValidationRule` object whose values are read as described by
    /// the rule value.
    DataValidationRule(RuleValue),
    /// A single character given as a JS string.
    Char,
    /// A wrapper object or `undefined`, for an upstream `Option<&T>`.
    OptionalWrapper(String),
    /// A `RichString` or `[Format, string]` pairs, for upstream
    /// `&[(&Format, &str)]`.
    RichString,
    /// Any value that can be written to a cell, as upstream accepts for
    /// `IntoExcelData`.
    ExcelData,
    /// An array of cell values.
    ExcelDataSlice,
    /// An array of arrays of cell values.
    ExcelDataMatrix,
}

const DATA_VALIDATION_RULE: &str = "DataValidationRule";

/// Whether values of the upstream type are read by a function written by hand.
pub fn is_converted(name: &str) -> bool {
    name == DATA_VALIDATION_RULE || conversion(name).is_some()
}

/// The values of a `DataValidationRule`.
#[derive(Clone)]
pub enum RuleValue {
    /// A number. Holds the upstream type.
    Number(TokenStream),
    Formula,
    DateTime,
}

impl Param {
    pub fn wasm_type(&self) -> TokenStream {
        match self {
            Param::Plain(ty) => ty.clone(),
            Param::I64 => quote!(f64),
            Param::Str | Param::String | Param::Char => quote!(&str),
            Param::Bytes => quote!(&[u8]),
            Param::Enum(name) => {
                let ident = format_ident!("{}", name);
                quote!(tsify::Ts<#ident>)
            }
            Param::Wrapper(name) | Param::WrapperClone(name) => {
                let ident = format_ident!("{}", name);
                quote!(&#ident)
            }
            Param::NumberSlice(_) => quote!(Vec<f64>),
            Param::StrSlice => quote!(Vec<String>),
            Param::EnumSlice(name) => {
                let ident = format_ident!("{}", name);
                quote!(Vec<tsify::Ts<#ident>>)
            }
            Param::WrapperSlice(_) | Param::ConvertedSlice(_) => quote!(Vec<JsValue>),
            Param::Converted(_)
            | Param::StrOrWrapper(_)
            | Param::DataValidationRule(_)
            | Param::OptionalWrapper(_)
            | Param::RichString => quote!(JsValue),
            Param::ExcelData => quote!(&crate::wrapper::JsExcelData),
            Param::ExcelDataSlice => quote!(&crate::wrapper::JsExcelDataArray),
            Param::ExcelDataMatrix => quote!(&crate::wrapper::JsExcelDataMatrix),
        }
    }

    /// The TypeScript type when the Rust type does not describe it.
    pub fn ts_type(&self) -> Option<String> {
        match self {
            Param::NumberSlice(_) => Some("number[]".to_string()),
            Param::WrapperSlice(name) => Some(format!("{name}[]")),
            Param::Converted(conversion) => Some(conversion.ts_type.to_string()),
            Param::ConvertedSlice(conversion) => Some(format!("({})[]", conversion.ts_type)),
            Param::StrOrWrapper(name) => Some(format!("string | {name}")),
            Param::DataValidationRule(value) => Some(format!(
                "DataValidationRule<{}>",
                match value {
                    RuleValue::Number(_) => "number",
                    RuleValue::Formula => "string | Formula",
                    RuleValue::DateTime => "Date | ExcelDateTime",
                }
            )),
            Param::OptionalWrapper(name) => Some(format!("{name} | undefined")),
            Param::RichString => Some("RichString | [Format, string][]".to_string()),
            _ => None,
        }
    }

    pub fn argument(&self, name: &syn::Ident) -> TokenStream {
        match self {
            Param::Plain(_) | Param::Str | Param::Bytes => quote!(#name),
            Param::I64 => quote!(#name as i64),
            Param::String => quote!(#name.to_string()),
            Param::Enum(enum_name) => {
                let ident = format_ident!("{}", enum_name);
                quote!(xlsx::#ident::from(#name.to_rust()?))
            }
            Param::Wrapper(_) => quote!(&*#name.lock()?),
            Param::WrapperClone(_) => quote!(#name.lock()?.clone()),
            Param::NumberSlice(elem) => {
                let elem = format_ident!("{}", elem);
                quote!(&#name.iter().map(|v| *v as #elem).collect::<Vec<_>>())
            }
            Param::StrSlice => quote!(&#name),
            Param::EnumSlice(enum_name) => {
                let ident = format_ident!("{}", enum_name);
                quote! {
                    &#name
                        .iter()
                        .map(|value| Ok(xlsx::#ident::from(value.to_rust()?)))
                        .collect::<WasmResult<Vec<_>>>()?
                }
            }
            Param::Converted(conversion) => {
                let function = format_ident!("{}", conversion.function);
                let value = quote!(crate::wrapper::#function(&#name)?);
                match conversion.pass {
                    Pass::Owned => value,
                    Pass::Ref => quote!(&#value),
                    Pass::RefMut => quote!(&mut #value),
                }
            }
            Param::ConvertedSlice(conversion) => {
                let function = format_ident!("{}", conversion.function);
                quote! {
                    &#name.iter().map(crate::wrapper::#function).collect::<WasmResult<Vec<_>>>()?
                }
            }
            Param::StrOrWrapper(wrapper) => {
                let ident = format_ident!("{}", wrapper);
                quote!(crate::wrapper::owned_or_str::<#ident>(&#name, |text| xlsx::#ident::from(text))?)
            }
            Param::DataValidationRule(value) => {
                let item = match value {
                    RuleValue::Number(ty) => {
                        quote!(|item: &JsValue| crate::wrapper::number_of_js(item).map(|n| n as #ty))
                    }
                    RuleValue::Formula => {
                        quote!(|item: &JsValue| crate::wrapper::owned_or_str::<Formula>(
                            item,
                            |text| xlsx::Formula::from(text)
                        ))
                    }
                    RuleValue::DateTime => quote!(crate::wrapper::datetime_of_js),
                };
                quote!(crate::wrapper::data_validation_rule_of_js(&#name, #item)?)
            }
            Param::Char => quote!(crate::wrapper::char_of_js(#name)?),
            Param::OptionalWrapper(wrapper) => {
                let ident = format_ident!("{}", wrapper);
                quote!(crate::wrapper::optional_of_js::<#ident>(&#name)?.as_ref())
            }
            Param::RichString => quote! {
                &crate::wrapper::rich_string_of_js(&#name)?
                    .iter()
                    .map(|(format, text)| (format, text.as_str()))
                    .collect::<Vec<_>>()
            },
            Param::ExcelData => {
                quote!(TryInto::<crate::wrapper::ExcelData>::try_into(#name)?)
            }
            Param::ExcelDataSlice => {
                quote!(TryInto::<Vec<crate::wrapper::ExcelData>>::try_into(#name)?)
            }
            Param::ExcelDataMatrix => {
                quote!(TryInto::<Vec<Vec<crate::wrapper::ExcelData>>>::try_into(#name)?)
            }
            Param::WrapperSlice(wrapper) => {
                let ident = format_ident!("{}", wrapper);
                quote! {
                    &crate::wrapper::borrow_each::<#ident>(#name)?
                        .iter()
                        .map(|item| Ok(item.lock()?.clone()))
                        .collect::<WasmResult<Vec<_>>>()?
                }
            }
        }
    }

    /// The generated type this parameter refers to, if any.
    pub fn uses(&self) -> Option<&str> {
        match self {
            Param::Enum(name)
            | Param::Wrapper(name)
            | Param::WrapperClone(name)
            | Param::EnumSlice(name)
            | Param::WrapperSlice(name) => Some(name),
            Param::StrOrWrapper(name) | Param::OptionalWrapper(name) => Some(name),
            Param::DataValidationRule(RuleValue::Formula) => Some("Formula"),
            _ => None,
        }
    }
}

/// What a method returns to JavaScript.
pub enum Return {
    Unit,
    /// The receiver itself, for chaining.
    SelfHandle,
    /// A new wrapper of the receiver's type.
    NewSelf,
    /// A number or bool. Holds the Rust type.
    Plain(TokenStream),
    String,
    /// A child object that shares the receiver's state, such as
    /// `Chart::title()`.
    Child(String),
}

pub struct Signature {
    pub params: Vec<(String, Param)>,
    pub ret: Return,
    pub fallible: bool,
}

/// What the generator knows about other types while classifying a method.
pub struct Context<'a> {
    pub model: &'a Model,
    /// Wrappers that own their value and can be passed as arguments.
    pub is_owned: &'a dyn Fn(&str) -> bool,
    /// Proxy types whose parent is the type being generated.
    pub is_child: &'a dyn Fn(&str) -> bool,
}

pub fn signature(cx: &Context, type_name: &str, method: &MethodDef) -> Result<Signature, String> {
    let mut params = Vec::new();
    for (name, ty) in &method.params {
        params.push((name.clone(), param(cx, method, ty)?));
    }

    let (output, fallible) = match &method.output {
        Some(Type::ResolvedPath(path)) if path.path == "Result" => {
            (generic_args(path).into_iter().next(), true)
        }
        other => (other.clone(), false),
    };

    let is_self = |ty: &Type| match ty {
        Type::Generic(name) => name == "Self",
        Type::ResolvedPath(path) => path.path == type_name,
        _ => false,
    };

    let ret = match (&output, method.receiver) {
        (None, _) => Return::Unit,
        (Some(Type::Tuple(items)), _) if items.is_empty() => Return::Unit,
        (Some(ty), Receiver::Value) if is_self(ty) => Return::SelfHandle,
        (Some(ty), _) if is_self(ty) => Return::NewSelf,
        (Some(Type::BorrowedRef { type_, .. }), Receiver::RefMut) if is_self(type_) => {
            Return::SelfHandle
        }
        (
            Some(Type::BorrowedRef {
                is_mutable: true,
                type_,
                ..
            }),
            Receiver::RefMut,
        ) => match type_.as_ref() {
            Type::ResolvedPath(path) if method.params.is_empty() && (cx.is_child)(&path.path) => {
                Return::Child(path.path.clone())
            }
            _ => return Err("returns a mutable reference to another object".to_string()),
        },
        (Some(Type::Primitive(p)), Receiver::Ref | Receiver::RefMut) => Return::Plain(plain(p)?),
        (Some(Type::BorrowedRef { type_, .. }), Receiver::Ref | Receiver::RefMut) if matches!(type_.as_ref(), Type::Primitive(p) if p == "str") => {
            Return::String
        }
        (Some(Type::ResolvedPath(path)), Receiver::Ref | Receiver::RefMut)
            if path.path == "String" =>
        {
            Return::String
        }
        _ => return Err("unsupported return type".to_string()),
    };

    if method.receiver == Receiver::Value && !matches!(ret, Return::SelfHandle) {
        return Err("consumes self without returning it".to_string());
    }

    Ok(Signature {
        params,
        ret,
        fallible,
    })
}

pub fn param(cx: &Context, method: &MethodDef, ty: &Type) -> Result<Param, String> {
    match ty {
        Type::Primitive(p) if p == "i64" => Ok(Param::I64),
        Type::Primitive(p) if p == "char" => Ok(Param::Char),
        Type::Primitive(p) => Ok(Param::Plain(plain(p)?)),
        Type::ResolvedPath(path) => match last_segment(&path.path) {
            "RowNum" => Ok(Param::Plain(quote!(xlsx::RowNum))),
            "ColNum" => Ok(Param::Plain(quote!(xlsx::ColNum))),
            "String" => Ok(Param::String),
            "Option" => match generic_args(path).as_slice() {
                [Type::BorrowedRef {
                    is_mutable: false,
                    type_,
                    ..
                }] => match type_.as_ref() {
                    Type::ResolvedPath(inner) if (cx.is_owned)(&inner.path) => {
                        Ok(Param::OptionalWrapper(inner.path.clone()))
                    }
                    _ => Err("parameter type Option".to_string()),
                },
                _ => Err("parameter type Option".to_string()),
            },
            DATA_VALIDATION_RULE => match generic_args(path).first() {
                Some(Type::Primitive(p)) => {
                    Ok(Param::DataValidationRule(RuleValue::Number(plain(p)?)))
                }
                Some(Type::ResolvedPath(arg)) if arg.path == "Formula" => {
                    Ok(Param::DataValidationRule(RuleValue::Formula))
                }
                Some(Type::ImplTrait(bounds))
                    if bounds
                        .iter()
                        .filter_map(crate::model::bound)
                        .any(|b| b.trait_name == "IntoExcelDateTime") =>
                {
                    Ok(Param::DataValidationRule(RuleValue::DateTime))
                }
                _ => Err("parameter type DataValidationRule".to_string()),
            },
            name if cx.model.is_enum(name) => Ok(Param::Enum(name.to_string())),
            name if (cx.is_owned)(name) && cx.model.has_from_str(name) => {
                Ok(Param::StrOrWrapper(name.to_string()))
            }
            name if (cx.is_owned)(name) => Ok(Param::WrapperClone(name.to_string())),
            name => converted(name).ok_or_else(|| format!("parameter type {name}")),
        },
        Type::BorrowedRef {
            is_mutable: false,
            type_,
            ..
        } => match type_.as_ref() {
            Type::Primitive(p) if p == "str" => Ok(Param::Str),
            Type::ResolvedPath(path) if (cx.is_owned)(&path.path) => {
                Ok(Param::Wrapper(path.path.clone()))
            }
            Type::Slice(elem) => slice(cx, method, elem),
            Type::Generic(name) => method
                .bounds
                .get(name)
                .and_then(|bounds| bounds.iter().find_map(|b| converted(&b.trait_name)))
                .ok_or_else(|| "parameter is an unsupported reference".to_string()),
            _ => Err("parameter is an unsupported reference".to_string()),
        },
        Type::ImplTrait(bounds) => {
            let bounds: Vec<Bound> = bounds.iter().filter_map(crate::model::bound).collect();
            from_bounds(cx, method, "", &bounds)
        }
        Type::Generic(name) => match method.bounds.get(name) {
            Some(bounds) => from_bounds(cx, method, name, bounds),
            None => Err(format!("generic parameter {name} without bounds")),
        },
        _ => Err("unsupported parameter type".to_string()),
    }
}

fn slice(cx: &Context, method: &MethodDef, elem: &Type) -> Result<Param, String> {
    let resolved = match elem {
        Type::Primitive(p) if p == "u8" => return Ok(Param::Bytes),
        Type::Primitive(p) if matches!(p.as_str(), "u16" | "u32" | "usize" | "f64") => {
            return Ok(Param::NumberSlice(p.clone()))
        }
        Type::ResolvedPath(path) if path.path == "RowNum" => {
            return Ok(Param::NumberSlice("u32".to_string()))
        }
        Type::ResolvedPath(path) if path.path == "ColNum" => {
            return Ok(Param::NumberSlice("u16".to_string()))
        }
        Type::Tuple(items) if is_rich_string_part(items) => return Ok(Param::RichString),
        other => param(cx, method, other)?,
    };
    match resolved {
        Param::Str | Param::String => Ok(Param::StrSlice),
        Param::Enum(name) => Ok(Param::EnumSlice(name)),
        Param::Wrapper(name) | Param::WrapperClone(name) => Ok(Param::WrapperSlice(name)),
        Param::Converted(conversion) => Ok(Param::ConvertedSlice(conversion)),
        _ => Err("unsupported slice element".to_string()),
    }
}

fn is_rich_string_part(items: &[Type]) -> bool {
    let borrowed = |ty: &Type, f: &dyn Fn(&Type) -> bool| matches!(ty, Type::BorrowedRef { is_mutable: false, type_, .. } if f(type_));
    matches!(items, [format, text]
        if borrowed(format, &|t| matches!(t, Type::ResolvedPath(p) if p.path == "Format"))
            && borrowed(text, &|t| matches!(t, Type::Primitive(p) if p == "str")))
}

/// The items of an `IntoIterator` bound on the generic `key`, given as
/// `IntoIterator<Item = T>` or in a `key::Item: Trait` where clause.
fn iterator_item(
    cx: &Context,
    method: &MethodDef,
    key: &str,
    bound: &Bound,
) -> Result<Param, String> {
    if let Some(item) = &bound.item {
        return param(cx, method, item);
    }
    let item_key = format!("{key}::Item");
    match method.bounds.get(&item_key) {
        Some(bounds) => from_bounds(cx, method, &item_key, bounds),
        None => Err("IntoIterator without item bounds".to_string()),
    }
}

fn from_bounds(
    cx: &Context,
    method: &MethodDef,
    key: &str,
    bounds: &[Bound],
) -> Result<Param, String> {
    let bounds: Vec<&Bound> = bounds
        .iter()
        .filter(|b| !matches!(b.trait_name.as_str(), "Copy" | "Clone" | "Sized"))
        .collect();
    let [bound] = bounds.as_slice() else {
        return Err("parameter with several trait bounds".to_string());
    };
    let target = bound.args.first().and_then(|ty| match ty {
        Type::ResolvedPath(path) => Some(path.path.as_str()),
        Type::Primitive(p) => Some(p.as_str()),
        _ => None,
    });
    match (bound.trait_name.as_str(), target) {
        ("Into", Some("String")) | ("AsRef", Some("str")) => Ok(Param::Str),
        ("Into", Some("f64")) => Ok(Param::Plain(quote!(f64))),
        ("Into", Some(name)) => into_param(cx, name),
        ("IntoExcelData", _) => Ok(Param::ExcelData),
        ("IntoIterator", _) => match iterator_item(cx, method, key, bound)? {
            Param::ExcelData => Ok(Param::ExcelDataSlice),
            Param::ExcelDataSlice => Ok(Param::ExcelDataMatrix),
            _ => Err("iterator of unsupported items".to_string()),
        },
        (trait_name, _) => {
            converted(trait_name).ok_or_else(|| format!("parameter bound {trait_name}"))
        }
    }
}

fn into_param(cx: &Context, name: &str) -> Result<Param, String> {
    if let Some(param) = converted(name) {
        return Ok(param);
    }
    match name {
        name if cx.model.is_enum(name) => Ok(Param::Enum(name.to_string())),
        name if (cx.is_owned)(name) && cx.model.has_from_str(name) => {
            Ok(Param::StrOrWrapper(name.to_string()))
        }
        name if (cx.is_owned)(name) => Ok(Param::WrapperClone(name.to_string())),
        name => Err(format!("parameter bound Into<{name}>")),
    }
}

fn converted(upstream: &str) -> Option<Param> {
    conversion(upstream).map(Param::Converted)
}

/// The last segment of a Rust path such as `crate::worksheet::RowNum`.
pub fn last_segment(path: &str) -> &str {
    path.rsplit_once("::").map_or(path, |(_, last)| last)
}

pub fn plain(primitive: &str) -> Result<TokenStream, String> {
    match primitive {
        "bool" | "u8" | "u16" | "u32" | "i8" | "i16" | "i32" | "i64" | "f64" | "usize" => {
            let ident = format_ident!("{}", primitive);
            Ok(quote!(#ident))
        }
        other => Err(format!("primitive {other}")),
    }
}

pub fn generic_args(path: &rustdoc_types::Path) -> Vec<Type> {
    match path.args.as_deref() {
        Some(rustdoc_types::GenericArgs::AngleBracketed { args, .. }) => args
            .iter()
            .filter_map(|a| match a {
                rustdoc_types::GenericArg::Type(t) => Some(t.clone()),
                _ => None,
            })
            .collect(),
        _ => Vec::new(),
    }
}
