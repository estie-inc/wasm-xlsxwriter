use std::collections::{BTreeMap, HashMap, HashSet};

use rustdoc_types::{
    AssocItemConstraintKind, Attribute, Crate, GenericArg, GenericArgs, GenericBound,
    GenericParamDefKind, Id, Item, ItemEnum, Term, Type, Visibility, WherePredicate,
};

/// A public enum of `rust_xlsxwriter` and whether it can be generated.
pub struct EnumDef {
    pub name: String,
    pub docs: String,
    pub variants: Vec<VariantDef>,
    pub unsupported: Option<String>,
}

pub struct VariantDef {
    pub name: String,
    pub docs: String,
    pub fields: Vec<FieldType>,
}

/// Variant payload types that serialize to plain JS values.
#[derive(Clone, Copy, PartialEq, Eq)]
pub enum FieldType {
    Bool,
    U8,
    U16,
    U32,
    F64,
    String,
}

impl FieldType {
    pub fn rust_name(self) -> &'static str {
        match self {
            FieldType::Bool => "bool",
            FieldType::U8 => "u8",
            FieldType::U16 => "u16",
            FieldType::U32 => "u32",
            FieldType::F64 => "f64",
            FieldType::String => "String",
        }
    }

    pub fn ts_name(self) -> &'static str {
        match self {
            FieldType::Bool => "boolean",
            FieldType::U8 | FieldType::U16 | FieldType::U32 => "Integer",
            FieldType::F64 => "number",
            FieldType::String => "string",
        }
    }

    pub fn is_copy(self) -> bool {
        self != FieldType::String
    }

    fn from_type(ty: &Type) -> Option<FieldType> {
        match ty {
            Type::Primitive(p) => match p.as_str() {
                "bool" => Some(FieldType::Bool),
                "u8" => Some(FieldType::U8),
                "u16" => Some(FieldType::U16),
                "u32" => Some(FieldType::U32),
                "f64" => Some(FieldType::F64),
                _ => None,
            },
            Type::ResolvedPath(path) if path.path == "String" && path.args.is_none() => {
                Some(FieldType::String)
            }
            _ => None,
        }
    }
}

/// A public struct of `rust_xlsxwriter` with its inherent public methods.
pub struct StructDef {
    pub name: String,
    pub docs: String,
    pub is_clone: bool,
    /// Upstream implements `From<&str>` for the struct.
    pub from_str: bool,
    pub methods: Vec<MethodDef>,
    pub fields: Vec<FieldDef>,
}

pub struct MethodDef {
    pub name: String,
    /// Hidden from the upstream docs with `#[doc(hidden)]`.
    pub hidden: bool,
    pub docs: String,
    pub receiver: Receiver,
    pub params: Vec<(String, Type)>,
    pub output: Option<Type>,
    pub bounds: HashMap<String, Vec<Bound>>,
    pub deprecated: bool,
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Receiver {
    None,
    Value,
    Ref,
    RefMut,
}

/// A trait bound such as `Into<String>`, reduced to the trait name, its type
/// arguments and the `Item = T` of `IntoIterator<Item = T>`.
pub struct Bound {
    pub trait_name: String,
    pub args: Vec<Type>,
    pub item: Option<Type>,
}

/// A public field of a struct with a plain JS value.
pub struct FieldDef {
    pub name: String,
    pub docs: String,
    pub ty: FieldType,
}

/// A public type alias of another type, such as `ChartBorder = ChartLine`.
pub struct AliasDef {
    pub name: String,
    pub target: String,
    pub docs: String,
}

pub struct Model {
    pub enums: Vec<EnumDef>,
    pub structs: Vec<StructDef>,
    /// Public functions outside any type.
    pub functions: Vec<MethodDef>,
    pub aliases: Vec<AliasDef>,
    /// The module of each item that is in a public module. The other items are
    /// exported from the crate root.
    pub modules: BTreeMap<String, String>,
}

impl Model {
    pub fn new(krate: &Crate) -> Model {
        let mut enums = Vec::new();
        let mut structs = Vec::new();
        let mut functions = Vec::new();
        let mut aliases = Vec::new();
        for item in public_items(krate) {
            match &item.inner {
                ItemEnum::Enum(e) => enums.push(enum_def(krate, item, e)),
                ItemEnum::Struct(s) => structs.push(struct_def(krate, item, s)),
                ItemEnum::Function(f) => functions.push(method_def(item, f)),
                ItemEnum::TypeAlias(alias) => {
                    if let Type::ResolvedPath(path) = &alias.type_ {
                        aliases.push(AliasDef {
                            name: item.name.clone().unwrap_or_default(),
                            target: path.path.clone(),
                            docs: item.docs.clone().unwrap_or_default(),
                        });
                    }
                }
                _ => {}
            }
        }
        enums.sort_by(|a, b| a.name.cmp(&b.name));
        structs.sort_by(|a, b| a.name.cmp(&b.name));
        functions.sort_by(|a, b| a.name.cmp(&b.name));
        aliases.sort_by(|a, b| a.name.cmp(&b.name));
        Model {
            enums,
            structs,
            functions,
            aliases,
            modules: public_modules(krate),
        }
    }

    pub fn has_from_str(&self, name: &str) -> bool {
        self.structs.iter().any(|s| s.name == name && s.from_str)
    }

    pub fn is_enum(&self, name: &str) -> bool {
        self.enums
            .iter()
            .any(|e| e.name == name && e.unsupported.is_none())
    }
}

fn struct_def(krate: &Crate, item: &Item, s: &rustdoc_types::Struct) -> StructDef {
    let mut is_clone = false;
    let mut from_str = false;
    let mut methods = Vec::new();
    for impl_id in &s.impls {
        let ItemEnum::Impl(imp) = &krate.index[impl_id].inner else {
            continue;
        };
        if let Some(trait_) = &imp.trait_ {
            let name = trait_.path.rsplit("::").next();
            is_clone |= name == Some("Clone");
            from_str |= name == Some("From")
                && matches!(trait_.args.as_deref(), Some(GenericArgs::AngleBracketed { args, .. })
                    if matches!(args.first(), Some(GenericArg::Type(Type::BorrowedRef { type_, .. }))
                        if matches!(type_.as_ref(), Type::Primitive(p) if p == "str")));
            continue;
        }
        for method_id in &imp.items {
            let method = &krate.index[method_id];
            let ItemEnum::Function(function) = &method.inner else {
                continue;
            };
            if method.visibility != Visibility::Public {
                continue;
            }
            methods.push(method_def(method, function));
        }
    }
    let mut fields = Vec::new();
    if let rustdoc_types::StructKind::Plain { fields: ids, .. } = &s.kind {
        for id in ids {
            let field = &krate.index[id];
            if field.visibility != Visibility::Public {
                continue;
            }
            if let ItemEnum::StructField(ty) = &field.inner {
                if let Some(ty) = FieldType::from_type(ty) {
                    fields.push(FieldDef {
                        name: field.name.clone().unwrap_or_default(),
                        docs: field.docs.clone().unwrap_or_default(),
                        ty,
                    });
                }
            }
        }
    }
    StructDef {
        name: item.name.clone().unwrap_or_default(),
        docs: item.docs.clone().unwrap_or_default(),
        is_clone,
        from_str,
        methods,
        fields,
    }
}

fn method_def(item: &Item, function: &rustdoc_types::Function) -> MethodDef {
    let mut inputs = function.sig.inputs.iter();
    let mut params: Vec<(String, Type)> = Vec::new();
    let receiver = match function.sig.inputs.first() {
        Some((name, ty)) if name == "self" => {
            inputs.next();
            match ty {
                Type::BorrowedRef {
                    is_mutable: true, ..
                } => Receiver::RefMut,
                Type::BorrowedRef {
                    is_mutable: false, ..
                } => Receiver::Ref,
                _ => Receiver::Value,
            }
        }
        _ => Receiver::None,
    };
    params.extend(inputs.cloned());

    let mut bounds: HashMap<String, Vec<Bound>> = HashMap::new();
    for param in &function.generics.params {
        if let GenericParamDefKind::Type { bounds: b, .. } = &param.kind {
            bounds
                .entry(param.name.clone())
                .or_default()
                .extend(b.iter().filter_map(bound));
        }
    }
    for predicate in &function.generics.where_predicates {
        let WherePredicate::BoundPredicate {
            type_, bounds: b, ..
        } = predicate
        else {
            continue;
        };
        let key = match type_ {
            Type::Generic(name) => name.clone(),
            Type::QualifiedPath {
                name, self_type, ..
            } => match self_type.as_ref() {
                Type::Generic(generic) => format!("{generic}::{name}"),
                _ => continue,
            },
            _ => continue,
        };
        bounds
            .entry(key)
            .or_default()
            .extend(b.iter().filter_map(bound));
    }

    MethodDef {
        name: item.name.clone().unwrap_or_default(),
        hidden: is_hidden(item),
        docs: item.docs.clone().unwrap_or_default(),
        receiver,
        params,
        output: function.sig.output.clone(),
        bounds,
        deprecated: item.deprecation.is_some(),
    }
}

pub fn bound(b: &GenericBound) -> Option<Bound> {
    let GenericBound::TraitBound { trait_, .. } = b else {
        return None;
    };
    let (args, constraints) = match trait_.args.as_deref() {
        Some(GenericArgs::AngleBracketed { args, constraints }) => (
            args.iter()
                .filter_map(|a| match a {
                    GenericArg::Type(t) => Some(t.clone()),
                    _ => None,
                })
                .collect(),
            constraints.as_slice(),
        ),
        _ => (Vec::new(), [].as_slice()),
    };
    let item = constraints.iter().find_map(|c| match &c.binding {
        AssocItemConstraintKind::Equality(Term::Type(ty)) if c.name == "Item" => Some(ty.clone()),
        _ => None,
    });
    Some(Bound {
        trait_name: crate::types::last_segment(&trait_.path).to_string(),
        args,
        item,
    })
}

fn public_items(krate: &Crate) -> impl Iterator<Item = &Item> {
    // `paths` also lists the methods of the types.
    let methods: HashSet<_> = krate
        .index
        .values()
        .filter_map(|item| match &item.inner {
            ItemEnum::Impl(imp) => Some(&imp.items),
            _ => None,
        })
        .flatten()
        .collect();
    krate.paths.iter().filter_map(move |(id, summary)| {
        if summary.crate_id != 0
            || summary.path.first().map(String::as_str) != Some("rust_xlsxwriter")
            || methods.contains(id)
        {
            return None;
        }
        let item = krate.index.get(id)?;
        (item.visibility == Visibility::Public && !is_hidden(item)).then_some(item)
    })
}

fn public_modules(krate: &Crate) -> BTreeMap<String, String> {
    let modules: HashSet<&String> = krate
        .index
        .values()
        .filter(|item| matches!(item.inner, ItemEnum::Module(_)))
        .filter(|item| item.visibility == Visibility::Public)
        .filter_map(|item| item.name.as_ref())
        .collect();
    krate
        .paths
        .values()
        .filter(|summary| summary.crate_id == 0)
        .filter_map(|summary| match summary.path.as_slice() {
            [_, module, name] if modules.contains(module) => Some((name.clone(), module.clone())),
            _ => None,
        })
        .collect()
}

fn is_hidden(item: &Item) -> bool {
    item.attrs
        .iter()
        .any(|attr| matches!(attr, Attribute::Other(text) if text.contains("doc(hidden)")))
}

fn enum_def(krate: &Crate, item: &Item, e: &rustdoc_types::Enum) -> EnumDef {
    let name = item.name.clone().unwrap_or_default();
    let mut unsupported = None;
    if !e.generics.params.is_empty() {
        unsupported = Some("generic enum".to_string());
    }

    let mut variants = Vec::new();
    for id in &e.variants {
        let variant_item = &krate.index[id];
        let ItemEnum::Variant(variant) = &variant_item.inner else {
            continue;
        };
        let field_ids: Vec<&Id> = match &variant.kind {
            rustdoc_types::VariantKind::Plain => Vec::new(),
            rustdoc_types::VariantKind::Tuple(fields) => fields.iter().flatten().collect(),
            rustdoc_types::VariantKind::Struct { .. } => {
                unsupported.get_or_insert_with(|| "struct variant".to_string());
                Vec::new()
            }
        };
        let mut fields = Vec::new();
        for field_id in field_ids {
            let ItemEnum::StructField(ty) = &krate.index[field_id].inner else {
                continue;
            };
            match FieldType::from_type(ty) {
                Some(field) => fields.push(field),
                None => {
                    unsupported.get_or_insert_with(|| {
                        format!(
                            "variant {} has a non-primitive payload",
                            variant_item.name.as_deref().unwrap_or("?")
                        )
                    });
                }
            }
        }
        variants.push(VariantDef {
            name: variant_item.name.clone().unwrap_or_default(),
            docs: variant_item.docs.clone().unwrap_or_default(),
            fields,
        });
    }

    EnumDef {
        name,
        docs: item.docs.clone().unwrap_or_default(),
        variants,
        unsupported,
    }
}
