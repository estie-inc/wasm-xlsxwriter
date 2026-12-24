//! Translate Rust code that uses rust_xlsxwriter into JavaScript that uses
//! this package.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use heck::{ToLowerCamelCase, ToUpperCamelCase};
use quote::ToTokens;
use syn::punctuated::Punctuated;
use syn::spanned::Spanned;
use syn::{BinOp, Block, Expr, ExprMethodCall, Lit, Pat, Stmt, Token, UnOp};

type R<T> = Result<T, String>;

/// Names exported by the JavaScript package.
#[derive(Default)]
pub struct Api {
    pub classes: HashSet<String>,
    pub enums: HashSet<String>,
    /// Instance method names of all classes.
    pub methods: HashSet<String>,
    /// `Class.method` for static methods.
    pub statics: HashSet<String>,
    /// `Class#method` for instance methods.
    pub members: HashSet<String>,
    pub constructors: HashSet<String>,
    /// Instance property names of all classes.
    pub properties: HashSet<String>,
    /// Top-level functions.
    pub functions: HashSet<String>,
    /// Every exported class, type and interface name.
    pub types: HashSet<String>,
    /// Type aliases such as `ChartBorder` mapped to the class they name.
    pub aliases: HashMap<String, String>,
    /// Why a JavaScript method name is missing.
    pub missing: HashMap<String, String>,
}

impl Api {
    fn unavailable(&self, name: &str) -> String {
        match self.missing.get(name) {
            Some(reason) => format!("uses {name}: {reason}"),
            None => format!("uses {name}, which is not available in JavaScript"),
        }
    }
}

const JS_RESERVED: &[&str] = &[
    "default", "new", "function", "var", "delete", "class", "export", "import", "this",
];

/// Upstream functions exposed as the JavaScript constructor, besides `new`.
pub const CONSTRUCTORS: &[(&str, &str)] = &[("Image", "new_from_buffer")];

/// Where the source lines of a documentation example are hidden, blank or
/// comments, by line number.
pub(crate) struct Layout {
    pub hidden: HashSet<usize>,
    pub blanks: HashSet<usize>,
    pub comments: BTreeMap<usize, String>,
}

pub struct Translator<'a> {
    api: &'a Api,
    layout: Option<&'a Layout>,
    pub imports: BTreeSet<String>,
    pub helpers: BTreeSet<String>,
    pub inputs: BTreeSet<String>,
    pub(crate) reads_files: bool,
    /// Rust names declared in each block, mapped to their JavaScript names.
    scopes: Vec<HashMap<String, String>>,
    renamed: usize,
    /// JavaScript names assigned again after their declaration.
    reassigned: HashSet<String>,
    hiding: bool,
    /// JavaScript names declared only by hidden statements so far.
    hidden_names: HashSet<String>,
    /// The `ChartType` variant of each chart binding, by JavaScript name.
    chart_types: HashMap<String, String>,
    /// The last `workbook.save(filename)` of the function, which becomes its
    /// return value. Earlier saves stay as saves.
    final_save: Option<*const Expr>,
}

impl<'a> Translator<'a> {
    pub fn new(api: &'a Api) -> Self {
        Translator {
            api,
            layout: None,
            imports: BTreeSet::new(),
            helpers: BTreeSet::new(),
            inputs: BTreeSet::new(),
            reads_files: false,
            scopes: Vec::new(),
            renamed: 0,
            reassigned: HashSet::new(),
            hiding: false,
            hidden_names: HashSet::new(),
            chart_types: HashMap::new(),
            final_save: None,
        }
    }

    /// Declare a Rust binding in the current block. Rust lets a binding
    /// shadow one of the same name, even in its own initializer, which
    /// JavaScript does not, so a binding that shadows one of an outer block
    /// gets a new name, and one that shadows a binding of the same block
    /// assigns to it. A binding that only hidden lines of an example declared
    /// is declared again where the example shows it.
    fn declare(&mut self, name: &str) -> (String, bool) {
        if let Some(existing) = self
            .scopes
            .last()
            .and_then(|scope| scope.get(name))
            .cloned()
        {
            let redeclared = !self.hiding && self.hidden_names.remove(&existing);
            return (existing, !redeclared);
        }
        let visible = self.scopes.iter().any(|scope| scope.contains_key(name));
        let js_name = if visible {
            self.renamed += 1;
            format!("{}_{}", js_ident(name), self.renamed)
        } else {
            js_ident(name)
        };
        if let Some(scope) = self.scopes.last_mut() {
            scope.insert(name.to_string(), js_name.clone());
        }
        if self.hiding {
            self.hidden_names.insert(js_name.clone());
        }
        (js_name, false)
    }

    fn lookup(&self, name: &str) -> String {
        self.scopes
            .iter()
            .rev()
            .find_map(|scope| scope.get(name).cloned())
            .unwrap_or_else(|| js_ident(name))
    }

    pub(crate) fn for_example(api: &'a Api, layout: &'a Layout) -> Self {
        Translator {
            layout: Some(layout),
            ..Translator::new(api)
        }
    }

    /// Translate the body of `fn create_new_xlsx_file(filename: &str)`, or
    /// of `fn main()` of a documentation example.
    pub fn function_body(&mut self, block: &Block) -> R<Vec<String>> {
        self.final_save = match self.layout {
            Some(_) => None,
            None => block.stmts.iter().rev().find_map(|stmt| match stmt {
                Stmt::Expr(expr, _) if saved_workbook(expr).is_some() => Some(expr as *const Expr),
                _ => None,
            }),
        };
        let mut lines = self.block(block, 1)?;
        prefer_const(&mut lines, &self.reassigned);
        Ok(lines)
    }

    fn block(&mut self, block: &Block, indent: usize) -> R<Vec<String>> {
        self.scopes.push(HashMap::new());
        let mut lines = Vec::new();
        let layout = self.layout;
        let mut last = block.brace_token.span.open().start().line;
        for stmt in &block.stmts {
            let start = stmt.span().start().line;
            if let Some(layout) = layout {
                if indent == 1 && layout.hidden.contains(&start) {
                    self.hiding = true;
                    let hidden = self.stmt(stmt, indent, &mut Vec::new());
                    self.hiding = false;
                    hidden?;
                    last = stmt.span().end().line;
                    continue;
                }
                let pad = "  ".repeat(indent);
                for line in last + 1..start {
                    if layout.hidden.contains(&line) {
                        continue;
                    }
                    if layout.blanks.contains(&line) {
                        if lines.last().is_some_and(|l: &String| !l.is_empty()) {
                            lines.push(String::new());
                        }
                    } else if let Some(comment) = layout.comments.get(&line) {
                        lines.push(format!("{pad}{comment}"));
                    }
                }
            }
            self.stmt(stmt, indent, &mut lines)?;
            last = stmt.span().end().line;
        }
        self.scopes.pop();
        Ok(lines)
    }

    fn stmt(&mut self, stmt: &Stmt, indent: usize, out: &mut Vec<String>) -> R<()> {
        let pad = "  ".repeat(indent);
        match stmt {
            Stmt::Local(local) => {
                let init = local.init.as_ref().ok_or("let without a value")?;
                let value = self.expr(&init.expr)?;
                if matches!(local.pat, Pat::Wild(_)) {
                    out.push(format!("{pad}{value};"));
                    return Ok(());
                }
                let (name, declared) = self.binding(&local.pat)?;
                if let Some(chart_type) = chart_type(&init.expr) {
                    self.chart_types.insert(name.clone(), chart_type);
                }
                if declared {
                    self.reassigned.insert(name.clone());
                    out.push(format!("{pad}{name} = {value};"));
                } else {
                    out.push(format!("{pad}let {name} = {value};"));
                }
            }
            Stmt::Expr(expr, _) if is_pinning_call(expr) || is_ok_unit(expr) => {}
            Stmt::Expr(expr, _) => {
                if let Some(target) = saved_workbook(expr) {
                    if self.final_save == Some(expr as *const Expr) {
                        out.push(format!("{pad}return {};", self.expr(target)?));
                    } else {
                        out.push(format!("{pad}{}.saveToBufferSync();", self.expr(target)?));
                    }
                } else if let Expr::ForLoop(for_loop) = expr {
                    // The loop binding lives in its own scope around the body.
                    self.scopes.push(HashMap::new());
                    let header = self.for_header(&for_loop.pat, &for_loop.expr)?;
                    out.push(format!("{pad}for ({header}) {{"));
                    out.extend(self.block(&for_loop.body, indent + 1)?);
                    out.push(format!("{pad}}}"));
                    self.scopes.pop();
                } else if let Expr::If(if_expr) = expr {
                    let cond = self.expr(&if_expr.cond)?;
                    out.push(format!("{pad}if ({cond}) {{"));
                    out.extend(self.block(&if_expr.then_branch, indent + 1)?);
                    match &if_expr.else_branch {
                        Some((_, else_expr)) => match else_expr.as_ref() {
                            Expr::Block(block) => {
                                out.push(format!("{pad}}} else {{"));
                                out.extend(self.block(&block.block, indent + 1)?);
                                out.push(format!("{pad}}}"));
                            }
                            _ => return Err("else if".to_string()),
                        },
                        None => out.push(format!("{pad}}}")),
                    }
                } else {
                    out.push(format!("{pad}{};", self.expr(expr)?));
                }
            }
            Stmt::Macro(mac)
                if mac.mac.path.is_ident("assert_eq") || mac.mac.path.is_ident("assert") =>
            {
                let args = mac
                    .mac
                    .parse_body_with(Punctuated::<Expr, Token![,]>::parse_terminated)
                    .map_err(|e| format!("assert body: {e}"))?;
                let condition = match args.iter().collect::<Vec<_>>().as_slice() {
                    [left, right, ..] if mac.mac.path.is_ident("assert_eq") => {
                        format!("{} === {}", self.expr(left)?, self.expr(right)?)
                    }
                    [condition, ..] => self.expr(condition)?,
                    [] => return Err("assert without arguments".to_string()),
                };
                out.push(format!("{pad}console.assert({condition});"));
            }
            Stmt::Macro(mac) => {
                return Err(format!(
                    "macro statement {}",
                    mac.mac.path.to_token_stream()
                ))
            }
            Stmt::Item(syn::Item::Use(_)) => {}
            Stmt::Item(_) => return Err("nested item".to_string()),
        }
        Ok(())
    }

    fn for_header(&mut self, pat: &Pat, iter: &Expr) -> R<String> {
        if let Expr::Range(range) = iter {
            let start = range
                .start
                .as_deref()
                .map(|e| self.expr(e))
                .transpose()?
                .unwrap_or("0".to_string());
            let end = self.expr(range.end.as_deref().ok_or("open range")?)?;
            let (mut binding, _) = self.binding(pat)?;
            if binding.is_empty() {
                binding = "_".to_string();
            }
            let op = if matches!(range.limits, syn::RangeLimits::Closed(_)) {
                "<="
            } else {
                "<"
            };
            return Ok(format!(
                "let {binding} = {start}; {binding} {op} {end}; {binding}++"
            ));
        }
        let (base, enumerate) = iterable(iter)?;
        let base = self.expr(base)?;
        let (binding, _) = self.binding(pat)?;
        if enumerate {
            Ok(format!("const {binding} of {base}.entries()"))
        } else {
            Ok(format!("const {binding} of {base}"))
        }
    }

    /// Declare the names of a pattern; `declared` is true when a single name
    /// is already declared in this block, so the statement is an assignment.
    fn binding(&mut self, pat: &Pat) -> R<(String, bool)> {
        match pat {
            Pat::Ident(ident) => Ok(self.declare(&ident.ident.to_string())),
            Pat::Type(typed) => self.binding(&typed.pat),
            Pat::Reference(reference) => self.binding(&reference.pat),
            Pat::Tuple(tuple) => {
                let mut items = Vec::new();
                for p in &tuple.elems {
                    let (name, declared) = self.binding(p)?;
                    if declared {
                        return Err("tuple pattern that reassigns a binding".to_string());
                    }
                    items.push(name);
                }
                Ok((format!("[{}]", items.join(", ")), false))
            }
            Pat::Wild(_) => Ok((String::new(), false)),
            _ => Err(format!("pattern {}", pat.to_token_stream())),
        }
    }

    pub(crate) fn expr(&mut self, expr: &Expr) -> R<String> {
        match expr {
            Expr::Lit(lit) => literal(&lit.lit),
            Expr::Path(path) => self.path(&path.path),
            Expr::Reference(reference) => self.expr(&reference.expr),
            Expr::Try(try_) => self.expr(&try_.expr),
            Expr::Cast(cast) => {
                let value = self.expr(&cast.expr)?;
                if cast.ty.to_token_stream().to_string() == "char" {
                    Ok(format!("String.fromCharCode({value})"))
                } else {
                    Ok(value)
                }
            }
            Expr::Paren(paren) => Ok(format!("({})", self.expr(&paren.expr)?)),
            Expr::Group(group) => self.expr(&group.expr),
            Expr::Unary(unary) => match unary.op {
                UnOp::Deref(_) => self.expr(&unary.expr),
                UnOp::Neg(_) => Ok(format!("-{}", self.expr(&unary.expr)?)),
                UnOp::Not(_) => Ok(format!("!{}", self.expr(&unary.expr)?)),
                _ => Err("unary operator".to_string()),
            },
            Expr::Binary(binary) => {
                let left = self.expr(&binary.left)?;
                let right = self.expr(&binary.right)?;
                match binary.op {
                    BinOp::Div(_) if !is_float(&binary.left) && !is_float(&binary.right) => {
                        Ok(format!("Math.trunc({left} / {right})"))
                    }
                    op => {
                        if is_assign(&op) {
                            self.reassigned.insert(left.clone());
                        }
                        Ok(format!("{left} {} {right}", op.to_token_stream()))
                    }
                }
            }
            Expr::Array(array) => Ok(format!("[{}]", self.list(array.elems.iter())?)),
            Expr::Repeat(repeat) => Ok(format!(
                "Array({}).fill({})",
                self.expr(&repeat.len)?,
                self.expr(&repeat.expr)?
            )),
            Expr::Tuple(tuple) => self.tuple(&tuple.elems),
            Expr::Index(index) => Ok(format!(
                "{}[{}]",
                self.expr(&index.expr)?,
                self.expr(&index.index)?
            )),
            Expr::Assign(assign) => {
                let left = self.expr(&assign.left)?;
                self.reassigned.insert(left.clone());
                Ok(format!("{left} = {}", self.expr(&assign.right)?))
            }
            Expr::Range(range) => {
                let start = self.expr(range.start.as_deref().ok_or("open range")?)?;
                let end = self.expr(range.end.as_deref().ok_or("open range")?)?;
                self.helpers.insert("range".to_string());
                if matches!(range.limits, syn::RangeLimits::Closed(_)) {
                    Ok(format!("range({start}, {end} + 1)"))
                } else {
                    Ok(format!("range({start}, {end})"))
                }
            }
            Expr::Struct(literal) => self.struct_literal(literal),
            Expr::Field(field) => match &field.member {
                syn::Member::Unnamed(index) => {
                    Ok(format!("{}[{}]", self.expr(&field.base)?, index.index))
                }
                syn::Member::Named(name) => Err(format!("field access .{name}")),
            },
            Expr::Macro(mac) => self.macro_expr(&mac.mac),
            Expr::Call(call) => self.call(call),
            Expr::MethodCall(call) => self.method_call(call),
            other => Err(format!("expression {}", kind(other))),
        }
    }

    fn list<'e>(&mut self, items: impl Iterator<Item = &'e Expr>) -> R<String> {
        let items: R<Vec<String>> = items.map(|e| self.expr(e)).collect();
        Ok(items?.join(", "))
    }

    fn tuple(&mut self, elems: &Punctuated<Expr, Token![,]>) -> R<String> {
        Ok(format!("[{}]", self.list(elems.iter())?))
    }

    /// Path segments without the crate name, with type aliases resolved.
    fn segments(&self, path: &syn::Path) -> Vec<String> {
        let mut segments: Vec<String> = path.segments.iter().map(|s| s.ident.to_string()).collect();
        if segments.first().is_some_and(|s| s == "rust_xlsxwriter") {
            segments.remove(0);
        }
        if let Some(target) = segments.first().and_then(|s| self.api.aliases.get(s)) {
            segments[0] = target.clone();
        }
        segments
    }

    fn path(&mut self, path: &syn::Path) -> R<String> {
        let segments = self.segments(path);
        match segments.as_slice() {
            [name] if name == "None" => Ok("undefined".to_string()),
            [ty, constant] if ty == "f64" => match constant.as_str() {
                "NAN" => Ok("NaN".to_string()),
                "INFINITY" => Ok("Infinity".to_string()),
                "NEG_INFINITY" => Ok("-Infinity".to_string()),
                _ => Err(format!("path f64::{constant}")),
            },
            [name] => Ok(self.lookup(name)),
            [type_name, variant] if self.api.enums.contains(type_name) => {
                Ok(format!("\"{variant}\""))
            }
            [type_name, constant]
                if self.api.statics.contains(&static_name(type_name, constant)) =>
            {
                self.imports.insert(type_name.clone());
                Ok(format!("{}()", static_name(type_name, constant)))
            }
            _ => Err(format!("path {}", segments.join("::"))),
        }
    }

    fn call(&mut self, call: &syn::ExprCall) -> R<String> {
        let Expr::Path(func) = call.func.as_ref() else {
            return Err("call of a non-path".to_string());
        };
        let segments = self.segments(&func.path);
        let mut parts: Vec<String> = call.args.iter().map(|a| self.expr(a)).collect::<R<_>>()?;
        let args = parts.join(", ");
        match segments.as_slice() {
            [name] if name == "Some" => Ok(args),
            [.., module, name] if module == "civil" && (name == "date" || name == "datetime") => {
                parts[1] = format!("{} - 1", parts[1]);
                if let Some(nanos) = parts.get_mut(6) {
                    *nanos = format!("{nanos} / 1e6");
                }
                Ok(format!("new Date(Date.UTC({}))", parts.join(", ")))
            }
            // Rust string types are all plain strings in JavaScript.
            [.., ty, name] if (ty == "String" || ty == "Cow") && name == "from" => Ok(args),
            [name] if self.api.functions.contains(&name.to_lower_camel_case()) => {
                let js_name = name.to_lower_camel_case();
                self.imports.insert(js_name.clone());
                Ok(format!("{js_name}({args})"))
            }
            [module, name] if module == "common" => {
                let helper = name.to_lower_camel_case();
                self.helpers.insert(helper.clone());
                Ok(format!("{helper}({args})"))
            }
            [type_name, variant] if self.api.enums.contains(type_name) => {
                if call.args.len() == 1 {
                    Ok(format!("{{ {variant}: {args} }}"))
                } else {
                    Ok(format!("{{ {variant}: [{args}] }}"))
                }
            }
            [type_name, name] if self.api.classes.contains(type_name) => {
                self.imports.insert(type_name.clone());
                if type_name == "Image" && name == "new" && self.layout.is_some() {
                    self.reads_files = true;
                    return Ok(format!(
                        "new Image(readFileSync({}))",
                        self.expr(call.args.first().ok_or("Image::new without a path")?)?
                    ));
                }
                if type_name == "Image" && name == "new" {
                    let path = image_path(call.args.first())?;
                    self.helpers.insert("readInput".to_string());
                    self.inputs.insert(path.clone());
                    return Ok(format!("new Image(readInput(\"{path}\"))"));
                }
                if name == "new"
                    || name == "default"
                    || CONSTRUCTORS.contains(&(type_name.as_str(), name.as_str()))
                {
                    if !self.api.constructors.contains(type_name) {
                        return Err(self.api.unavailable(&format!("new {type_name}()")));
                    }
                    Ok(format!("new {type_name}({args})"))
                } else {
                    let js_name = static_name(type_name, name);
                    if !self.api.statics.contains(&js_name) {
                        return Err(self.api.unavailable(&js_name));
                    }
                    Ok(format!("{js_name}({args})"))
                }
            }
            _ => Err(format!("call {}", segments.join("::"))),
        }
    }

    fn method_call(&mut self, call: &ExprMethodCall) -> R<String> {
        // links[0] is the outermost call of the chain.
        let mut links = vec![call];
        while let Expr::MethodCall(inner) = links[links.len() - 1].receiver.as_ref() {
            links.push(inner);
        }
        // `chart.add_series().set_values(..)` becomes
        // `chart.pushSeries(new ChartSeries().setValues(..))`.
        if let Some(pos) = links
            .iter()
            .position(|c| c.method == "add_series" && c.args.is_empty())
        {
            let receiver = self.expr(&links[pos].receiver)?;
            let resets_marker = self
                .chart_types
                .get(&receiver)
                .is_some_and(|t| MARKER_RESET_CHART_TYPES.contains(&t.as_str()));
            if resets_marker && links[..pos].iter().any(|c| c.method == "set_marker") {
                return Err("Chart.pushSeries resets the marker set on the series (jmcnamara/rust_xlsxwriter#247)".to_string());
            }
            self.imports.insert("ChartSeries".to_string());
            let mut out = format!("{receiver}.pushSeries(new ChartSeries()");
            for link in links[..pos].iter().rev() {
                out.push_str(&self.link(link)?);
            }
            out.push(')');
            return Ok(out);
        }
        if let Some(date) = self.chrono_date(&links)? {
            return Ok(date);
        }
        let receiver = self.expr(&call.receiver)?;
        Ok(format!("{receiver}{}", self.link(call)?))
    }

    /// `NaiveDate::from_ymd_opt(y, m, d).unwrap().and_hms_opt(h, mi, s).unwrap()`
    /// becomes a JS `Date` of the same UTC date and time, which the package
    /// reads as the same naive date and time.
    fn chrono_date(&mut self, links: &[&ExprMethodCall]) -> R<Option<String>> {
        let Some(Expr::Call(root)) = links.last().map(|c| c.receiver.as_ref()) else {
            return Ok(None);
        };
        let Expr::Path(func) = root.func.as_ref() else {
            return Ok(None);
        };
        let segments = self.segments(&func.path);
        if !segments.ends_with(&["NaiveDate".to_string(), "from_ymd_opt".to_string()]) {
            return Ok(None);
        }
        let mut parts: Vec<String> = root.args.iter().map(|a| self.expr(a)).collect::<R<_>>()?;
        parts[1] = format!("{} - 1", parts[1]);
        for link in links.iter().rev() {
            match link.method.to_string().as_str() {
                "unwrap" | "expect" => {}
                "and_hms_opt" | "and_hms_milli_opt" => {
                    for arg in &link.args {
                        parts.push(self.expr(arg)?);
                    }
                }
                other => return Err(format!("chrono method {other}")),
            }
        }
        Ok(Some(format!("new Date(Date.UTC({}))", parts.join(", "))))
    }

    fn struct_literal(&mut self, literal: &syn::ExprStruct) -> R<String> {
        let segments = self.segments(&literal.path);
        let [type_name] = segments.as_slice() else {
            return Err(format!("struct literal {}", segments.join("::")));
        };
        if !self.api.constructors.contains(type_name) {
            return Err(self.api.unavailable(&format!("new {type_name}()")));
        }
        if let Some(rest) = &literal.rest {
            let is_default = matches!(rest.as_ref(), Expr::Call(call)
                if matches!(call.func.as_ref(), Expr::Path(p) if p.path.segments.last().is_some_and(|s| s.ident == "default")));
            if !is_default {
                return Err("struct literal with a non-default base".to_string());
            }
        }
        let mut fields = Vec::new();
        for field in &literal.fields {
            let syn::Member::Named(name) = &field.member else {
                return Err("struct literal with unnamed fields".to_string());
            };
            let js_name = name.to_string().to_lower_camel_case();
            if !self.api.properties.contains(&js_name) {
                return Err(self.api.unavailable(&js_name));
            }
            fields.push(format!("{js_name}: {}", self.expr(&field.expr)?));
        }
        self.imports.insert(type_name.clone());
        Ok(format!(
            "Object.assign(new {type_name}(), {{ {} }})",
            fields.join(", ")
        ))
    }

    fn link(&mut self, call: &ExprMethodCall) -> R<String> {
        let method = call.method.to_string();
        match method.as_str() {
            "unwrap" | "expect" | "to_string" | "to_owned" | "into" | "as_str" | "collect" => {
                Ok(String::new())
            }
            "concat" if call.args.is_empty() => Ok(".join(\"\")".to_string()),
            _ => {
                let js_name = method.to_lower_camel_case();
                if !self.api.methods.contains(&js_name) {
                    return Err(self.api.unavailable(&js_name));
                }
                Ok(format!(".{js_name}({})", self.list(call.args.iter())?))
            }
        }
    }

    fn macro_expr(&mut self, mac: &syn::Macro) -> R<String> {
        let name = mac.path.to_token_stream().to_string();
        if name == "vec" {
            let items = mac
                .parse_body_with(Punctuated::<Expr, Token![,]>::parse_terminated)
                .map_err(|e| format!("vec! body: {e}"))?;
            return Ok(format!("[{}]", self.list(items.iter())?));
        }
        if name == "format" {
            return self.format_macro(mac);
        }
        Err(format!("macro {name}!"))
    }

    /// `format!("a {} b {name}", x)` becomes the template literal
    /// `` `a ${x} b ${name}` ``.
    fn format_macro(&mut self, mac: &syn::Macro) -> R<String> {
        let items = mac
            .parse_body_with(Punctuated::<Expr, Token![,]>::parse_terminated)
            .map_err(|e| format!("format! body: {e}"))?;
        let mut items = items.iter();
        let Some(Expr::Lit(syn::ExprLit {
            lit: Lit::Str(template),
            ..
        })) = items.next()
        else {
            return Err("format! without a literal".to_string());
        };
        let template = template.value();
        let mut out = String::from("`");
        let mut chars = template.chars().peekable();
        while let Some(c) = chars.next() {
            match c {
                '{' if chars.peek() == Some(&'{') => {
                    chars.next();
                    out.push('{');
                }
                '}' if chars.peek() == Some(&'}') => {
                    chars.next();
                    out.push('}');
                }
                '{' => {
                    let name: String = chars.by_ref().take_while(|c| *c != '}').collect();
                    let value = if name.is_empty() {
                        self.expr(items.next().ok_or("format! with fewer arguments")?)?
                    } else if name.chars().all(|c| c.is_alphanumeric() || c == '_') {
                        self.lookup(&name)
                    } else {
                        return Err(format!("format! spec {{{name}}}"));
                    };
                    out.push_str(&format!("${{{value}}}"));
                }
                '`' | '\\' => {
                    out.push('\\');
                    out.push(c);
                }
                '$' => out.push_str("\\$"),
                c => out.push(c),
            }
        }
        out.push('`');
        Ok(out)
    }
}

/// Upstream calls that only pin values to those in its Excel files. The
/// harness compares chart axis ids by order of appearance instead.
const PINNING_CALLS: &[&str] = &["set_axis_ids", "set_axis2_ids"];

fn is_pinning_call(expr: &Expr) -> bool {
    let expr = match expr {
        Expr::Try(try_) => try_.expr.as_ref(),
        other => other,
    };
    matches!(expr, Expr::MethodCall(call) if PINNING_CALLS.contains(&call.method.to_string().as_str()))
}

fn static_name(type_name: &str, name: &str) -> String {
    format!("{type_name}.{}", name.to_lower_camel_case())
}

/// The workbook of a `workbook.save(filename)?` statement.
fn saved_workbook(expr: &Expr) -> Option<&Expr> {
    let expr = match expr {
        Expr::Try(try_) => try_.expr.as_ref(),
        other => other,
    };
    match expr {
        Expr::MethodCall(call) if call.method == "save" => Some(call.receiver.as_ref()),
        _ => None,
    }
}

fn is_ok_unit(expr: &Expr) -> bool {
    matches!(expr, Expr::Call(call) if matches!(call.func.as_ref(), Expr::Path(p) if p.path.is_ident("Ok")))
}

/// The collection a `for` loop walks and whether it is enumerated.
fn iterable(expr: &Expr) -> R<(&Expr, bool)> {
    match expr {
        Expr::MethodCall(call) if call.method == "enumerate" => {
            Ok((iterable(&call.receiver)?.0, true))
        }
        Expr::MethodCall(call) if call.method == "iter" || call.method == "into_iter" => {
            Ok((&call.receiver, false))
        }
        Expr::Reference(reference) => Ok((&reference.expr, false)),
        Expr::Path(_) | Expr::Array(_) | Expr::Call(_) | Expr::Field(_) => Ok((expr, false)),
        Expr::MethodCall(call) => Err(format!("loop over .{}()", call.method)),
        other => Err(format!("loop over {}", kind(other))),
    }
}

fn image_path(arg: Option<&Expr>) -> R<String> {
    match arg {
        Some(Expr::Lit(syn::ExprLit {
            lit: Lit::Str(path),
            ..
        })) => path
            .value()
            .strip_prefix("tests/input/")
            .map(str::to_string)
            .ok_or_else(|| format!("image path {}", path.value())),
        _ => Err("image path is not a literal".to_string()),
    }
}

fn literal(lit: &Lit) -> R<String> {
    match lit {
        Lit::Int(int) => {
            let text = int.to_string();
            Ok(text[..text.len() - int.suffix().len()]
                .trim_end_matches('_')
                .to_string())
        }
        Lit::Float(float) => Ok(float.base10_digits().to_string()),
        Lit::Str(text) => Ok(serde_json::Value::from(text.value()).to_string()),
        Lit::Char(ch) => Ok(serde_json::Value::from(ch.value().to_string()).to_string()),
        Lit::Bool(b) => Ok(b.value.to_string()),
        _ => Err("literal".to_string()),
    }
}

fn is_float(expr: &Expr) -> bool {
    matches!(expr, Expr::Lit(lit) if matches!(lit.lit, Lit::Float(_)))
}

fn js_ident(name: &str) -> String {
    let camel = name.to_lower_camel_case();
    if JS_RESERVED.contains(&camel.as_str()) {
        format!("{camel}_")
    } else {
        camel
    }
}

fn kind(expr: &Expr) -> &'static str {
    match expr {
        Expr::Closure(_) => "closure",
        Expr::Match(_) => "match",
        Expr::If(_) => "if",
        Expr::Block(_) => "block",
        Expr::While(_) => "while",
        Expr::Loop(_) => "loop",
        Expr::Return(_) => "return",
        Expr::Let(_) => "let expression",
        _ => "other",
    }
}

/// Chart types whose `Chart::push_series` replaces the marker of the series
/// with none.
const MARKER_RESET_CHART_TYPES: &[&str] = &[
    "Line",
    "LineStacked",
    "LinePercentStacked",
    "Radar",
    "ScatterStraight",
    "ScatterSmooth",
];

/// The `ChartType` variant of `Chart::new(ChartType::X)` or `Chart::new_x()`.
fn chart_type(expr: &Expr) -> Option<String> {
    let Expr::Call(call) = expr else { return None };
    let Expr::Path(func) = call.func.as_ref() else {
        return None;
    };
    let segments: Vec<String> = func
        .path
        .segments
        .iter()
        .map(|s| s.ident.to_string())
        .collect();
    match segments.as_slice() {
        [chart, new] if chart == "Chart" && new == "new" => match call.args.first() {
            Some(Expr::Path(arg)) => arg.path.segments.last().map(|s| s.ident.to_string()),
            _ => None,
        },
        [chart, new] if chart == "Chart" => {
            new.strip_prefix("new_").map(|t| t.to_upper_camel_case())
        }
        _ => None,
    }
}

fn is_assign(op: &BinOp) -> bool {
    matches!(
        op,
        BinOp::AddAssign(_)
            | BinOp::SubAssign(_)
            | BinOp::MulAssign(_)
            | BinOp::DivAssign(_)
            | BinOp::RemAssign(_)
            | BinOp::BitXorAssign(_)
            | BinOp::BitAndAssign(_)
            | BinOp::BitOrAssign(_)
            | BinOp::ShlAssign(_)
            | BinOp::ShrAssign(_)
    )
}

/// Declare a binding with `const` when nothing assigns to it again.
fn prefer_const(lines: &mut [String], reassigned: &HashSet<String>) {
    for line in lines.iter_mut() {
        let body = line.trim_start();
        let Some((pattern, _)) = body
            .strip_prefix("let ")
            .and_then(|rest| rest.split_once(" = "))
        else {
            continue;
        };
        if pattern
            .trim_matches(['[', ']'])
            .split(", ")
            .all(|name| !reassigned.contains(name))
        {
            let indent = line.len() - body.len();
            *line = format!("{}const {}", &line[..indent], &body[4..]);
        }
    }
}
