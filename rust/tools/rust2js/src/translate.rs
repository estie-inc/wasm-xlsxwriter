//! Translate Rust code that uses rust_xlsxwriter into JavaScript that uses
//! this package.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use heck::ToLowerCamelCase;
use proc_macro2::extra::DelimSpan;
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
    /// Comments after the code of a line.
    pub trailing: BTreeMap<usize, String>,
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
    /// The class of each binding that a constructor creates, by JavaScript
    /// name.
    classes: HashMap<String, String>,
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
            classes: HashMap::new(),
            final_save: None,
        }
    }

    /// Declare a Rust binding in the current block. Rust lets a binding
    /// shadow one of the same name, even in its own initializer, which
    /// JavaScript does not, so a binding that shadows one of an outer block
    /// gets a new name, and one that shadows a binding of the same block
    /// assigns to it, unless it holds an object of another class. A binding
    /// that only hidden lines of an example declared is declared again where
    /// the example shows it.
    fn declare(&mut self, name: &str, class: Option<&String>) -> (String, bool) {
        if let Some(existing) = self
            .scopes
            .last()
            .and_then(|scope| scope.get(name))
            .cloned()
        {
            let redeclared = !self.hiding && self.hidden_names.remove(&existing);
            let other_class = class.is_some()
                && self
                    .classes
                    .get(&existing)
                    .is_some_and(|c| Some(c) != class);
            if redeclared || !other_class {
                return (existing, !redeclared);
            }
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
            let first = lines.len();
            self.stmt(stmt, indent, &mut lines)?;
            last = stmt.span().end().line;
            if let Some(layout) = layout {
                for line in lines.split_off(first) {
                    let pad = &line[..line.len() - line.trim_start().len()];
                    let (head, rest) = line.split_once('\n').unwrap_or((&line, ""));
                    lines.push(head.to_string());
                    lines.extend(rest.lines().map(|line| format!("{pad}{line}")));
                }
                if let (Some(line), Some(comment)) = (lines.last_mut(), layout.trailing.get(&last))
                {
                    line.push_str(&format!(" {comment}"));
                }
            }
        }
        self.scopes.pop();
        Ok(lines)
    }

    fn stmt(&mut self, stmt: &Stmt, indent: usize, out: &mut Vec<String>) -> R<()> {
        let pad = "  ".repeat(indent);
        match stmt {
            Stmt::Local(local) => {
                let init = local.init.as_ref().ok_or("let without a value")?;
                if matches!((&local.pat, &*init.expr), (Pat::Ident(_), Expr::MethodCall(call)) if call.method == "into")
                {
                    return Err("into() without a type".to_string());
                }
                let value = self.expr(&init.expr)?;
                if matches!(local.pat, Pat::Wild(_)) {
                    out.push(format!("{pad}{value};"));
                    return Ok(());
                }
                let annotation = match self.tuple_type(&init.expr) {
                    Some(ty) => format!(": {ty}"),
                    None => String::new(),
                };
                let class = self.class_of(&init.expr);
                let (name, declared) = match &local.pat {
                    Pat::Ident(ident) => self.declare(&ident.ident.to_string(), class.as_ref()),
                    pat => self.binding(pat)?,
                };
                if let Some(class) = class {
                    self.classes.insert(name.clone(), class);
                }
                if declared {
                    self.reassigned.insert(name.clone());
                    out.push(format!("{pad}{name} = {value};"));
                } else {
                    out.push(format!("{pad}let {name}{annotation} = {value};"));
                }
            }
            Stmt::Expr(expr, _) if is_ok_unit(expr) => {}
            Stmt::Expr(expr, _) => {
                if let Some(target) = saved_workbook(expr) {
                    if self.final_save == Some(expr as *const Expr) {
                        out.push(format!("{pad}return {};", self.expr(target)?));
                    } else {
                        out.push(format!("{pad}{}.saveToBufferSync();", self.expr(target)?));
                    }
                } else if let Some(target) = receiver_of(expr, "save_to_writer_start") {
                    self.helpers.insert("startStreaming".to_string());
                    out.push(format!("{pad}startStreaming({});", self.expr(target)?));
                } else if let Some(target) = receiver_of(expr, "save_to_writer_finish") {
                    let workbook = self.expr(target)?;
                    out.push(format!("{pad}{workbook}.finishStreaming();"));
                    out.push(format!("{pad}return {workbook};"));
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
                    if if_expr.else_branch.is_some() {
                        return Err("else".to_string());
                    }
                    out.push(format!("{pad}}}"));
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
            Pat::Ident(ident) => Ok(self.declare(&ident.ident.to_string(), None)),
            Pat::Type(typed) => self.binding(&typed.pat),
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

    /// The class that an expression such as `Format::new().set_bold()`
    /// creates an object of.
    fn class_of(&self, expr: &Expr) -> Option<String> {
        match expr {
            Expr::MethodCall(call) => self.class_of(&call.receiver),
            Expr::Try(try_) => self.class_of(&try_.expr),
            Expr::Call(call) => match call.func.as_ref() {
                Expr::Path(func) => match self.segments(&func.path).as_slice() {
                    [class, _] if self.api.classes.contains(class) => Some(class.clone()),
                    _ => None,
                },
                _ => None,
            },
            _ => None,
        }
    }

    /// The type of an expression that holds tuples, which TypeScript would
    /// infer to be arrays.
    fn tuple_type(&mut self, expr: &Expr) -> Option<String> {
        match expr {
            Expr::Array(array) => match array.elems.first() {
                Some(Expr::Tuple(tuple)) => {
                    let types: Option<Vec<String>> =
                        tuple.elems.iter().map(|e| self.element_type(e)).collect();
                    Some(format!("[{}][]", types?.join(", ")))
                }
                _ => None,
            },
            Expr::Call(call) if call.args.len() > 1 => {
                let Expr::Path(func) = call.func.as_ref() else {
                    return None;
                };
                match self.segments(&func.path).as_slice() {
                    [type_name, _] if self.api.enums.contains(type_name) => {
                        self.imports.insert(format!("type {type_name}"));
                        Some(type_name.clone())
                    }
                    _ => None,
                }
            }
            _ => None,
        }
    }

    fn element_type(&self, expr: &Expr) -> Option<String> {
        match expr {
            Expr::Reference(reference) => self.element_type(&reference.expr),
            Expr::Path(path) => {
                let name = self.lookup(&path.path.get_ident()?.to_string());
                self.classes.get(&name).cloned()
            }
            Expr::Lit(lit) => match lit.lit {
                Lit::Str(_) => Some("string".to_string()),
                Lit::Int(_) | Lit::Float(_) => Some("number".to_string()),
                _ => None,
            },
            _ => None,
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
            Expr::Unary(unary) => match unary.op {
                UnOp::Deref(_) => self.expr(&unary.expr),
                UnOp::Neg(_) => Ok(format!("-{}", self.expr(&unary.expr)?)),
                _ => Err("unary operator".to_string()),
            },
            Expr::Binary(binary) => {
                if matches!(binary.op, BinOp::Div(_))
                    && !is_float(&binary.left)
                    && !is_float(&binary.right)
                {
                    return Err("integer division".to_string());
                }
                let left = self.expr(&binary.left)?;
                let right = self.expr(&binary.right)?;
                Ok(format!("{left} {} {right}", binary.op.to_token_stream()))
            }
            Expr::Array(array) => self.array(&array.elems, array.bracket_token.span),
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
            _ => Err("unsupported expression".to_string()),
        }
    }

    fn list<'e>(&mut self, items: impl Iterator<Item = &'e Expr>) -> R<String> {
        let items: R<Vec<String>> = items.map(|e| self.expr(e)).collect();
        Ok(arguments(&items?))
    }

    /// An array of an example keeps its line breaks and the comments between
    /// its elements.
    fn array(&mut self, elems: &Punctuated<Expr, Token![,]>, brackets: DelimSpan) -> R<String> {
        let open = brackets.open().start().line;
        let close = brackets.close().start().line;
        let Some(layout) = self.layout.filter(|_| open != close) else {
            return Ok(format!("[{}]", self.list(elems.iter())?));
        };
        let comments = |from: usize, to: usize| {
            let lines = layout.comments.range(from + 1..to.max(from + 1));
            lines.map(|(_, comment)| comment.clone())
        };
        let mut lines = Vec::new();
        let mut last = open;
        for elem in elems {
            lines.extend(comments(last, elem.span().start().line));
            lines.push(format!("{},", self.expr(elem)?));
            last = elem.span().end().line;
        }
        lines.extend(comments(last, close));
        Ok(format!("[\n{}\n]", indented(&lines.join("\n"))))
    }

    /// Append a method call to its receiver, on a line of its own when the
    /// example has it there.
    fn append(&self, receiver: &mut String, call: &ExprMethodCall, link: &str) {
        let breaks = self.layout.is_some()
            && !link.is_empty()
            && call.receiver.span().end().line != call.method.span().start().line;
        if breaks {
            receiver.push('\n');
            receiver.push_str(&indented(link));
        } else {
            receiver.push_str(link);
        }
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
            _ => Err(format!("path {}", segments.join("::"))),
        }
    }

    fn call(&mut self, call: &syn::ExprCall) -> R<String> {
        let Expr::Path(func) = call.func.as_ref() else {
            return Err("call of a non-path".to_string());
        };
        let segments = self.segments(&func.path);
        let args = self.list(call.args.iter())?;
        match segments.as_slice() {
            [name] if name == "Some" => Ok(args),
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
                if type_name == "Image" && name == "new" && self.layout.is_some() {
                    self.imports.insert(type_name.clone());
                    self.reads_files = true;
                    return Ok(format!(
                        "new Image(readFileSync({}))",
                        self.expr(call.args.first().ok_or("Image::new without a path")?)?
                    ));
                }
                if type_name == "Image" && name == "new" {
                    let path = image_path(call.args.first())?;
                    self.helpers.insert("readImage".to_string());
                    self.inputs.insert(path.clone());
                    return Ok(format!("readImage(\"{path}\")"));
                }
                self.imports.insert(type_name.clone());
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
            self.imports.insert("ChartSeries".to_string());
            let mut series = "new ChartSeries()".to_string();
            for call in links[..pos].iter().rev() {
                let link = self.link(call)?;
                self.append(&mut series, call, &link);
            }
            return Ok(format!("{receiver}.pushSeries({})", arguments(&[series])));
        }
        if let Some(date) = self.chrono_date(&links)? {
            return Ok(date);
        }
        let mut out = self.expr(&call.receiver)?;
        let link = self.link(call)?;
        self.append(&mut out, call, &link);
        Ok(out)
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
            // Hidden from the upstream docs, which use a `Url` with the text and
            // the tip instead.
            "write_url_with_options" => {
                let args: Vec<String> = call
                    .args
                    .iter()
                    .map(|arg| self.expr(arg))
                    .collect::<R<_>>()?;
                let [row, col, link, text, tip, format] = args.as_slice() else {
                    return Err("write_url_with_options arguments".to_string());
                };
                self.imports.insert("Url".to_string());
                let url = format!("new Url({link}).setText({text}).setTip({tip})");
                Ok(if format == "undefined" {
                    format!(".writeUrl({row}, {col}, {url})")
                } else {
                    format!(".writeUrlWithFormat({row}, {col}, {url}, {format})")
                })
            }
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
            let brackets = match &mac.delimiter {
                syn::MacroDelimiter::Bracket(brackets) => brackets.span,
                _ => return Err("vec! without brackets".to_string()),
            };
            return self.array(&items, brackets);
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

/// The arguments of a call, on lines of their own when one of them has line
/// breaks. An array that is the only argument stays next to the parentheses.
fn arguments(items: &[String]) -> String {
    let is_array = matches!(items, [item] if item.starts_with('['));
    if is_array || items.iter().all(|item| !item.contains('\n')) {
        return items.join(", ");
    }
    format!("\n{},\n", indented(&items.join(",\n")))
}

fn indented(text: &str) -> String {
    let lines: Vec<String> = text.lines().map(|line| format!("  {line}")).collect();
    lines.join("\n")
}

fn static_name(type_name: &str, name: &str) -> String {
    format!("{type_name}.{}", name.to_lower_camel_case())
}

/// The workbook of a `workbook.save(filename)?` statement.
fn saved_workbook(expr: &Expr) -> Option<&Expr> {
    receiver_of(expr, "save")
}

/// The receiver of `expr` when it is a call of `method`.
fn receiver_of<'a>(expr: &'a Expr, method: &str) -> Option<&'a Expr> {
    let expr = match expr {
        Expr::Try(try_) => try_.expr.as_ref(),
        other => other,
    };
    match expr {
        Expr::MethodCall(call) if call.method == method => Some(call.receiver.as_ref()),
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
        Expr::Path(_) | Expr::Array(_) | Expr::Call(_) | Expr::Field(_) => Ok((expr, false)),
        Expr::MethodCall(call) => Err(format!("loop over .{}()", call.method)),
        _ => Err("loop over an expression".to_string()),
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
        let names = pattern.split(": ").next().unwrap_or(pattern);
        if names
            .trim_matches(['[', ']'])
            .split(", ")
            .all(|name| !reassigned.contains(name))
        {
            let indent = line.len() - body.len();
            *line = format!("{}const {}", &line[..indent], &body[4..]);
        }
    }
}
