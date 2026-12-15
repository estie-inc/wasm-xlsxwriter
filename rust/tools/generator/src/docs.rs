/// The upstream item a doc comment belongs to, which names its page on docs.rs.
#[derive(Clone, Copy)]
pub enum Page<'a> {
    Struct(&'a str),
    Enum(&'a str),
    Method(&'a str, &'a str),
    Field(&'a str, &'a str),
    Variant(&'a str, &'a str),
    Function(&'a str),
    Alias(&'a str),
}

/// Links each generated item to its page in the `rust_xlsxwriter`
/// documentation.
pub struct Docs {
    version: String,
}

impl Docs {
    pub fn new(version: &str) -> Docs {
        Docs {
            version: version.to_string(),
        }
    }

    pub fn convert(&self, page: Page) -> String {
        format!(
            "See the [rust_xlsxwriter documentation]({}).",
            self.url(page)
        )
    }

    fn url(&self, page: Page) -> String {
        let path = match page {
            Page::Struct(name) => format!("struct.{name}.html"),
            Page::Enum(name) => format!("enum.{name}.html"),
            Page::Method(ty, name) => format!("struct.{ty}.html#method.{name}"),
            Page::Field(ty, name) => format!("struct.{ty}.html#structfield.{name}"),
            Page::Variant(ty, name) => format!("enum.{ty}.html#variant.{name}"),
            Page::Function(name) => format!("fn.{name}.html"),
            Page::Alias(name) => format!("type.{name}.html"),
        };
        format!(
            "https://docs.rs/rust_xlsxwriter/{}/rust_xlsxwriter/{path}",
            self.version
        )
    }
}
