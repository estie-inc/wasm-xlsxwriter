//! Translate Rust code that uses rust_xlsxwriter into JavaScript that uses
//! wasm-xlsxwriter.

mod api;
mod example;
mod translate;

pub use api::{read_api, read_sources};
pub use example::{example, expression};
pub use translate::{Api, Translator, CONSTRUCTORS};
