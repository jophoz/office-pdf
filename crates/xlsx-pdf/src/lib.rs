//! XLSX to PDF over the `xlsx` reader: the printed grid ([`grid`], roadmap
//! X3), cell drawing ([`render`], X4) and a first pagination ([`page`]; X5
//! adds print titles, headers and footers).

pub mod color;
pub mod grid;
pub mod page;
pub mod render;

pub use render::{Options, convert, render};
