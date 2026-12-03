//! XLSX to PDF over the `xlsx` reader: the printed grid ([`grid`], roadmap
//! X3), cell drawing ([`render`], X4), pagination ([`page`], X5) and
//! headers and footers ([`headfoot`], X5).

pub mod color;
pub mod grid;
pub mod headfoot;
pub mod page;
pub mod render;

pub use render::{Options, convert, render};
