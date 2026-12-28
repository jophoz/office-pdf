//! XLSX to PDF over the `xlsx` reader: the printed grid ([`grid`], roadmap
//! X3), cell drawing ([`render`], X4), pagination ([`page`], X5) and
//! headers and footers ([`headfoot`], X5).

pub mod chart;
pub mod color;
pub mod conditional;
pub mod error;
pub mod grid;
pub mod headfoot;
pub mod headings;
pub mod icons;
pub mod page;
pub mod pattern;
pub mod render;
pub mod shapes;
pub mod table;

pub use error::Error;
pub use render::{Options, convert, render};
