//! DrawingML painted into `pdf-out` content, shared by the PPTX and XLSX
//! converters: fills and outlines ([`paint`]), where a shape lands
//! ([`place`]), colours through a scheme ([`colors`]), shadows and glows
//! ([`effects`]) and charts
//! ([`chart`]), whose text each converter lays out with its own fonts
//! ([`chart::TextHost`]), and text in shapes as PowerPoint lays it out
//! ([`text`]), which Excel's shapes follow too.

pub mod chart;
pub mod colors;
pub mod effects;
pub mod paint;
pub mod place;
pub mod text;

/// The application whose export the drawing follows where Excel and
/// PowerPoint differ (the metrics of text in shapes).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum App {
    PowerPoint,
    Excel,
}
