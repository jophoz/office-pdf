//! DrawingML painted into `pdf-out` content, shared by the PPTX and XLSX
//! converters: fills and outlines ([`paint`]), where a shape lands
//! ([`place`]), colours through a scheme ([`colors`]) and charts
//! ([`chart`]), whose text each converter lays out with its own fonts
//! ([`chart::TextHost`]).

pub mod chart;
pub mod colors;
pub mod paint;
pub mod place;
