//! DrawingML pieces shared by DOCX, XLSX and PPTX.
//!
//! - [`geometry`]: the 187 preset shapes, custom geometry, guide formulas and
//!   text warps, evaluated to paths for a given size.
//! - [`shape_path`]: those paths drawn into a [`pdf_out::canvas::Content`].
//! - [`theme`]: the `a:theme` part (fonts, colour scheme, fill and line styles).
//! - [`color`]: `srgbClr`/`schemeClr`/`prstClr` and their transforms.
//!
//! Copied from docxide-pdf (Apache-2.0); see VENDORED.md at the repository root.

pub mod color;
pub mod geometry;
pub mod model;
pub mod shape_path;
pub mod theme;
pub mod xml;

pub use model::{CustomGeometry, CustomPathDef, ShapeGeometry};
pub use theme::Theme;
