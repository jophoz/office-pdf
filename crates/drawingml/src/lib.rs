//! DrawingML pieces shared by DOCX, XLSX and PPTX.
//!
//! - [`geometry`]: the 187 preset shapes, custom geometry, guide formulas and
//!   text warps, evaluated to paths for a given size.
//! - [`shape_path`]: those paths drawn into a [`pdf_out::canvas::Content`].
//! - [`theme`]: the `a:theme` part (fonts, colour scheme, fill and line styles).
//! - [`color`]: `srgbClr`/`schemeClr`/`prstClr` and their transforms.
//! - [`picture`]: image parts and their `a:blip` adjustments;
//!   [`image_embed`] writes them as PDF image XObjects.
//!
//! Copied from docxide-pdf (Apache-2.0); see VENDORED.md at the repository root.

pub mod color;
pub mod geometry;
pub mod image_embed;
pub mod model;
pub mod picture;
pub mod shape_path;
pub mod theme;
pub mod xml;

pub use image_embed::{ImageEmbedder, draw_image};
pub use model::{CustomGeometry, CustomPathDef, ShapeGeometry};
pub use picture::Picture;
pub use theme::Theme;
