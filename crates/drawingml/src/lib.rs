//! DrawingML pieces shared by DOCX, XLSX and PPTX.
//!
//! - [`geometry`]: the 187 preset shapes, custom geometry, guide formulas and
//!   text warps, evaluated to paths for a given size.
//! - [`shape_path`]: those paths drawn into a [`pdf_out::canvas::Content`].
//! - [`theme`]: the `a:theme` part (fonts, colour scheme, fill and line styles).
//! - [`color`]: `srgbClr`/`schemeClr`/`prstClr` and their transforms.
//! - [`picture`]: image parts and their `a:blip` adjustments;
//!   [`image_embed`] writes them as PDF image XObjects.
//! - [`props`]: transforms, fills, outlines, style references and the
//!   theme's style matrix, with colours resolved late; [`geometry_xml`]
//!   reads `a:prstGeom`/`a:custGeom`; [`path_shade`] the darkened and
//!   lightened paths of the presets.
//! - [`text`]: text bodies, list styles, paragraphs and runs, with every
//!   property optional so it can be inherited.
//! - [`chart`]: chart parts (`c:chartSpace`): plots, series with their
//!   cached values, axes, title and legend.
//!
//! Mostly copied from docxide-pdf (Apache-2.0); see VENDORED.md at the
//! repository root. `props`, `path_shade`, `text` and `chart` are written
//! here.

pub mod chart;
pub mod color;
pub mod geometry;
pub mod geometry_xml;
pub mod image_embed;
pub mod metafile;
pub mod model;
pub mod path_shade;
pub mod pattern;
pub mod picture;
pub mod props;
pub mod shape_path;
pub mod text;
pub mod theme;
pub mod xml;

pub use image_embed::{ImageEmbedder, draw_image, opacity_mask};
pub use model::{CustomGeometry, CustomPathDef, ShapeGeometry};
pub use picture::{Picture, Tile};
pub use theme::Theme;

/// Parse XML kept inside a file: a picture or a theme, never as large as a
/// sheet (`opc::parse_xml`).
pub(crate) fn parse_xml(xml: &str) -> Result<roxmltree::Document<'_>, roxmltree::Error> {
    const MAX_NODES: u32 = 2_000_000;
    // On the caller's stack: a real picture nests a few dozen elements.
    const MAX_DEPTH: usize = 256;
    if xml::too_complex(xml, MAX_NODES as usize, MAX_DEPTH) {
        return Err(roxmltree::Error::NodesLimitReached);
    }
    roxmltree::Document::parse_with_options(
        xml,
        roxmltree::ParsingOptions {
            nodes_limit: MAX_NODES,
            ..Default::default()
        },
    )
}
