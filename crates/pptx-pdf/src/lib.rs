//! PPTX to PDF over the `pptx` reader. So far (roadmap P2–P7) the slide's
//! background and shape tree: shapes, connectors, pictures and groups with
//! their fills and outlines ([`paint`]), placed through the groups'
//! transforms ([`place`]), their text ([`text`]), tables ([`table`]),
//! SmartArt and charts ([`chart`]); one page per shown slide ([`render`]).

pub mod error;
pub mod render;
pub mod table;
pub mod text;

pub use drawingml_pdf::{chart, paint, place};
use std::time::Duration;

use office_fonts::FontSetup;
use opc::Limits;
use pptx::Presentation;

pub use error::Error;
use error::{DEFAULT_MAX_PAGES, guard};

#[derive(Clone, Debug)]
pub struct Options {
    /// The most slides a presentation may show.
    pub max_pages: usize,
    /// How long drawing may take; checked before each shape.
    pub timeout: Option<Duration>,
    /// Where fonts are looked for (`OFFICE_PDF_FONTS` and the system's).
    pub font_setup: FontSetup,
}

impl Default for Options {
    fn default() -> Self {
        Self {
            max_pages: DEFAULT_MAX_PAGES,
            timeout: Some(Duration::from_secs(60)),
            font_setup: FontSetup::from_env(),
        }
    }
}

/// Convert the bytes of a `.pptx` to a PDF. Malformed input is an error,
/// never a panic.
pub fn convert(bytes: Vec<u8>, options: &Options) -> Result<Vec<u8>, Error> {
    guard(|| {
        let p = Presentation::from_bytes(bytes, Limits::default())?;
        render(&p, options)
    })
}

/// Draw a presentation's shown slides.
pub fn render(p: &Presentation, options: &Options) -> Result<Vec<u8>, Error> {
    guard(|| render::render(p, options))
}
