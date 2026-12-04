//! PPTX to PDF over the `pptx` reader. So far (roadmap P2) the shape tree:
//! shapes, connectors, pictures and groups with their fills and outlines
//! ([`paint`]), placed through the groups' transforms ([`place`]); one page
//! per shown slide ([`render`]). Text, backgrounds, tables and charts come
//! in P3–P7.

pub mod error;
pub mod paint;
pub mod place;
pub mod render;

use std::time::Duration;

use opc::Limits;
use pptx::Presentation;

pub use error::Error;
use error::{DEFAULT_MAX_PAGES, guard};

#[derive(Clone, Debug)]
pub struct Options {
    /// The most slides a presentation may show.
    pub max_pages: usize,
    /// How long drawing may take; checked between slides.
    pub timeout: Option<Duration>,
}

impl Default for Options {
    fn default() -> Self {
        Self {
            max_pages: DEFAULT_MAX_PAGES,
            timeout: Some(Duration::from_secs(60)),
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
