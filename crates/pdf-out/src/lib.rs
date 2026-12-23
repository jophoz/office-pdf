//! PDF output shared by the office-pdf converters.
//!
//! - [`canvas::Content`]: a `pdf_writer::Content` that also records what it
//!   draws into a [`display`] list while a [`canvas::Recording`] is open.
//! - [`display`]: positioned paths, text and images per page, independent of
//!   the source format; the common output IR of the converters.
//! - [`objstm::pack`]: moves objects into compressed object streams.
//! - [`document::DocumentWriter`]: pages, resources, catalog and metadata.
//! - [`shading`]: axial gradients as shading patterns.
//! - [`tiling`]: an image repeated as a tiling pattern.
//!
//! `canvas`, `display` and `objstm` are copied from docxide-pdf (Apache-2.0); see VENDORED.md at the repository root.

pub mod canvas;
pub mod display;
pub mod document;
pub mod objstm;
pub mod shading;
pub mod tiling;
