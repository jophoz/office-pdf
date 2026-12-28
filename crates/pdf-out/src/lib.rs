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

/// `bytes` as a zlib stream (`/FlateDecode`), by zlib-rs at `level` (0 to
/// 9): half the time miniz_oxide takes on pictures, a few percent larger.
pub fn deflate(bytes: &[u8], level: u32) -> Vec<u8> {
    use std::io::Write;
    let level = flate2::Compression::new(level.min(9));
    let mut out = flate2::write::ZlibEncoder::new(Vec::new(), level);
    out.write_all(bytes)
        .and_then(|()| out.finish())
        .expect("writing to memory does not fail")
}
