//! Face metrics the PowerPoint converter needs beyond the embedding ones,
//! and where a face comes from.
//! Written here (not from docxide-pdf).

use std::path::Path;

use ttf_parser::Face;

use crate::discovery::probe_face;

/// The share of a single line above the baseline, where PowerPoint puts it,
/// for a face in a file. See [`line_split`].
pub fn file_line_split(path: &Path, face_index: u32) -> Option<f32> {
    probe_face(path, face_index, line_split).flatten()
}

/// [`file_line_split`] for a font program in memory (one the document
/// embeds).
pub fn data_line_split(data: &[u8], face_index: u32) -> Option<f32> {
    line_split(&Face::parse(data, face_index).ok()?)
}

/// The share of a single line above the baseline (docs/MEASUREMENTS.md,
/// "Texto em caixa" and "Fontes embutidas"):
/// - with `USE_TYPO_METRICS` set in `OS/2`, `(typoAscender + typoLineGap) /
///   (typoAscender − typoDescender + typoLineGap)`, the gap above the text
///   (Fauna One 987/243 with no gap: 0.802; Poppins Bold 1050/350 with a
///   100 gap: 0.767, where its usWin split is 0.644);
/// - otherwise `usWinAscent / (usWinAscent + usWinDescent)` (Calibri 0.78,
///   while its hhea gives 0.75);
/// - with no usable `OS/2`, the hhea ascender and descender.
///
/// PowerPoint reads `USE_TYPO_METRICS` in an `OS/2` older than version 4
/// too: Cambria Math (version 3, usWin 6383/5045) splits a line at 0.81
/// (docs/MEASUREMENTS.md "Fonte para o que falta").
pub fn line_split(face: &Face) -> Option<f32> {
    let split = |ascent: f32, descent: f32| {
        (ascent > 0.0 && descent >= 0.0).then(|| ascent / (ascent + descent))
    };
    if let Some(os2) = face.tables().os2 {
        if use_typo_metrics(face) {
            let gap = f32::from(os2.typographic_line_gap()).max(0.0);
            let ascent = f32::from(os2.typographic_ascender()) + gap;
            let descent = -f32::from(os2.typographic_descender());
            if let Some(s) = split(ascent, descent) {
                return Some(s);
            }
        }
        let ascent = f32::from(os2.windows_ascender());
        let descent = f32::from(os2.windows_descender()).abs();
        if let Some(s) = split(ascent, descent) {
            return Some(s);
        }
    }
    split(f32::from(face.ascender()), -f32::from(face.descender()))
}

/// Bit 7 of `OS/2` `fsSelection`, whatever the table's version
/// (`ttf_parser` reads it from version 4 only).
fn use_typo_metrics(face: &Face) -> bool {
    const FS_SELECTION: usize = 62;
    face.raw_face()
        .table(ttf_parser::Tag::from_bytes(b"OS/2"))
        .and_then(|t| t.get(FS_SELECTION..FS_SELECTION + 2))
        .is_some_and(|b| u16::from_be_bytes([b[0], b[1]]) & 0x80 != 0)
}

/// A font from Office's cloud cache (`…\Microsoft\FontCache\4\CloudFonts`),
/// which Office downloads on demand rather than the user installing it.
pub fn is_office_cloud_font(path: &Path) -> bool {
    let mut parts = path.components().map(|c| c.as_os_str());
    parts.any(|c| c.eq_ignore_ascii_case("FontCache"))
        && parts.any(|c| c.eq_ignore_ascii_case("CloudFonts"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cloud_fonts_are_told_by_their_folders() {
        let cloud = Path::new("C:/Users/u/AppData/Local/Microsoft/FontCache/4/CloudFonts/P/1.ttf");
        assert!(is_office_cloud_font(cloud));
        assert!(is_office_cloud_font(Path::new(
            "/x/fontcache/4/cloudfonts/a.ttf"
        )));
        let installed = Path::new("C:/Users/u/AppData/Local/Microsoft/Windows/Fonts/a.ttf");
        assert!(!is_office_cloud_font(installed));
        // The folders in their order only.
        assert!(!is_office_cloud_font(Path::new(
            "/CloudFonts/FontCache/a.ttf"
        )));
        assert!(!is_office_cloud_font(Path::new(
            "/x/FontCacheX/CloudFonts/a.ttf"
        )));
    }

    #[test]
    fn the_split_follows_the_metrics_the_face_asks_for() {
        // Calibri leaves USE_TYPO_METRICS off: usWin 1950/550.
        if let Some(s) = file_line_split(Path::new("C:/Windows/Fonts/calibri.ttf"), 0) {
            assert!((s - 0.78).abs() < 1e-4, "{s}");
        }
        // Cambria Math sets it in a version 3 OS/2: typo 1593/455, gap 353.
        if let Some(s) = file_line_split(Path::new("C:/Windows/Fonts/cambria.ttc"), 1) {
            assert!((s - 1946.0 / 2401.0).abs() < 1e-4, "{s}");
        }
        assert_eq!(data_line_split(b"not a font", 0), None);
    }
}
