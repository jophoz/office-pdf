//! Face metrics the PowerPoint converter needs beyond the embedding ones.
//! Written here (not from docxide-pdf).

use std::path::Path;

use crate::discovery::probe_face;

/// `usWinAscent / (usWinAscent + usWinDescent)` of a face's `OS/2` table,
/// where PowerPoint puts the baseline in a single line (Calibri 0.78, while
/// its hhea gives 0.75; docs/MEASUREMENTS.md "Texto em caixa"). None when
/// the face does not parse or has no usable `OS/2`.
pub fn win_split(path: &Path, face_index: u32) -> Option<f32> {
    probe_face(path, face_index, |face| {
        let os2 = face.tables().os2?;
        let ascent = f32::from(os2.windows_ascender());
        let descent = f32::from(os2.windows_descender()).abs();
        (ascent > 0.0).then(|| ascent / (ascent + descent))
    })
    .flatten()
}
