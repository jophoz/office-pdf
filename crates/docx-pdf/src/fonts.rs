//! Fonts: the shared `office-fonts` crate under Word's rules, with the keys
//! runs are registered and looked up by.

use std::collections::HashMap;
use std::sync::Arc;

use crate::model::Run;

pub(crate) use office_fonts::{
    FontContext, FontFiles, FontIndex, FontSetup, FontSource, Rules, composition, drawn_char_count,
    encode_as_gids, family_fallback, font_file, font_key_for, hhea_box, is_cjk_family,
    is_ligature_stand_in, is_non_drawing_format_char, memory, missing, register_font, rescue_fonts,
    to_winansi_bytes, winansi_to_char,
};

/// The Office Math zones laid out in the math font, by `MathZone` address
/// (`pdf::fonts::register_math_font`), drawing subset ids.
pub(crate) type MathBoxes = HashMap<usize, Arc<crate::math::MathBox>>;

/// A registered font; the math font's holds the document's laid-out zones.
pub(crate) type FontEntry = office_fonts::FontEntry<MathBoxes>;

/// Write the font key for a run into the provided buffer, returning it as a `&str`.
/// Avoids per-call heap allocation when callers reuse the buffer.
pub(crate) fn font_key_buf<'a>(run: &Run, buf: &'a mut String) -> &'a str {
    office_fonts::font_key_buf(&run.font_name, run.bold, run.italic, buf)
}

pub(crate) fn font_key(run: &Run) -> String {
    font_key_for(&run.font_name, run.bold, run.italic)
}
