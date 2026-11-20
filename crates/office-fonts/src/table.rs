//! The document's own font declarations, which steer substitution when a font
//! is missing. DOCX has `w:fonts` (family class, altName, charset); XLSX and
//! PPTX have no font table, so their converters pass an empty one or fill it
//! from the theme. Copied from docxide-pdf `src/model/mod.rs`.

use std::collections::HashMap;

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum FontFamily {
    Auto,
    Roman,
    Swiss,
    Modern,
    Script,
    Decorative,
}

#[derive(Clone, Debug)]
pub struct FontTableEntry {
    pub alt_name: Option<String>,
    pub family: FontFamily,
    /// Windows charset byte: 0x80 Shift-JIS, 0x81 Hangul, 0x86 GB2312,
    /// 0x88 Big5. Office keys missing-font substitution on it.
    pub charset: Option<u8>,
}

pub type FontTable = HashMap<String, FontTableEntry>;
