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
    /// Windows charset byte (`w:charset`, hex in the XML): 0x80 Shift-JIS, 0x81 Hangul,
    /// 0x86 GB2312, 0x88 Big5. Word keys missing-font substitution on it.
    pub charset: Option<u8>,
    /// False when `w:sig` lists code pages (`csb0`) without Latin-1: Word then
    /// draws Latin letters and digits of a complex-script run in this font in
    /// the run's Latin font (docx-pdf's `Run::latin_font_name`).
    pub latin_code_page: bool,
    /// `w:sig` usb2 bit 8 (Unicode range bit 72, Thaana): a missing font that
    /// declares it draws in MV Boli, Latin text too (Word online probe
    /// 2026-12-18: the bit alone does it, MV Boli's panose alone does not).
    pub thaana: bool,
}

pub type FontTable = HashMap<String, FontTableEntry>;
