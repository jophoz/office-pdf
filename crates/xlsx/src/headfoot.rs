//! Excel's header and footer codes (`oddHeader`, `firstFooter` …), parsed
//! into three sections of formatted runs (roadmap X5).
//!
//! `&L`, `&C` and `&R` start a section; `&P`, `&N`, `&D`, `&T`, `&A`, `&F`,
//! `&Z` and `&G` are fields; `&B`, `&I`, `&U`, `&E`, `&S`, `&X` and `&Y`
//! toggle bold, italic, underline, double underline, strikethrough,
//! superscript and subscript; `&"name,style"` sets the font, `&nn` its size
//! and `&K` its colour (`RRGGBB`, or a theme colour `ttSnnn`); `&&` is an
//! ampersand. Line breaks are literal. Formatting starts afresh in each
//! section. Unknown codes are dropped.

use crate::styles::{Color, ColorKind, Underline};

/// What a field shows, filled in when the page is printed.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Field {
    /// `&P`, `&P+n`, `&P-n`: the page number plus an offset.
    Page(i32),
    /// `&N`: the number of pages, plus an offset.
    Pages(i32),
    Date,
    Time,
    /// `&A`.
    SheetName,
    /// `&F`.
    FileName,
    /// `&Z`: the workbook's folder.
    FilePath,
    /// `&G`: a picture (from the sheet's legacy drawing).
    Picture,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Format {
    /// `None`: the Normal font.
    pub font: Option<String>,
    pub bold: bool,
    pub italic: bool,
    /// Points; `None`: the Normal font's size.
    pub size: Option<f32>,
    pub underline: Underline,
    pub strike: bool,
    pub superscript: bool,
    pub subscript: bool,
    pub color: Option<Color>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Piece {
    Text(String),
    Field(Field),
    LineBreak,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Run {
    pub piece: Piece,
    pub format: Format,
}

/// A header or footer: its left, centre and right sections.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct HeaderFooterText {
    pub left: Vec<Run>,
    pub center: Vec<Run>,
    pub right: Vec<Run>,
}

impl HeaderFooterText {
    pub fn is_empty(&self) -> bool {
        self.left.is_empty() && self.center.is_empty() && self.right.is_empty()
    }

    /// Parse a header or footer string.
    pub fn parse(s: &str) -> Self {
        let mut out = Self::default();
        // Text before any section code is centred.
        let mut section = 1;
        let mut format = Format::default();
        let mut text = String::new();
        let chars: Vec<char> = s.chars().collect();
        let mut i = 0;

        fn flush(out: &mut HeaderFooterText, section: usize, text: &mut String, format: &Format) {
            if text.is_empty() {
                return;
            }
            let runs = out.section_mut(section);
            let mut lines = text.split('\n').peekable();
            while let Some(line) = lines.next() {
                let line = line.trim_end_matches('\r');
                if !line.is_empty() {
                    runs.push(Run {
                        piece: Piece::Text(line.to_string()),
                        format: format.clone(),
                    });
                }
                if lines.peek().is_some() {
                    runs.push(Run {
                        piece: Piece::LineBreak,
                        format: format.clone(),
                    });
                }
            }
            text.clear();
        }
        let push_field = |out: &mut Self, section: usize, field: Field, format: &Format| {
            out.section_mut(section).push(Run {
                piece: Piece::Field(field),
                format: format.clone(),
            });
        };
        // `+n` or `-n` after a page field.
        let offset = |i: &mut usize| -> i32 {
            let sign = match chars.get(*i) {
                Some('+') => 1,
                Some('-') => -1,
                _ => return 0,
            };
            let digits: String = chars[*i + 1..]
                .iter()
                .take_while(|c| c.is_ascii_digit())
                .take(5)
                .collect();
            if digits.is_empty() {
                return 0;
            }
            *i += 1 + digits.len();
            sign * digits.parse::<i32>().unwrap_or(0)
        };

        while i < chars.len() {
            let c = chars[i];
            i += 1;
            if c != '&' {
                text.push(c);
                continue;
            }
            let Some(&code) = chars.get(i) else {
                break;
            };
            i += 1;
            match code {
                '&' => {
                    text.push('&');
                    continue;
                }
                'L' | 'C' | 'R' => {
                    flush(&mut out, section, &mut text, &format);
                    section = match code {
                        'L' => 0,
                        'C' => 1,
                        _ => 2,
                    };
                    format = Format::default();
                    continue;
                }
                _ => {}
            }
            flush(&mut out, section, &mut text, &format);
            match code {
                'P' => {
                    let n = offset(&mut i);
                    push_field(&mut out, section, Field::Page(n), &format);
                }
                'N' => {
                    let n = offset(&mut i);
                    push_field(&mut out, section, Field::Pages(n), &format);
                }
                'D' => push_field(&mut out, section, Field::Date, &format),
                'T' => push_field(&mut out, section, Field::Time, &format),
                'A' => push_field(&mut out, section, Field::SheetName, &format),
                'F' => push_field(&mut out, section, Field::FileName, &format),
                'Z' => push_field(&mut out, section, Field::FilePath, &format),
                'G' => push_field(&mut out, section, Field::Picture, &format),
                'B' => format.bold = !format.bold,
                'I' => format.italic = !format.italic,
                'U' => {
                    format.underline = match format.underline {
                        Underline::Single => Underline::None,
                        _ => Underline::Single,
                    }
                }
                'E' => {
                    format.underline = match format.underline {
                        Underline::Double => Underline::None,
                        _ => Underline::Double,
                    }
                }
                'S' => format.strike = !format.strike,
                'X' => {
                    format.superscript = !format.superscript;
                    format.subscript = false;
                }
                'Y' => {
                    format.subscript = !format.subscript;
                    format.superscript = false;
                }
                '"' => {
                    let end = chars[i..].iter().position(|&c| c == '"');
                    let spec: String = match end {
                        Some(n) => chars[i..i + n].iter().collect(),
                        None => chars[i..].iter().collect(),
                    };
                    i = end.map_or(chars.len(), |n| i + n + 1);
                    let (name, style) = spec.split_once(',').unwrap_or((&spec, ""));
                    let name = name.trim();
                    if !name.is_empty() && name != "-" {
                        format.font = Some(name.to_string());
                    }
                    let style = style.to_lowercase();
                    if !style.trim().is_empty() {
                        format.bold = style.contains("bold") || style.contains("negrito");
                        format.italic = style.contains("italic")
                            || style.contains("itálico")
                            || style.contains("oblique");
                    }
                }
                'K' => {
                    let spec: String = chars[i..].iter().take(6).collect();
                    if let Some(color) = parse_color(&spec) {
                        format.color = Some(color);
                        i += 6;
                    }
                }
                d if d.is_ascii_digit() => {
                    let mut digits = String::from(d);
                    while digits.len() < 3 {
                        match chars.get(i) {
                            Some(c) if c.is_ascii_digit() => {
                                digits.push(*c);
                                i += 1;
                            }
                            _ => break,
                        }
                    }
                    if let Ok(size) = digits.parse::<u32>()
                        && (1..=409).contains(&size)
                    {
                        format.size = Some(size as f32);
                    }
                }
                // `&O` outline, `&H` shadow and anything unknown.
                _ => {}
            }
        }
        flush(&mut out, section, &mut text, &format);
        out
    }

    fn section_mut(&mut self, section: usize) -> &mut Vec<Run> {
        match section {
            0 => &mut self.left,
            1 => &mut self.center,
            _ => &mut self.right,
        }
    }
}

/// `RRGGBB`, or `ttSnnn`: theme colour `tt` with `nnn` percent tint
/// (`S` = `+`) or shade (`-`).
fn parse_color(spec: &str) -> Option<Color> {
    let b = spec.as_bytes();
    if b.len() < 6 {
        return None;
    }
    if b.iter().all(u8::is_ascii_hexdigit) {
        let byte = |i: usize| u8::from_str_radix(&spec[i..i + 2], 16).ok();
        return Some(Color {
            kind: ColorKind::Argb([255, byte(0)?, byte(2)?, byte(4)?]),
            tint: 0.0,
        });
    }
    let theme: u32 = spec.get(0..2)?.parse().ok()?;
    let sign = match b[2] {
        b'+' => 1.0,
        b'-' => -1.0,
        _ => return None,
    };
    let pct: f64 = spec.get(3..6)?.parse().ok()?;
    Some(Color {
        kind: ColorKind::Theme(theme),
        tint: sign * (pct / 100.0).min(1.0),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn text(r: &Run) -> &str {
        match &r.piece {
            Piece::Text(t) => t,
            _ => "",
        }
    }

    #[test]
    fn sections_fields_and_formats() {
        let h = HeaderFooterText::parse(
            "&L&A&C&\"Arial,Bold\"&14Título &&&R&F&CPágina &P+1 de &N\nfim&Bx",
        );
        assert_eq!(h.left.len(), 1);
        assert_eq!(h.left[0].piece, Piece::Field(Field::SheetName));
        assert_eq!(h.right[0].piece, Piece::Field(Field::FileName));
        let c = &h.center;
        assert_eq!(text(&c[0]), "Título &");
        assert_eq!(c[0].format.font.as_deref(), Some("Arial"));
        assert!(c[0].format.bold);
        assert_eq!(c[0].format.size, Some(14.0));
        // A second &C continues the centre section with fresh formatting.
        assert_eq!(text(&c[1]), "Página ");
        assert_eq!(c[1].format, Format::default());
        assert_eq!(c[2].piece, Piece::Field(Field::Page(1)));
        assert_eq!(c[4].piece, Piece::Field(Field::Pages(0)));
        assert_eq!(c[5].piece, Piece::LineBreak);
        assert_eq!(text(&c[6]), "fim");
        assert!(c[7].format.bold && !c[6].format.bold);
    }

    #[test]
    fn toggles_and_colours() {
        let h = HeaderFooterText::parse("&Usub &Ufim &E2&KFF0000red&K01-050dark&K12");
        let c = &h.center;
        assert_eq!(c[0].format.underline, Underline::Single);
        assert_eq!(c[1].format.underline, Underline::None);
        assert_eq!(c[2].format.underline, Underline::Double);
        assert_eq!(
            c[3].format.color.as_ref().map(|c| c.kind),
            Some(ColorKind::Argb([255, 255, 0, 0]))
        );
        let dark = c[4].format.color.as_ref().unwrap();
        assert_eq!((dark.kind, dark.tint), (ColorKind::Theme(1), -0.5));
        // `&K12` is too short: dropped, its digits stay text.
        assert_eq!(text(&c[5]), "12");
    }

    #[test]
    fn malformed_input_does_not_panic() {
        for s in ["&", "&\"Arial", "&K", "&P+", "&999999", "\n\n", "&L&C&R"] {
            let _ = HeaderFooterText::parse(s);
        }
        assert!(HeaderFooterText::parse("&L&C&R").is_empty());
        assert_eq!(HeaderFooterText::parse("&999x").center[0].format.size, None);
    }
}
