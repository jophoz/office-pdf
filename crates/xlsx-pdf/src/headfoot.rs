//! Printing headers and footers (roadmap X5), as measured in
//! `xlsx/probe-header-footer` (docs/MEASUREMENTS.md, "Cabeçalho e rodapé").
//!
//! The left and right sections start 8 printer pixels inside the margins
//! (or 0.75" from the paper's edges when `alignWithMargins` is off); the
//! centre one is centred between the margins. Excel has two layouts: a
//! section of one line in one format puts its baseline 8 px + external
//! leading + ascent below the header margin (a footer: 15 px + descent
//! above the footer margin); a section with several lines or formats sits
//! 8 px further out. Lines step by the font's default row height (text
//! height + 8 px). Sizes scale with the sheet unless `scaleWithDoc` is off;
//! the offsets do not.

use std::collections::HashSet;

use pdf_out::canvas::Content;
use text_layout::{LineBox, ParagraphStyle, Span, draw_paragraph, layout};
use xlsx::headfoot::{Field, Format, HeaderFooterText, Piece, Run};
use xlsx::numfmt::{self, Locale};
use xlsx::sheet::{HeaderFooter, SheetData};
use xlsx::styles::Underline;
use xlsx::{CellValue, Workbook};

use crate::color::{self, Role};
use crate::grid::PRINT_DPI;
use crate::page::margin_points;
use crate::render::{FontKey, Fonts, set_fill};

const PX: f32 = 72.0 / PRINT_DPI;
/// A centred section sits this many printer pixels left of the middle
/// between the margins (cells: [`crate::render`]'s `CENTER_SHIFT_PX`, to
/// the right).
const HEADER_CENTER_SHIFT_PX: f32 = 4.0;

/// The side margin of headers and footers not aligned with the page
/// margins: 0.75" (probe-header-footer, "Pagina").
const UNALIGNED_MARGIN: f32 = 54.0;

/// Where a page stands in the print job, for the fields and for choosing
/// the first, odd or even header.
pub struct PageNumber<'a> {
    /// 1-based, across the whole job.
    pub job_page: u32,
    pub job_pages: u32,
    /// What `&P` shows: the sheet's first page number plus the page's index
    /// in the sheet, or the job page.
    pub number: i32,
    pub sheet_name: &'a str,
}

/// What the fields show besides page numbers and the sheet's name.
pub struct Fields<'a> {
    pub file_name: Option<&'a str>,
    pub file_path: Option<&'a str>,
    /// Already formatted, in the locale's short date and time.
    pub date: Option<String>,
    pub time: Option<String>,
}

impl<'a> Fields<'a> {
    /// `now` as an Excel serial date (local time), formatted with the
    /// locale's short date (built-in 14) and time (20).
    pub fn new(
        file_name: Option<&'a str>,
        file_path: Option<&'a str>,
        now: Option<f64>,
        locale: &Locale,
    ) -> Self {
        let fmt = |code: &str| {
            now.map(|n| numfmt::format_value(&CellValue::Number(n), code, false, locale).plain())
        };
        Self {
            file_name,
            file_path,
            date: fmt(locale.builtin_dates[0]),
            time: fmt(locale.builtin_dates[6]),
        }
    }
}

/// The header and footer a page prints: the first page's when the sheet
/// has one and this is the job's first page (a sheet later in the job uses
/// its odd header there: probe-header-footer, "Segunda"), the even page's
/// on even job pages, else the odd one.
pub fn select(hf: &HeaderFooter, job_page: u32) -> (Option<&str>, Option<&str>) {
    if hf.different_first && job_page == 1 {
        (hf.first_header.as_deref(), hf.first_footer.as_deref())
    } else if hf.different_odd_even && job_page.is_multiple_of(2) {
        (hf.even_header.as_deref(), hf.even_footer.as_deref())
    } else {
        (hf.odd_header.as_deref(), hf.odd_footer.as_deref())
    }
}

/// The Normal font, which unformatted header text uses.
pub struct Normal<'a> {
    pub name: &'a str,
    pub size: f32,
}

#[derive(Clone, Debug, PartialEq)]
struct Style {
    key: FontKey,
    /// Points on the page.
    size: f32,
    color: [u8; 3],
    underline: Underline,
    strike: bool,
}

fn style(f: &Format, normal: &Normal, wb: &Workbook, scale: f32) -> Style {
    let size = f.size.unwrap_or(normal.size) * scale;
    Style {
        key: FontKey {
            name: f.font.clone().unwrap_or_else(|| normal.name.to_string()),
            bold: f.bold,
            italic: f.italic,
        },
        size: (size * PRINT_DPI / 72.0).round().max(1.0) * PX,
        color: color::resolve(f.color.as_ref(), Role::Foreground, &wb.styles, &wb.theme),
        underline: f.underline,
        strike: f.strike,
    }
}

fn field_text(field: Field, page: &PageNumber, fields: &Fields) -> String {
    match field {
        Field::Page(n) => (page.number + n).to_string(),
        Field::Pages(n) => (page.job_pages as i32 + n).to_string(),
        Field::Date => fields.date.clone().unwrap_or_default(),
        Field::Time => fields.time.clone().unwrap_or_default(),
        Field::SheetName => page.sheet_name.to_string(),
        Field::FileName => fields.file_name.unwrap_or_default().to_string(),
        Field::FilePath => fields.file_path.unwrap_or_default().to_string(),
        Field::Picture => String::new(),
    }
}

/// A section's lines of (text, style), fields filled in and neighbours of
/// one style joined. An empty line keeps the style it was typed in.
fn lines(
    runs: &[Run],
    normal: &Normal,
    wb: &Workbook,
    scale: f32,
    page: &PageNumber,
    fields: &Fields,
) -> Vec<(Vec<(String, Style)>, Style)> {
    let mut out = Vec::new();
    let mut line: Vec<(String, Style)> = Vec::new();
    let mut line_style = style(&Format::default(), normal, wb, scale);
    for run in runs {
        let s = style(&run.format, normal, wb, scale);
        let text = match &run.piece {
            Piece::LineBreak => {
                out.push((std::mem::take(&mut line), s.clone()));
                line_style = s;
                continue;
            }
            Piece::Text(t) => t.clone(),
            Piece::Field(f) => field_text(*f, page, fields),
        };
        line_style = s.clone();
        if text.is_empty() {
            continue;
        }
        match line.last_mut() {
            Some((t, last)) if *last == s => t.push_str(&text),
            _ => line.push((text, s)),
        }
    }
    if !line.is_empty() || !out.is_empty() {
        out.push((line, line_style));
    }
    out
}

/// A line's metrics in printer pixels: ascent, descent, external leading.
fn metrics(line: &[(String, Style)], empty: &Style, fonts: &Fonts) -> (u32, u32, u32) {
    let one = |s: &Style| {
        let m = fonts.get(&s.key).1.with_size(s.size);
        let (a, d) = m.ascent_descent(PRINT_DPI);
        (a, d, m.text_height(PRINT_DPI) - a - d)
    };
    if line.is_empty() {
        return one(empty);
    }
    line.iter().map(|(_, s)| one(s)).fold((0, 0, 0), |acc, m| {
        (acc.0.max(m.0), acc.1.max(m.1), acc.2.max(m.2))
    })
}

#[derive(Clone, Copy, PartialEq)]
enum Place {
    Header,
    Footer,
}

/// Draw a page's header and footer in PDF space.
#[allow(clippy::too_many_arguments)]
pub(crate) fn draw(
    content: &mut Content,
    sheet: &SheetData,
    size: (f32, f32),
    scale: f32,
    page: &PageNumber,
    fields: &Fields,
    normal: &Normal,
    fonts: &Fonts,
    wb: &Workbook,
) {
    let hf = &sheet.header_footer;
    let (header, footer) = select(hf, page.job_page);
    let scale = if hf.scale_with_doc { scale } else { 1.0 };
    let m = &sheet.margins;
    let (left, right) = if hf.align_with_margins {
        (margin_points(m.left), margin_points(m.right))
    } else {
        (UNALIGNED_MARGIN, UNALIGNED_MARGIN)
    };
    for (text, place, margin) in [
        (header, Place::Header, margin_points(m.header)),
        (footer, Place::Footer, margin_points(m.footer)),
    ] {
        let Some(text) = text else { continue };
        let parsed = HeaderFooterText::parse(text);
        for (runs, align) in [(&parsed.left, 0), (&parsed.center, 1), (&parsed.right, 2)] {
            let lines = lines(runs, normal, wb, scale, page, fields);
            if lines.is_empty() {
                continue;
            }
            draw_section(
                content, &lines, place, margin, align, left, right, size, fonts,
            );
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn draw_section(
    content: &mut Content,
    lines: &[(Vec<(String, Style)>, Style)],
    place: Place,
    margin: f32,
    align: u8,
    left: f32,
    right: f32,
    (page_w, page_h): (f32, f32),
    fonts: &Fonts,
) {
    let simple = lines.len() == 1 && lines[0].0.len() <= 1;
    let m: Vec<(u32, u32, u32)> = lines
        .iter()
        .map(|(l, empty)| metrics(l, empty, fonts))
        .collect();
    // Baselines in printer pixels from the page's top (header) or bottom
    // (footer) edge, top line first.
    let margin_px = (margin / PX).round() as i64;
    let out = if simple { 8 } else { 0 };
    let mut baselines = vec![0i64; lines.len()];
    match place {
        Place::Header => {
            let (a, _, e) = m[0];
            baselines[0] = margin_px + out + i64::from(e + a);
            for k in 1..lines.len() {
                let (a, _, e) = m[k];
                baselines[k] = baselines[k - 1] + i64::from(m[k - 1].1 + e + 8 + a);
            }
        }
        Place::Footer => {
            let last = lines.len() - 1;
            baselines[last] = margin_px + out + 7 + i64::from(m[last].1);
            for k in (0..last).rev() {
                let (a, _, e) = m[k + 1];
                baselines[k] = baselines[k + 1] + i64::from(a + e + 8 + m[k].1);
            }
        }
    }
    for ((line, _), baseline) in lines.iter().zip(baselines) {
        if line.is_empty() {
            continue;
        }
        let y = match place {
            Place::Header => page_h - baseline as f32 * PX,
            Place::Footer => baseline as f32 * PX,
        };
        // Characters the font lacks go to their rescue faces.
        let cut: Vec<(&str, &Style, Option<usize>)> = line
            .iter()
            .flat_map(|(t, s)| {
                fonts
                    .pieces(t, &s.key)
                    .into_iter()
                    .map(move |(piece, r)| (piece, s, r))
            })
            .collect();
        let spans: Vec<Span> = cut
            .iter()
            .map(|&(t, s, r)| Span {
                text: t,
                font: fonts.face(&s.key, r),
                size: s.size,
                color: s.color,
                line_box: LineBox {
                    ascent: s.size,
                    descent: 0.0,
                },
                kern: false,
                letter_spacing: crate::grid::synthetic_bold_spacing(&fonts.get(&s.key).0),
                rise: 0.0,
                advance_grid: Some(crate::render::advance_grid(1.0)),
                face_box: None,
                device_widths: fonts.device_widths(fonts.face(&s.key, r), s.size),
                hidden: false,
                overhang: crate::render::italic_overhang(&fonts.get(&s.key).1, s.size, 1.0),
            })
            .collect();
        let para = layout(&spans, f32::MAX, false, &ParagraphStyle::default());
        let Some(l) = para.lines.first() else {
            continue;
        };
        // A simple section (one line in one format) sits 8 pixels inside
        // the margins; one of several lines or formats on them, its lines
        // centred on the exact middle (`xlsx/probe-header-footer`, sheets
        // "Fontes", "Linhas" and "Lados"; docs/MEASUREMENTS.md "Cabeçalho e
        // rodapé").
        let inset = if simple { 8.0 * PX } else { 0.0 };
        let x = match align {
            0 => left + inset,
            1 if !simple => (left + page_w - right - l.width) / 2.0,
            // Simple: centred in whole printer pixels, the half pixel
            // rounded up, then 4 pixels left.
            1 => {
                let blank = ((page_w - right - left - l.width) / PX).round();
                left + ((blank / 2.0).ceil() - HEADER_CENTER_SHIFT_PX) * PX
            }
            _ => page_w - right - inset - l.width,
        };
        draw_paragraph(content, &para, &spans, x, y + l.baseline);
        for frag in &l.fragments {
            let s = cut[frag.span].1;
            decorate(content, s, fonts, x + frag.x, y, frag.width);
        }
    }
}

/// Underline and strikethrough from the font's metrics, PDF space.
fn decorate(content: &mut Content, s: &Style, fonts: &Fonts, x: f32, baseline: f32, w: f32) {
    if s.underline == Underline::None && !s.strike {
        return;
    }
    let font = &fonts.get(&s.key).0;
    let round = |v: f32| ((v / PX).round().max(1.0)) * PX;
    set_fill(content, s.color);
    let (pos, thick) = font.underline.map_or((0.065, 0.022), |(p, t, _)| (p, t));
    let (pos, thick) = (round(pos * s.size), round(thick * s.size));
    match s.underline {
        Underline::None => {}
        Underline::Single | Underline::SingleAccounting => {
            content.rect(x, baseline - pos - thick, w, thick);
        }
        Underline::Double | Underline::DoubleAccounting => {
            content.rect(x, baseline - pos - thick, w, thick);
            content.rect(x, baseline - pos - 3.0 * thick, w, thick);
        }
    }
    if s.strike {
        let (pos, size) = font.strikeout.unwrap_or((0.26, 0.05));
        let (pos, size) = (round(pos * s.size), round(size * s.size));
        content.rect(x, baseline + pos - size, w, size);
    }
    content.fill_nonzero();
}

/// The faces and characters a sheet's headers and footers may draw.
pub(crate) fn collect(
    sheet: &SheetData,
    normal: &Normal,
    extra_chars: &str,
    keys: &mut HashSet<FontKey>,
    chars: &mut HashSet<char>,
) {
    let hf = &sheet.header_footer;
    let texts = [
        &hf.odd_header,
        &hf.odd_footer,
        &hf.even_header,
        &hf.even_footer,
        &hf.first_header,
        &hf.first_footer,
    ];
    for text in texts.into_iter().flatten() {
        let parsed = HeaderFooterText::parse(text);
        for run in parsed
            .left
            .iter()
            .chain(&parsed.center)
            .chain(&parsed.right)
        {
            keys.insert(FontKey {
                name: run
                    .format
                    .font
                    .clone()
                    .unwrap_or_else(|| normal.name.to_string()),
                bold: run.format.bold,
                italic: run.format.italic,
            });
            match &run.piece {
                Piece::Text(t) => chars.extend(t.chars()),
                Piece::Field(_) => {
                    chars.extend("0123456789-/:. ".chars());
                    chars.extend(extra_chars.chars());
                }
                Piece::LineBreak => {}
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn first_odd_and_even() {
        let hf = HeaderFooter {
            odd_header: Some("odd".into()),
            even_header: Some("even".into()),
            first_header: Some("first".into()),
            different_first: true,
            different_odd_even: true,
            ..HeaderFooter::default()
        };
        assert_eq!(select(&hf, 1).0, Some("first"));
        assert_eq!(select(&hf, 2).0, Some("even"));
        assert_eq!(select(&hf, 3).0, Some("odd"));
        let plain = HeaderFooter {
            odd_header: Some("odd".into()),
            ..HeaderFooter::default()
        };
        assert_eq!(select(&plain, 2).0, Some("odd"));
    }
}
