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

use office_fonts::fast_hash::FastSet;
use std::collections::{HashMap, HashSet};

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
    match page_kind(hf, job_page) {
        "FIRST" => (hf.first_header.as_deref(), hf.first_footer.as_deref()),
        "EVEN" => (hf.even_header.as_deref(), hf.even_footer.as_deref()),
        _ => (hf.odd_header.as_deref(), hf.odd_footer.as_deref()),
    }
}

/// Which header a page prints, as the header pictures' names end:
/// `FIRST`, `EVEN` or nothing (odd).
fn page_kind(hf: &HeaderFooter, job_page: u32) -> &'static str {
    if hf.different_first && job_page == 1 {
        "FIRST"
    } else if hf.different_odd_even && job_page.is_multiple_of(2) {
        "EVEN"
    } else {
        ""
    }
}

/// A header or footer picture, embedded: its XObject and the size the
/// sheet gives it, in points.
#[derive(Clone, Debug)]
pub struct HeaderImage {
    pub name: String,
    pub width: f32,
    pub height: f32,
}

/// How a page's header pictures print: by section name (`CH`, `LFEVEN`…),
/// and the grid's stretch (columns, rows), which they follow.
pub struct Pictures<'a> {
    pub images: &'a HashMap<String, HeaderImage>,
    pub stretch: (f32, f32),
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

/// What a line of a section holds: text in one style, or a picture of a
/// size in points (typed in `style`, whose metrics place it).
#[derive(Clone, Debug)]
enum Item {
    Text(String, Style),
    Picture {
        name: String,
        w: f32,
        h: f32,
        style: Style,
    },
}

/// A section's lines of items, fields filled in and neighbours of one
/// style joined. An empty line keeps the style it was typed in. `picture`
/// is the section's `&G`, when it has one: XObject and size in points.
#[allow(clippy::too_many_arguments)]
fn lines(
    runs: &[Run],
    normal: &Normal,
    wb: &Workbook,
    scale: f32,
    page: &PageNumber,
    fields: &Fields,
    picture: Option<(&str, f32, f32)>,
) -> Vec<(Vec<Item>, Style)> {
    let mut out = Vec::new();
    let mut line: Vec<Item> = Vec::new();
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
            Piece::Field(Field::Picture) => {
                line_style = s.clone();
                if let Some((name, w, h)) = picture {
                    line.push(Item::Picture {
                        name: name.to_string(),
                        w,
                        h,
                        style: s,
                    });
                }
                continue;
            }
            Piece::Field(f) => field_text(*f, page, fields),
        };
        line_style = s.clone();
        if text.is_empty() {
            continue;
        }
        match line.last_mut() {
            Some(Item::Text(t, last)) if *last == s => t.push_str(&text),
            _ => line.push(Item::Text(text, s)),
        }
    }
    if !line.is_empty() || !out.is_empty() {
        out.push((line, line_style));
    }
    out
}

/// A style's metrics in printer pixels: ascent, descent, external leading.
fn style_metrics(s: &Style, fonts: &Fonts) -> (u32, u32, u32) {
    let m = fonts.get(&s.key).1.with_size(s.size);
    let (a, d) = m.ascent_descent(PRINT_DPI);
    (a, d, m.text_height(PRINT_DPI) - a - d)
}

/// How far below the baseline a picture's bottom sits, in printer pixels:
/// 8 above its style's descent line (`xlsx/probe-header-pictures`:
/// 17 px under Calibri 11, in the "Simples" and "Linhas" headers).
fn picture_drop(style: &Style, fonts: &Fonts) -> u32 {
    style_metrics(style, fonts).1.saturating_sub(8)
}

/// A line's metrics in printer pixels: ascent, descent, external leading.
/// A picture's bottom sits [`picture_drop`] below the baseline and its
/// style's descent and leading count; in a header the line rises the
/// picture's height above the baseline, in a footer only up to the
/// picture's top (`probe-header-pictures`, "Linhas": the line over the
/// footer's picture steps from its top).
fn metrics(line: &[Item], empty: &Style, place: Place, fonts: &Fonts) -> (u32, u32, u32) {
    if line.is_empty() {
        return style_metrics(empty, fonts);
    }
    line.iter()
        .map(|item| match item {
            Item::Text(_, s) => style_metrics(s, fonts),
            Item::Picture { h, style, .. } => {
                let (_, d, e) = style_metrics(style, fonts);
                let h = (h / PX).round() as u32;
                let a = match place {
                    Place::Header => h,
                    Place::Footer => h.saturating_sub(picture_drop(style, fonts)),
                };
                (a, d, e)
            }
        })
        .fold((0, 0, 0), |acc, m| {
            (acc.0.max(m.0), acc.1.max(m.1), acc.2.max(m.2))
        })
}

/// The deepest [`picture_drop`] of a line's pictures; `None` without one.
fn line_drop(line: &[Item], fonts: &Fonts) -> Option<u32> {
    line.iter()
        .filter_map(|item| match item {
            Item::Picture { style, .. } => Some(picture_drop(style, fonts)),
            Item::Text(..) => None,
        })
        .max()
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
    pictures: &Pictures,
) {
    let hf = &sheet.header_footer;
    let (header, footer) = select(hf, page.job_page);
    let kind = page_kind(hf, page.job_page);
    let scale = if hf.scale_with_doc { scale } else { 1.0 };
    // A picture prints in whole printer pixels, stretched like the grid
    // and scaled with the header (`probe-header-pictures`: 144 x 72 pt
    // prints 1253 x 605 px under Calibri 11, half that at 50 %).
    let snap = |v: f32, stretch: f32| (v * stretch * scale / PX).round().max(1.0) * PX;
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
            let section = format!(
                "{}{}{kind}",
                ["L", "C", "R"][usize::from(align)],
                if place == Place::Header { "H" } else { "F" }
            );
            let picture = pictures.images.get(&section).map(|p| {
                (
                    p.name.as_str(),
                    snap(p.width, pictures.stretch.0),
                    snap(p.height, pictures.stretch.1),
                )
            });
            let lines = lines(runs, normal, wb, scale, page, fields, picture);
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
    lines: &[(Vec<Item>, Style)],
    place: Place,
    margin: f32,
    align: u8,
    left: f32,
    right: f32,
    (page_w, page_h): (f32, f32),
    fonts: &Fonts,
) {
    let simple = lines.len() == 1 && lines[0].0.len() <= 1;
    let margin_px = (margin / PX).round() as i64;
    // A section of the picture alone puts it on the header or footer
    // margin, on the side margins or centred between them
    // (`xlsx/probe-header-pictures`, "Simples" and "Alta").
    if let [(line, _)] = lines
        && let [Item::Picture { name, w, h, .. }] = line.as_slice()
    {
        let x = match align {
            0 => left,
            1 => {
                let blank = ((page_w - right - left - w) / PX).round();
                left + (blank / 2.0).ceil() * PX
            }
            _ => page_w - right - w,
        };
        let y = match place {
            Place::Header => page_h - margin_px as f32 * PX - h,
            Place::Footer => margin_px as f32 * PX,
        };
        drawingml::draw_image(content, name, [x, y, *w, *h]);
        return;
    }
    let m: Vec<(u32, u32, u32)> = lines
        .iter()
        .map(|(l, empty)| metrics(l, empty, place, fonts))
        .collect();
    // Baselines in printer pixels from the page's top (header) or bottom
    // (footer) edge, top line first.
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
            // A picture on the last line puts its bottom on the margin.
            baselines[last] = margin_px
                + out
                + match line_drop(&lines[last].0, fonts) {
                    Some(drop) => i64::from(drop),
                    None => 7 + i64::from(m[last].1),
                };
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
        // The line's text laid out in one piece between its pictures.
        // Characters the font lacks go to their rescue faces.
        let mut segments: Vec<Segment> = Vec::new();
        let mut text: Vec<(&str, &Style, Option<usize>)> = Vec::new();
        for item in line {
            match item {
                Item::Text(t, s) => text.extend(
                    fonts
                        .pieces(t, &s.key)
                        .into_iter()
                        .map(|(piece, r)| (piece, s, r)),
                ),
                Item::Picture { name, w, h, style } => {
                    if !text.is_empty() {
                        segments.push(text_segment(std::mem::take(&mut text), fonts));
                    }
                    segments.push(Segment::Picture {
                        name,
                        w: *w,
                        h: *h,
                        drop: picture_drop(style, fonts) as f32 * PX,
                    });
                }
            }
        }
        if !text.is_empty() {
            segments.push(text_segment(text, fonts));
        }
        let width: f32 = segments.iter().map(Segment::width).sum();
        // A simple section (one line in one format) sits 8 pixels inside
        // the margins; one of several lines or formats on them, its lines
        // centred on the exact middle (`xlsx/probe-header-footer`, sheets
        // "Fontes", "Linhas" and "Lados"; docs/MEASUREMENTS.md "Cabeçalho e
        // rodapé").
        let inset = if simple { 8.0 * PX } else { 0.0 };
        let mut x = match align {
            0 => left + inset,
            1 if !simple => (left + page_w - right - width) / 2.0,
            // Simple: centred in whole printer pixels, the half pixel
            // rounded up, then 4 pixels left.
            1 => {
                let blank = ((page_w - right - left - width) / PX).round();
                left + ((blank / 2.0).ceil() - HEADER_CENTER_SHIFT_PX) * PX
            }
            _ => page_w - right - inset - width,
        };
        for segment in &segments {
            match segment {
                Segment::Text { cut, spans, para } => {
                    if let Some(l) = para.lines.first() {
                        draw_paragraph(content, para, spans, x, y + l.baseline);
                        for frag in &l.fragments {
                            let s = cut[frag.span].1;
                            decorate(content, s, fonts, x + frag.x, y, frag.width);
                        }
                    }
                }
                Segment::Picture { name, w, h, drop } => {
                    drawingml::draw_image(content, name, [x, y - drop, *w, *h]);
                }
            }
            x += segment.width();
        }
    }
}

/// A piece of a line, ready to draw: laid-out text or a picture.
enum Segment<'a> {
    Text {
        cut: Vec<(&'a str, &'a Style, Option<usize>)>,
        spans: Vec<Span<'a>>,
        para: text_layout::Paragraph,
    },
    Picture {
        name: &'a str,
        w: f32,
        h: f32,
        /// The bottom's distance below the baseline, points.
        drop: f32,
    },
}

impl Segment<'_> {
    fn width(&self) -> f32 {
        match self {
            Segment::Text { para, .. } => para.lines.first().map_or(0.0, |l| l.width),
            Segment::Picture { w, .. } => *w,
        }
    }
}

/// Text of a line, laid out.
fn text_segment<'a>(
    cut: Vec<(&'a str, &'a Style, Option<usize>)>,
    fonts: &'a Fonts,
) -> Segment<'a> {
    let spans: Vec<Span> = cut
        .iter()
        .map(|&(t, s, r)| text_span(t, s, r, fonts))
        .collect();
    let para = layout(&spans, f32::MAX, false, &ParagraphStyle::default());
    Segment::Text { cut, spans, para }
}

/// A run of header text as the layout takes it, in face `rescue` of its
/// font (the font itself when `None`).
fn text_span<'a>(text: &'a str, s: &Style, rescue: Option<usize>, fonts: &'a Fonts) -> Span<'a> {
    Span {
        text,
        font: fonts.face(&s.key, rescue),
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
        device_widths: fonts.device_widths(fonts.face(&s.key, rescue), s.size),
        hidden: false,
        overhang: crate::render::italic_overhang(&fonts.get(&s.key).1, s.size, 1.0),
        inked: false,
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
    chars: &mut FastSet<char>,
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

    #[test]
    fn pictures_follow_the_header_a_page_prints() {
        let hf = HeaderFooter {
            different_first: true,
            different_odd_even: true,
            ..HeaderFooter::default()
        };
        assert_eq!(page_kind(&hf, 1), "FIRST");
        assert_eq!(page_kind(&hf, 2), "EVEN");
        assert_eq!(page_kind(&hf, 3), "");
        assert_eq!(page_kind(&HeaderFooter::default(), 2), "");
    }
}
