//! Printed row and column headings (`printOptions/@headings`): the strip of
//! column letters over a page's cells and the strip of row numbers on their
//! left, repeated on every page. Measured in `xlsx/probe-headings` and
//! `xlsx/probe-headings-font` (docs/MEASUREMENTS.md, "Títulos de linha e
//! coluna").

use pdf_out::canvas::Content;
use text_layout::{Align, BreakRules, ParagraphStyle, Span, draw_paragraph, layout};

use crate::grid::{FontMetrics, PRINT_DPI};
use crate::page::{Page, Sizes};
use crate::render::{
    Fonts, LINE_PADDING, TextStyle, advance_grid, external_leading, italic_overhang, line_box,
    place_on_pixels, row_baseline, set_fill, text_pad,
};

const PX: f32 = 72.0 / PRINT_DPI;
/// The row numbers' strip has room for this many digits at the least.
const MIN_DIGITS: u32 = 3;
/// The lines between the headings, in printer pixels at any scale.
const LINE_PX: f32 = 8.0;
/// From the strip's top to the letters' external leading, in printer pixels
/// at any scale.
const TOP_PX: f32 = 4.0;

/// The headings' size at `scale` in page points: the width of the row
/// numbers and the height of the column letters. The width holds the digits
/// of the area's last row (0-based), the same on all its pages, between the
/// cells' text pads; the height is a line of the Normal font as printed, not
/// the scaled default row.
pub fn size(normal: &FontMetrics, scale: f32, last_row: u32) -> (f32, f32) {
    let digits = (last_row.saturating_add(1).ilog10() + 1).max(MIN_DIGITS);
    let digit = normal
        .with_size(normal.size * scale)
        .max_digit_width(PRINT_DPI) as f32
        * PX;
    let width = digits as f32 * digit + 2.0 * text_pad(normal, normal.size, scale) * scale;
    let line = normal.with_size(normal.size * scale).text_height(PRINT_DPI) as f32;
    (width, (line + LINE_PADDING) * PX)
}

/// A column's letters: A to Z, AA …
fn letters(col: u32) -> String {
    let mut out = Vec::new();
    let mut n = col + 1;
    while n > 0 {
        out.push(char::from(b'A' + ((n - 1) % 26) as u8));
        n = (n - 1) / 26;
    }
    out.iter().rev().collect()
}

/// Draw the headings of `page` in the Normal font `style`, the numbers
/// raised by their rows' `lift` ([`crate::render::lifted_rows`]). The cells go
/// over them: a border on the first cells' edge covers the headings' line.
pub(crate) fn draw(
    content: &mut Content,
    page: &Page,
    sizes: &Sizes,
    fonts: &Fonts,
    style: &TextStyle,
    normal: &FontMetrics,
    lift: impl Fn(u32) -> f32,
) {
    let (width, height) = page.headings;
    let Some(first) = page.blocks.first() else {
        return;
    };
    let s = page.scale;
    let px = PX / s;
    // Grid units, y down from the first cell's corner.
    let (ox, oy) = first.origin;
    let (width, height) = (width / s, height / s);
    content.save_state();
    content.transform([s, 0.0, 0.0, -s, ox, oy]);

    let half = LINE_PX / 2.0 * px;
    let line = LINE_PX * px;
    // Columns: (index, left, width), the titles' and the body's.
    let mut cols = Vec::new();
    for b in page.blocks.iter().filter(|b| b.origin.1 == oy) {
        let mut x = (b.origin.0 - ox) / s;
        for c in b.range.first.col..=b.range.last.col {
            let w = sizes.col(c);
            if w > 0.0 {
                cols.push((c, x, w));
            }
            x += w;
        }
    }
    let mut rows = Vec::new();
    for b in page.blocks.iter().filter(|b| b.origin.0 == ox) {
        let mut y = (oy - b.origin.1) / s;
        for r in b.range.first.row..=b.range.last.row {
            let h = sizes.row(r);
            if h > 0.0 {
                rows.push((r, y, h));
            }
            y += h;
        }
    }
    let right = cols.last().map_or(0.0, |(_, x, w)| x + w);
    let bottom = rows.last().map_or(0.0, |(_, y, h)| y + h);

    set_fill(content, [0, 0, 0]);
    // Under the letters and right of the numbers, then between them.
    content.rect(-width, -half, width + right + half, line);
    content.rect(-half, -height, line, height + bottom + half);
    for (_, x, w) in &cols {
        content.rect(x + w - half, -height, line, height);
    }
    for (_, y, h) in &rows {
        content.rect(-width, y + h - half, width, line);
    }
    content.fill_nonzero();

    let (_, metrics) = fonts.get(&style.key);
    let pad = text_pad(metrics, style.size, s);
    let top = -height + TOP_PX * px + external_leading(metrics, style.size, s);
    let mut text = |text: &str, (x, y, w, h): (f32, f32, f32, f32), row: Option<u32>| {
        let spans: Vec<Span> = fonts
            .pieces(text, &style.key)
            .into_iter()
            .map(|(t, rescue)| {
                let font = fonts.face(&style.key, rescue);
                Span {
                    color: style.color,
                    letter_spacing: crate::grid::synthetic_bold_spacing(font),
                    advance_grid: Some(advance_grid(s)),
                    device_widths: fonts.device_widths(font, style.size * s),
                    overhang: italic_overhang(metrics, style.size, s),
                    line_box: line_box(metrics, style.size, style.nominal, s).0,
                    ..Span::new(t, font, style.size)
                }
            })
            .collect();
        let inner = (w - 2.0 * pad).max(0.0);
        let across = ParagraphStyle {
            align: Align::Center,
            breaks: BreakRules::Excel,
            ..ParagraphStyle::default()
        };
        let mut para = layout(&spans, inner, false, &across);
        place_on_pixels(&mut para, Align::Center, false, inner, px);
        let Some(baseline) = para.lines.first().map(|l| l.baseline) else {
            return;
        };
        // The letters hang from the top; the numbers sit at the row's
        // bottom, as its cells' text does.
        let top = match row {
            None => top,
            Some(r) => y + h - row_baseline(normal, 0.0, lift(r), s) - baseline,
        };
        content.save_state();
        content.rect(x + half, y + half, (w - line).max(0.0), (h - line).max(0.0));
        content.clip_nonzero();
        content.end_path();
        content.transform([1.0, 0.0, 0.0, -1.0, 0.0, 2.0 * top]);
        draw_paragraph(content, &para, &spans, x + pad, top);
        content.restore_state();
    };
    for &(r, y, h) in &rows {
        text(&(r + 1).to_string(), (-width, y, width, h), Some(r));
    }
    for &(c, x, w) in &cols {
        text(&letters(c), (x, -height, w, height), None);
    }
    content.restore_state();
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn column_letters() {
        assert_eq!(letters(0), "A");
        assert_eq!(letters(25), "Z");
        assert_eq!(letters(26), "AA");
        assert_eq!(letters(16383), "XFD");
    }

    #[test]
    fn the_width_holds_the_last_rows_digits() {
        // Arial 14 (`xlsx/probe-headings-font`): 237 px for three digits,
        // 170 at 70 %, and 65 more for a fourth.
        let arial = FontMetrics::arial(14.0);
        let px = |scale, row| (size(&arial, scale, row).0 / PX).round();
        assert_eq!(px(1.0, 0), 237.0);
        assert_eq!(px(1.0, 998), 237.0);
        assert_eq!(px(1.0, 999), 302.0);
        assert_eq!(px(0.7, 9), 170.0);
    }
}
