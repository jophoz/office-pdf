//! Splitting a sheet into printed pages: paper, orientation, margins,
//! scale or fit to page, manual breaks, page order and centring. Print
//! titles, headers and footers and several print areas are roadmap X5.

use xlsx::sheet::{Orientation, PageOrder, PageSetup, SheetData};
use xlsx::{CellRange, CellRef};

/// Paper sizes in points, as Excel's PDFs give them (A4 is 595.32 × 841.92:
/// whole 600 dpi pixels).
pub fn paper_points(size: u32) -> Option<(f32, f32)> {
    let mm = |w: f32, h: f32| {
        let px = |v: f32| (v / 25.4 * 600.0).round() * 0.12;
        (px(w), px(h))
    };
    Some(match size {
        1 => (612.0, 792.0),   // Letter
        5 => (612.0, 1008.0),  // Legal
        8 => mm(297.0, 420.0), // A3
        9 => mm(210.0, 297.0), // A4
        11 => mm(148.0, 210.0),
        13 => mm(182.0, 257.0), // B5 (JIS)
        _ => return None,
    })
}

/// The paper of a sheet without `paperSize`: the default printer's, A4 on
/// the machine that made the references.
pub const DEFAULT_PAPER: u32 = 9;

/// Where the grid starts inside the margins: Excel draws it 4 printer
/// pixels (0.48 pt) right of and below the margin corner (xlsx/probe-cells).
pub const GRID_INSET: f32 = 0.48;

#[derive(Clone, Debug, PartialEq)]
pub struct Page {
    /// Rows and columns on the page, inclusive.
    pub range: CellRange,
    pub width: f32,
    pub height: f32,
    /// The grid's top-left corner on the page, PDF space (y up).
    pub origin: (f32, f32),
    /// Grid units to page units.
    pub scale: f32,
}

/// Column widths and row heights of the print range, in points unscaled.
pub struct Sizes<'a> {
    pub first_col: u32,
    pub first_row: u32,
    pub cols: &'a [f32],
    pub rows: &'a [f32],
}

/// The sheet's pages, in print order.
pub fn paginate(sheet: &SheetData, sizes: &Sizes) -> Vec<Page> {
    let setup = &sheet.page_setup;
    let (mut w, mut h) = setup
        .paper_size
        .and_then(paper_points)
        .or_else(|| paper_points(DEFAULT_PAPER))
        .unwrap_or((595.32, 841.92));
    if setup.orientation == Orientation::Landscape {
        (w, h) = (h, w);
    }
    let m = &sheet.margins;
    let inch = |v: f64| v as f32 * 72.0;
    let (left, top) = (inch(m.left), inch(m.top));
    let avail_w = (w - left - inch(m.right) - GRID_INSET).max(1.0);
    let avail_h = (h - top - inch(m.bottom) - GRID_INSET).max(1.0);

    let total_w: f32 = sizes.cols.iter().sum();
    let total_h: f32 = sizes.rows.iter().sum();
    let scale = page_scale(setup, total_w, total_h, avail_w, avail_h);

    let col_breaks: Vec<u32> = sheet.col_breaks.iter().map(|b| b.id).collect();
    let row_breaks: Vec<u32> = sheet.row_breaks.iter().map(|b| b.id).collect();
    let col_chunks = chunks(sizes.cols, sizes.first_col, avail_w / scale, &col_breaks);
    let row_chunks = chunks(sizes.rows, sizes.first_row, avail_h / scale, &row_breaks);

    let mut order = Vec::new();
    match setup.page_order {
        PageOrder::DownThenOver => {
            for c in &col_chunks {
                for r in &row_chunks {
                    order.push((r.clone(), c.clone()));
                }
            }
        }
        PageOrder::OverThenDown => {
            for r in &row_chunks {
                for c in &col_chunks {
                    order.push((r.clone(), c.clone()));
                }
            }
        }
    }
    let span = |v: &[f32], first: u32, r: &std::ops::RangeInclusive<u32>| -> f32 {
        v[(r.start() - first) as usize..=(r.end() - first) as usize]
            .iter()
            .sum()
    };
    order
        .into_iter()
        .map(|(rows, cols)| {
            let mut x = left + GRID_INSET;
            let mut y = h - top - GRID_INSET;
            if sheet.print_options.horizontal_centered {
                x += (avail_w - span(sizes.cols, sizes.first_col, &cols) * scale).max(0.0) / 2.0;
            }
            if sheet.print_options.vertical_centered {
                y -= (avail_h - span(sizes.rows, sizes.first_row, &rows) * scale).max(0.0) / 2.0;
            }
            Page {
                range: CellRange {
                    first: CellRef::new(*rows.start(), *cols.start()),
                    last: CellRef::new(*rows.end(), *cols.end()),
                },
                width: w,
                height: h,
                origin: (x, y),
                scale,
            }
        })
        .collect()
}

/// `scale` percent, or with fit to page the largest scale up to 100 % that
/// fits the range in `fitToWidth` × `fitToHeight` pages (0: no limit).
fn page_scale(setup: &PageSetup, total_w: f32, total_h: f32, avail_w: f32, avail_h: f32) -> f32 {
    if !setup.fit_to_page {
        return setup.scale as f32 / 100.0;
    }
    let mut s: f32 = 1.0;
    if setup.fit_to_width > 0 && total_w > 0.0 {
        s = s.min(avail_w * setup.fit_to_width as f32 / total_w);
    }
    if setup.fit_to_height > 0 && total_h > 0.0 {
        s = s.min(avail_h * setup.fit_to_height as f32 / total_h);
    }
    s.max(0.1)
}

/// Consecutive runs of `sizes` (indexes from `first`) that fit in `room`,
/// a new run at each break; at least one item per run.
fn chunks(
    sizes: &[f32],
    first: u32,
    room: f32,
    breaks: &[u32],
) -> Vec<std::ops::RangeInclusive<u32>> {
    let mut out = Vec::new();
    let mut start = 0usize;
    let mut used = 0.0;
    for (i, &s) in sizes.iter().enumerate() {
        let index = first + i as u32;
        let forced = i > start && breaks.contains(&index);
        if i > start && (forced || used + s > room + 0.01) {
            out.push(first + start as u32..=index - 1);
            start = i;
            used = 0.0;
        }
        used += s;
    }
    if !sizes.is_empty() {
        out.push(first + start as u32..=first + sizes.len() as u32 - 1);
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a4_is_whole_printer_pixels() {
        assert_eq!(paper_points(9), Some((595.32, 841.92)));
    }

    #[test]
    fn chunks_fill_pages_and_honour_breaks() {
        let s = [10.0, 10.0, 10.0, 10.0, 25.0];
        assert_eq!(chunks(&s, 3, 20.0, &[]), [3..=4, 5..=6, 7..=7]);
        assert_eq!(chunks(&s, 0, 100.0, &[2]), [0..=1, 2..=4]);
        assert_eq!(
            chunks(&[], 0, 10.0, &[]),
            Vec::<std::ops::RangeInclusive<u32>>::new()
        );
    }
}
