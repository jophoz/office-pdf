//! Splitting a print area into printed pages (roadmap X5): paper,
//! orientation, margins, scale or fit to page, manual breaks, page order,
//! centring and print titles. Measured in `xlsx/probe-pagination`
//! (docs/MEASUREMENTS.md, "Paginação").

use std::ops::RangeInclusive;

use xlsx::sheet::{Orientation, PageOrder, PageSetup, SheetData};
use xlsx::{CellRange, CellRef};

use crate::grid::PRINT_DPI;

const PX: f32 = 72.0 / PRINT_DPI;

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

/// A margin in points: Excel drops the fraction of a printer pixel
/// (0.3149" is 188.98 px and prints at 188; probe-header-footer).
pub fn margin_points(inches: f64) -> f32 {
    (inches * f64::from(PRINT_DPI)).trunc() as f32 * PX
}

/// The page size of a sheet in points, orientation applied.
pub fn paper_size(setup: &PageSetup) -> (f32, f32) {
    let (w, h) = setup
        .paper_size
        .and_then(paper_points)
        .or_else(|| paper_points(DEFAULT_PAPER))
        .unwrap_or((595.32, 841.92));
    match setup.orientation {
        Orientation::Landscape => (h, w),
        _ => (w, h),
    }
}

/// One rectangle of cells on a page: the body, or a print title.
#[derive(Clone, Debug, PartialEq)]
pub struct Block {
    /// Rows and columns, inclusive.
    pub range: CellRange,
    /// The block's top-left corner on the page, PDF space (y up).
    pub origin: (f32, f32),
}

#[derive(Clone, Debug, PartialEq)]
pub struct Page {
    pub width: f32,
    pub height: f32,
    /// Grid units to page units.
    pub scale: f32,
    /// The printed headings' room left of and above the blocks, in points:
    /// the row numbers' width and the column letters' height (0 without).
    pub headings: (f32, f32),
    /// The body last: title rows and columns first, when repeated.
    pub blocks: Vec<Block>,
}

impl Page {
    /// The cells the page is for (not its repeated titles).
    pub fn body(&self) -> Option<&Block> {
        self.blocks.last()
    }
}

/// Column widths and row heights in points at scale 1, for the columns
/// `first_col..` and rows `first_row..`: the print area, and the print
/// titles before it.
#[derive(Clone, Debug, Default)]
pub struct Sizes {
    pub first_col: u32,
    pub first_row: u32,
    pub cols: Vec<f32>,
    pub rows: Vec<f32>,
}

impl Sizes {
    pub fn col(&self, c: u32) -> f32 {
        self.cols
            .get(c.wrapping_sub(self.first_col) as usize)
            .copied()
            .unwrap_or(0.0)
    }

    pub fn row(&self, r: u32) -> f32 {
        self.rows
            .get(r.wrapping_sub(self.first_row) as usize)
            .copied()
            .unwrap_or(0.0)
    }

    fn cols_span(&self, r: &RangeInclusive<u32>) -> f32 {
        r.clone().map(|c| self.col(c)).sum()
    }

    fn rows_span(&self, r: &RangeInclusive<u32>) -> f32 {
        r.clone().map(|c| self.row(c)).sum()
    }

    /// The sizes as printed at `scale`, in grid units: Excel rounds each
    /// column and row to whole printer pixels after scaling (a 418 px
    /// column prints 293 px at 70 %, not 292.6).
    fn snapped(&self, scale: f32) -> Self {
        let snap = |v: &f32| (v / PX * scale).round() * PX / scale;
        Self {
            first_col: self.first_col,
            first_row: self.first_row,
            cols: self.cols.iter().map(snap).collect(),
            rows: self.rows.iter().map(snap).collect(),
        }
    }
}

/// Rows and columns printed on every page (`_xlnm.Print_Titles`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct Titles {
    pub rows: Option<(u32, u32)>,
    pub cols: Option<(u32, u32)>,
}

/// How a print area is laid out: the scale, the sizes as printed (grid
/// units) and the pages in print order.
#[derive(Clone, Debug)]
pub struct Layout {
    pub scale: f32,
    pub sizes: Sizes,
    pub pages: Vec<Page>,
}

/// Lay `area` out on pages. `sizes` must cover `area` and `titles`;
/// `headings` gives the printed headings' size in points at a scale. `None`
/// when it would take more than `max_pages` pages.
pub fn paginate(
    sheet: &SheetData,
    area: CellRange,
    titles: Titles,
    sizes: &Sizes,
    headings: impl Fn(f32) -> (f32, f32),
    max_pages: usize,
) -> Option<Layout> {
    let setup = &sheet.page_setup;
    let (w, h) = paper_size(setup);
    let m = &sheet.margins;
    let (left, top) = (margin_points(m.left), margin_points(m.top));
    let avail_w = (w - left - margin_points(m.right) - GRID_INSET).max(1.0);
    let avail_h = (h - top - margin_points(m.bottom) - GRID_INSET).max(1.0);

    let col_breaks: Vec<u32> = sheet.col_breaks.iter().map(|b| b.id).collect();
    let row_breaks: Vec<u32> = sheet.row_breaks.iter().map(|b| b.id).collect();
    let cols = area.first.col..=area.last.col;
    let rows = area.first.row..=area.last.row;
    // Titles repeat on pages that start past them.
    let title_cols = titles.cols.map(|(a, b)| a..=b);
    let title_rows = titles.rows.map(|(a, b)| a..=b);

    let split = |s: &Sizes, scale: f32| {
        let (hw, hh) = headings(scale);
        let tw = title_cols.as_ref().map_or(0.0, |t| s.cols_span(t));
        let th = title_rows.as_ref().map_or(0.0, |t| s.rows_span(t));
        let room = |avail: f32, title: f32, end: Option<u32>| {
            move |start: u32| {
                let repeated = end.is_some_and(|end| start > end);
                avail / scale - if repeated { title } else { 0.0 }
            }
        };
        let end = |t: &Option<RangeInclusive<u32>>| t.as_ref().map(|t| *t.end());
        (
            chunks(
                cols.clone(),
                |c| s.col(c),
                room((avail_w - hw).max(1.0), tw, end(&title_cols)),
                &col_breaks,
            ),
            chunks(
                rows.clone(),
                |r| s.row(r),
                room((avail_h - hh).max(1.0), th, end(&title_rows)),
                &row_breaks,
            ),
        )
    };

    let percent = if setup.fit_to_page {
        // The largest whole percent, up to 100, whose pages fit in
        // `fitToWidth` × `fitToHeight` (0: any number); 64 % where the
        // exact fit is 64.9 %.
        let total_w = sizes.cols_span(&cols);
        let total_h = sizes.rows_span(&rows);
        let mut s: f32 = 1.0;
        if setup.fit_to_width > 0 && total_w > 0.0 {
            s = s.min(avail_w * setup.fit_to_width as f32 / total_w);
        }
        if setup.fit_to_height > 0 && total_h > 0.0 {
            s = s.min(avail_h * setup.fit_to_height as f32 / total_h);
        }
        let mut p = ((s * 100.0 + 1e-3).floor() as u32).clamp(10, 100);
        while p > 10 {
            let (c, r) = split(&sizes.snapped(p as f32 / 100.0), p as f32 / 100.0);
            let fits = |n: usize, limit: u32| limit == 0 || n <= limit as usize;
            if fits(c.len(), setup.fit_to_width) && fits(r.len(), setup.fit_to_height) {
                break;
            }
            p -= 1;
        }
        p
    } else {
        setup.scale
    };
    let scale = percent as f32 / 100.0;
    let sizes = sizes.snapped(scale);
    let (hw, hh) = headings(scale);
    let (col_chunks, row_chunks) = split(&sizes, scale);
    // Counted before building: a huge print area makes billions of pages.
    if col_chunks.len().saturating_mul(row_chunks.len()) > max_pages {
        return None;
    }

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
    let pages = order
        .into_iter()
        .map(|(rows, cols)| {
            let tc = title_cols.clone().filter(|t| cols.start() > t.end());
            let tr = title_rows.clone().filter(|t| rows.start() > t.end());
            let tw = tc.as_ref().map_or(0.0, |t| sizes.cols_span(t)) * scale;
            let th = tr.as_ref().map_or(0.0, |t| sizes.rows_span(t)) * scale;
            // Centred, the grid sits in the middle of the space between the
            // margins, less the inset: 4 px up or left of the middle.
            let centred =
                |avail: f32, used: f32| ((avail + GRID_INSET - used) / 2.0 - GRID_INSET).max(0.0);
            let x = if sheet.print_options.horizontal_centered {
                left + centred(avail_w, hw + tw + sizes.cols_span(&cols) * scale)
            } else {
                left + GRID_INSET
            };
            let y = h
                - top
                - if sheet.print_options.vertical_centered {
                    centred(avail_h, hh + th + sizes.rows_span(&rows) * scale)
                } else {
                    GRID_INSET
                };
            let (x, y) = (x + hw, y - hh);
            let range = |r: &RangeInclusive<u32>, c: &RangeInclusive<u32>| CellRange {
                first: CellRef::new(*r.start(), *c.start()),
                last: CellRef::new(*r.end(), *c.end()),
            };
            let mut blocks = Vec::new();
            if let (Some(tr), Some(tc)) = (&tr, &tc) {
                blocks.push(Block {
                    range: range(tr, tc),
                    origin: (x, y),
                });
            }
            if let Some(tr) = &tr {
                blocks.push(Block {
                    range: range(tr, &cols),
                    origin: (x + tw, y),
                });
            }
            if let Some(tc) = &tc {
                blocks.push(Block {
                    range: range(&rows, tc),
                    origin: (x, y - th),
                });
            }
            blocks.push(Block {
                range: range(&rows, &cols),
                origin: (x + tw, y - th),
            });
            Page {
                width: w,
                height: h,
                scale,
                headings: (hw, hh),
                blocks,
            }
        })
        .collect();
    Some(Layout {
        scale,
        sizes,
        pages,
    })
}

/// Consecutive runs of `items` that fit in `room(first item of the run)`,
/// a new run at each break; at least one item per run.
fn chunks(
    items: RangeInclusive<u32>,
    size: impl Fn(u32) -> f32,
    room: impl Fn(u32) -> f32,
    breaks: &[u32],
) -> Vec<RangeInclusive<u32>> {
    let mut out = Vec::new();
    let (first, last) = (*items.start(), *items.end());
    if first > last {
        return out;
    }
    let mut start = first;
    let mut used = 0.0;
    for i in items {
        let s = size(i);
        let forced = i > start && breaks.contains(&i);
        if i > start && (forced || used + s > room(start) + 0.01) {
            out.push(start..=i - 1);
            start = i;
            used = 0.0;
        }
        used += s;
    }
    out.push(start..=last);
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
    fn margins_drop_partial_pixels() {
        assert!((margin_points(0.31496062) - 188.0 * PX).abs() < 1e-4);
        assert!((margin_points(0.5) - 36.0).abs() < 1e-4);
    }

    #[test]
    fn chunks_fill_pages_and_honour_breaks() {
        let s = [10.0, 10.0, 10.0, 10.0, 25.0];
        let size = |i: u32| s[(i % 5) as usize];
        assert_eq!(chunks(0..=4, size, |_| 20.0, &[]), [0..=1, 2..=3, 4..=4]);
        assert_eq!(chunks(0..=4, size, |_| 100.0, &[2]), [0..=1, 2..=4]);
        // Later runs lose room to repeated titles.
        assert_eq!(
            chunks(
                0..=4,
                size,
                |start| if start > 0 { 15.0 } else { 30.0 },
                &[]
            ),
            [0..=2, 3..=3, 4..=4]
        );
        assert!(chunks(RangeInclusive::new(3, 2), size, |_| 10.0, &[]).is_empty());
    }

    #[test]
    fn scaled_sizes_round_to_printer_pixels() {
        let sizes = Sizes {
            cols: vec![418.0 * PX],
            rows: vec![121.0 * PX],
            ..Sizes::default()
        };
        let s = sizes.snapped(0.7);
        assert!((s.cols[0] * 0.7 / PX - 293.0).abs() < 1e-3);
        assert!((s.rows[0] * 0.7 / PX - 85.0).abs() < 1e-3);
    }
}
