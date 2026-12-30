//! Tables (roadmap P6), as PowerPoint's PDF export draws them
//! (docs/MEASUREMENTS.md "Tabelas"); the style comes resolved from
//! [`pptx::table`]:
//!
//! - the table stands at its frame's top-left corner, its columns as wide
//!   as the grid says; a row is as tall as its `h` or as its tallest text
//!   plus the cell's top and bottom margins (7.2 pt left and right, 3.6 pt
//!   top and bottom unless `a:tcPr` says);
//! - the background (`a:tblPr` fill, else the style's `a:tblBg`) fills the
//!   whole table, then each cell its own rectangle, row by row;
//! - borders are lines along the grid: the inner vertical lines, the inner
//!   horizontal ones, then the left, right, top and bottom edges. Edges in a
//!   row with the same outline make one line; each line runs on by half the
//!   width of the widest line across its end, and where two outlines meet
//!   the wider one takes that half and the other stops there;
//! - diagonal borders go corner to corner after the grid, and the text
//!   after them, laid out as in a shape ([`crate::text`]) in the cell less
//!   its margins.

use office_fonts::fast_hash::FastSet;
use std::collections::HashSet;

use drawingml::ShapeGeometry;
use drawingml::text::{Anchor, TextBody};
use pptx::table::{PlacedCell, Resolved, Table};
use pptx::{Presentation, Slide};

use crate::paint::{Painter, Stroke};
use crate::place::Placement;
use crate::render::Colors;
use crate::text::{self, Env, FontKey, Fonts};

/// A cell's default margins: left, top, right, bottom (`marL` … in
/// `a:tcPr`: 0.1" and 0.05").
const DEFAULT_MARGINS: [f32; 4] = [7.2, 3.6, 7.2, 3.6];

/// A table with its style applied and each cell's text prepared.
pub(crate) struct Prepared<'t> {
    table: &'t Table,
    resolved: Resolved<'t>,
    /// One per drawn cell, in [`Resolved::cells`] order.
    texts: Vec<text::Prepared>,
}

/// The table on `slide`; None without rows or columns.
pub(crate) fn prepare<'t>(
    p: &Presentation,
    slide: &Slide,
    env: &Env,
    table: &'t Table,
) -> Option<Prepared<'t>> {
    let style = p.table_styles.get(table.style_id.as_deref());
    let resolved = table.resolve(style)?;
    let empty = TextBody::default();
    let texts = resolved
        .cells
        .iter()
        .map(|c| {
            let body = c.cell.text.as_ref().unwrap_or(&empty);
            let resolved = p.resolve_cell_text(slide, body, &c.text);
            let m = c.cell.props.margins;
            let insets = [m[0], m[2], m[1], m[3]];
            text::prepare(&resolved, env).in_cell(
                std::array::from_fn(|i| insets[i].unwrap_or(DEFAULT_MARGINS[i])),
                c.cell.props.anchor.unwrap_or(Anchor::Top),
                c.cell.props.vertical.as_deref(),
            )
        })
        .collect();
    Some(Prepared {
        table,
        resolved,
        texts,
    })
}

impl Prepared<'_> {
    /// The fonts and characters the cells draw with.
    pub fn collect(&self, keys: &mut HashSet<FontKey>, chars: &mut FastSet<char>) {
        for t in &self.texts {
            t.collect(keys, chars);
        }
    }
}

/// Where the grid lines fall on the slide (y down).
struct Grid {
    /// `cols + 1` positions, left to right.
    x: Vec<f64>,
    /// `rows + 1` positions, top to bottom.
    y: Vec<f64>,
}

impl Grid {
    fn cell(&self, c: &PlacedCell) -> Placement {
        let (x0, y0) = (self.x[c.col], self.y[c.row]);
        Placement {
            x: x0,
            y: y0,
            w: self.x[c.col + c.cols] - x0,
            h: self.y[c.row + c.rows] - y0,
            rotation: 0.0,
            flip_h: false,
            flip_v: false,
        }
    }
}

/// The grid of a table placed at `place`: rows grow to their text.
fn grid(t: &Prepared, fonts: &Fonts, place: &Placement) -> Grid {
    let mut x = vec![place.x];
    for w in &t.table.columns {
        x.push(x[x.len() - 1] + w);
    }
    let mut heights: Vec<f64> = t.table.rows.iter().map(|r| r.height).collect();
    let needed = |i: usize, c: &PlacedCell| {
        let text = &t.texts[i];
        let [l, top, r, bottom] = text.insets();
        let width = (x[c.col + c.cols] - x[c.col]) as f32 - l - r;
        f64::from(text::height(fonts, text, width.max(0.0)) + top + bottom)
    };
    // Cells of one row first, then those that span rows: what they lack
    // goes to their last row.
    for (i, c) in t.resolved.cells.iter().enumerate() {
        if c.rows == 1 {
            heights[c.row] = heights[c.row].max(needed(i, c));
        }
    }
    for (i, c) in t.resolved.cells.iter().enumerate() {
        if c.rows > 1 {
            let have: f64 = heights[c.row..c.row + c.rows].iter().sum();
            let lack = needed(i, c) - have;
            if lack > 0.0 {
                heights[c.row + c.rows - 1] += lack;
            }
        }
    }
    let mut y = vec![place.y];
    for h in heights {
        y.push(y[y.len() - 1] + h);
    }
    Grid { x, y }
}

/// The lines one grid line draws: `edges[i]` lies between `pos[i]` and
/// `pos[i + 1]`, and `ext[j]` is half the width of the widest line across
/// `pos[j]`. Returns each line's start, end and outline, along the slide's
/// axis.
fn runs(edges: &[Option<Stroke>], pos: &[f64], ext: &[f64]) -> Vec<(f64, f64, Stroke)> {
    let mut out = Vec::new();
    let mut i = 0;
    while i < edges.len() {
        let Some(stroke) = &edges[i] else {
            i += 1;
            continue;
        };
        let mut end = i + 1;
        while end < edges.len() && edges[end].as_ref() == Some(stroke) {
            end += 1;
        }
        // Where two outlines meet, the wider one (the first, when they are
        // as wide) runs on and the other stops.
        let start = match i.checked_sub(1).and_then(|p| edges[p].as_ref()) {
            Some(prev) if prev.width >= stroke.width => pos[i] + ext[i],
            _ => pos[i] - ext[i],
        };
        let stop = match edges.get(end).and_then(Option::as_ref) {
            Some(next) if next.width > stroke.width => pos[end] - ext[end],
            _ => pos[end] + ext[end],
        };
        out.push((start, stop, stroke.clone()));
        i = end;
    }
    out
}

/// Half the widest of `lines`.
fn half_widest<'a>(lines: impl Iterator<Item = &'a Option<Stroke>>) -> f64 {
    lines
        .flatten()
        .map(|s| f64::from(s.width.max(0.0)) / 2.0)
        .fold(0.0, f64::max)
}

/// Draw a prepared table placed at `place` (its frame).
pub(crate) fn draw(
    painter: &mut Painter,
    colors: &Colors,
    fonts: &Fonts,
    t: &Prepared,
    place: &Placement,
) {
    let r = &t.resolved;
    let g = grid(t, fonts, place);
    let (rows, cols) = (g.y.len() - 1, g.x.len() - 1);
    let page = painter.page_height;
    let rect = ShapeGeometry::default();

    if let Some(paint) = r.background.as_ref().and_then(|f| colors.table_fill(f)) {
        let whole = Placement {
            x: g.x[0],
            y: g.y[0],
            w: g.x[cols] - g.x[0],
            h: g.y[rows] - g.y[0],
            rotation: 0.0,
            flip_h: false,
            flip_v: false,
        };
        painter.shape(&whole, &rect, Some(&paint), None);
    }
    for c in &r.cells {
        if let Some(paint) = c.fill.as_ref().and_then(|f| colors.table_fill(f)) {
            painter.shape(&g.cell(c), &rect, Some(&paint), None);
        }
    }

    let stroke = |l: &Option<pptx::table::StyleLine>| l.as_ref().and_then(|l| colors.table_line(l));
    let horizontal: Vec<Vec<Option<Stroke>>> = r
        .horizontal
        .iter()
        .map(|line| line.iter().map(stroke).collect())
        .collect();
    let vertical: Vec<Vec<Option<Stroke>>> = r
        .vertical
        .iter()
        .map(|line| line.iter().map(stroke).collect())
        .collect();
    let draw_vertical = |painter: &mut Painter, c: usize| {
        let edges: Vec<Option<Stroke>> = vertical.iter().map(|row| row[c].clone()).collect();
        let ext: Vec<f64> = (0..=rows)
            .map(|j| {
                let left = c.checked_sub(1).map(|cc| &horizontal[j][cc]);
                half_widest(left.into_iter().chain(horizontal[j].get(c)))
            })
            .collect();
        for (y0, y1, s) in runs(&edges, &g.y, &ext) {
            painter.segment((g.x[c], page - y0), (g.x[c], page - y1), &s);
        }
    };
    let draw_horizontal = |painter: &mut Painter, row: usize| {
        let ext: Vec<f64> = (0..=cols)
            .map(|j| {
                let above = row.checked_sub(1).map(|rr| &vertical[rr][j]);
                half_widest(above.into_iter().chain(vertical.get(row).map(|v| &v[j])))
            })
            .collect();
        for (x0, x1, s) in runs(&horizontal[row], &g.x, &ext) {
            painter.segment((x0, page - g.y[row]), (x1, page - g.y[row]), &s);
        }
    };
    for c in 1..cols {
        draw_vertical(painter, c);
    }
    for row in 1..rows {
        draw_horizontal(painter, row);
    }
    draw_vertical(painter, 0);
    draw_vertical(painter, cols);
    draw_horizontal(painter, 0);
    draw_horizontal(painter, rows);

    for c in &r.cells {
        let cell = g.cell(c);
        let (x0, x1) = (cell.x, cell.x + cell.w);
        let (top, bottom) = (page - cell.y, page - cell.y - cell.h);
        if let Some(s) = stroke(&c.diagonals[0]) {
            painter.segment((x0, top), (x1, bottom), &s);
        }
        if let Some(s) = stroke(&c.diagonals[1]) {
            painter.segment((x0, bottom), (x1, top), &s);
        }
    }
    for (c, text) in r.cells.iter().zip(&t.texts) {
        let cell = g.cell(c);
        if cell.is_drawable() {
            text::draw(painter, fonts, text, &cell, &rect);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use drawingml::props::{LineCap, LineJoin};

    fn line(width: f32, rgb: [u8; 3]) -> Option<Stroke> {
        Some(Stroke {
            rgb,
            alpha: 1.0,
            width,
            dash: Vec::new(),
            cap: LineCap::Flat,
            join: LineJoin::Round,
            ..Stroke::default()
        })
    }

    fn ends(runs: &[(f64, f64, Stroke)]) -> Vec<(f64, f64, f32)> {
        runs.iter().map(|(a, b, s)| (*a, *b, s.width)).collect()
    }

    #[test]
    fn lines_join_as_exported() {
        // probe-tables slide 4, the vertical line at x = 240.75: nothing in
        // the merged header, white 1 pt down the merged cell, green 2.25 pt
        // in row 4, white again in row 5; a 3 pt line crosses at the top
        // and a 2 pt one at the bottom.
        let white = line(1.0, [255; 3]);
        let edges = [
            None,
            white.clone(),
            white.clone(),
            line(2.25, [0, 176, 80]),
            white,
        ];
        let pos = [40.0, 100.0, 160.0, 220.0, 280.0, 340.0];
        let ext = [0.5, 1.5, 0.5, 0.5, 0.5, 1.0];
        assert_eq!(
            ends(&runs(&edges, &pos, &ext)),
            [
                (98.5, 219.5, 1.0),
                (219.5, 280.5, 2.25),
                (280.5, 341.0, 1.0)
            ]
        );
        // The bottom edge: red 2 pt under the first column, white after;
        // the red one runs on.
        let edges = [
            line(2.0, [192, 0, 0]),
            line(1.0, [255; 3]),
            line(1.0, [255; 3]),
        ];
        let pos = [50.75, 240.75, 430.75, 620.75];
        assert_eq!(
            ends(&runs(&edges, &pos, &[0.5; 4])),
            [(50.25, 241.25, 2.0), (241.25, 621.25, 1.0)]
        );
        // Dark Style 1's first-column line: none in the corner cell, and no
        // line across its bottom end.
        let edges = [None, line(2.0, [255; 3]), line(2.0, [255; 3])];
        assert_eq!(
            ends(&runs(
                &edges,
                &[30.0, 70.0, 110.0, 150.0],
                &[0.0, 1.0, 0.0, 0.0]
            )),
            [(69.0, 150.0, 2.0)]
        );
        assert!(runs(&[None, None], &[0.0, 1.0, 2.0], &[0.0; 3]).is_empty());
    }

    #[test]
    fn widest_crossing_line() {
        assert_eq!(
            half_widest([line(1.0, [0; 3]), line(2.0, [0; 3]), None].iter()),
            1.0
        );
        assert_eq!(half_widest([None, None].iter()), 0.0);
    }
}
