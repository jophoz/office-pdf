//! Tables: the formats a table style gives a table's cells, laid under the
//! cells' own, so the drawing reads one format per cell (conditional
//! formats go over the result).
//!
//! Each element of the style (whole table, stripes, first and last
//! column, header and total rows, their corner cells) formats its cells,
//! the later over the earlier in that order; its `left`/`right`/`top`/
//! `bottom` edges go round each of its areas and `vertical`/`horizontal`
//! between the cells inside. What a cell sets itself wins: a font
//! property that differs from the Normal style's, a fill, an edge (its
//! own or its neighbour's on the same line) (`xlsx/probe-tables`).

use std::borrow::Cow;
use std::collections::HashMap;

use xlsx::conditional::Dxf;
use xlsx::sheet::SheetData;
use xlsx::styles::{Border, BorderStyle, Color, Edge, Fill, Font, Pattern, Underline, Xf};
use xlsx::table::{Table, TableElement, TableStyle, TableStyleInfo};
use xlsx::{Cell, CellRef, CellValue, Styles, Workbook};

use crate::conditional::base_style;

/// What the table style gives one cell.
#[derive(Clone, Debug, Default, PartialEq)]
struct Format {
    bold: Option<bool>,
    italic: Option<bool>,
    strike: Option<bool>,
    underline: Option<Underline>,
    color: Option<Color>,
    fill: Option<Fill>,
    /// Left, right, top, bottom.
    edges: [Option<Edge>; 4],
}

/// The most cells a table formats.
const MAX_CELLS: u64 = 4_000_000;

/// The elements in the order they stack, the last on top.
const ORDER: [TableElement; 13] = [
    TableElement::WholeTable,
    TableElement::FirstColumnStripe,
    TableElement::SecondColumnStripe,
    TableElement::FirstRowStripe,
    TableElement::SecondRowStripe,
    TableElement::FirstColumn,
    TableElement::LastColumn,
    TableElement::HeaderRow,
    TableElement::TotalRow,
    TableElement::FirstHeaderCell,
    TableElement::LastHeaderCell,
    TableElement::FirstTotalCell,
    TableElement::LastTotalCell,
];

/// The workbook with its tables' styles laid into the cells' formats;
/// borrowed as is when it has no styled table.
pub fn apply(wb: &Workbook) -> Cow<'_, Workbook> {
    if wb.sheets.iter().all(|s| s.data.tables.is_empty()) {
        return Cow::Borrowed(wb);
    }
    let mut out = wb.clone();
    let mut made: HashMap<String, u32> = HashMap::new();
    for (i, sheet) in wb.sheets.iter().enumerate() {
        // Past the sheet's last cell a table formats nothing that prints;
        // a damaged `ref` over the whole sheet stays small.
        let Some(last) = sheet.data.cells.keys().next_back().map(|c| c.row) else {
            continue;
        };
        let last_col = sheet.data.cells.keys().map(|c| c.col).max().unwrap_or(0);
        for table in &sheet.data.tables {
            let mut table = table.clone();
            let r = &mut table.range;
            let end = r.last.row.min(last.max(r.first.row));
            if end < r.last.row {
                // Cut short, it loses its totals rows.
                r.last.row = end;
                table.totals_rows = 0;
            }
            r.last.col = r.last.col.min(last_col.max(r.first.col));
            let rows = r.last.row - r.first.row + 1;
            let area = u64::from(rows) * u64::from(r.last.col - r.first.col + 1);
            table.header_rows = table.header_rows.min(rows);
            if area > MAX_CELLS {
                continue;
            }
            let Some(info) = table.style.clone() else {
                continue;
            };
            let Some(name) = &info.name else { continue };
            let info = &info;
            let Some(style) = wb
                .styles
                .table_styles
                .get(name)
                .or_else(|| xlsx::table::builtin(name))
            else {
                continue;
            };
            for (at, format) in formats(&table, info, style) {
                let Some((key, pending)) = merged(&wb.styles, &sheet.data, at, &format) else {
                    continue;
                };
                let style = match made.get(&key) {
                    Some(&s) => s,
                    None => {
                        let s = push_xf(&mut out.styles, pending);
                        made.insert(key, s);
                        s
                    }
                };
                out.sheets[i]
                    .data
                    .cells
                    .entry(at)
                    .and_modify(|c| c.style = style)
                    .or_insert(Cell {
                        value: CellValue::Empty,
                        style,
                        formula: false,
                    });
            }
        }
    }
    Cow::Owned(out)
}

/// Rows `r0..=r1` by columns `c0..=c1`.
type Area = (u32, u32, u32, u32);

/// What the style gives each cell of the table.
fn formats(t: &Table, info: &TableStyleInfo, style: &TableStyle) -> Vec<(CellRef, Format)> {
    let (r0, r1) = (t.range.first.row, t.range.last.row);
    let (c0, c1) = (t.range.first.col, t.range.last.col);
    // Rows of the body, between the header and the totals.
    let body = (r0 + t.header_rows, r1.checked_sub(t.totals_rows));
    let size = |kind| style.element(kind).map_or(1, |e| e.size.max(1));
    // Stripes of `first` and `second` sizes from `from` to `to`; the
    // even ones (first) or the odd ones.
    let stripes = |from: u32, to: u32, first: u32, second: u32, even: bool| {
        let mut out = Vec::new();
        let (mut at, mut k) = (from, 0u32);
        while at <= to {
            let n = if k % 2 == 0 { first } else { second };
            let end = at.saturating_add(n - 1).min(to);
            if (k % 2 == 0) == even {
                out.push((at, end));
            }
            at = end + 1;
            k += 1;
        }
        out
    };
    let areas = |kind: TableElement| -> Vec<Area> {
        let header = (t.header_rows > 0).then(|| (r0, r0 + t.header_rows - 1));
        let totals = (t.totals_rows > 0).then(|| (r1 + 1 - t.totals_rows, r1));
        let body = match body {
            (from, Some(to)) if from <= to => Some((from, to)),
            _ => None,
        };
        match kind {
            TableElement::WholeTable => vec![(r0, r1, c0, c1)],
            TableElement::HeaderRow => header.map(|(a, b)| (a, b, c0, c1)).into_iter().collect(),
            TableElement::TotalRow => totals.map(|(a, b)| (a, b, c0, c1)).into_iter().collect(),
            TableElement::FirstColumn if info.first_column => vec![(r0, r1, c0, c0)],
            TableElement::LastColumn if info.last_column => vec![(r0, r1, c1, c1)],
            TableElement::FirstRowStripe | TableElement::SecondRowStripe if info.row_stripes => {
                let Some((from, to)) = body else {
                    return Vec::new();
                };
                let (a, b) = (
                    size(TableElement::FirstRowStripe),
                    size(TableElement::SecondRowStripe),
                );
                stripes(from, to, a, b, kind == TableElement::FirstRowStripe)
                    .into_iter()
                    .map(|(x, y)| (x, y, c0, c1))
                    .collect()
            }
            TableElement::FirstColumnStripe | TableElement::SecondColumnStripe
                if info.column_stripes =>
            {
                let Some((from, to)) = body else {
                    return Vec::new();
                };
                let (a, b) = (
                    size(TableElement::FirstColumnStripe),
                    size(TableElement::SecondColumnStripe),
                );
                stripes(c0, c1, a, b, kind == TableElement::FirstColumnStripe)
                    .into_iter()
                    .map(|(x, y)| (from, to, x, y))
                    .collect()
            }
            TableElement::FirstHeaderCell if info.first_column => {
                header.map(|(a, b)| (a, b, c0, c0)).into_iter().collect()
            }
            TableElement::LastHeaderCell if info.last_column => {
                header.map(|(a, b)| (a, b, c1, c1)).into_iter().collect()
            }
            TableElement::FirstTotalCell if info.first_column => {
                totals.map(|(a, b)| (a, b, c0, c0)).into_iter().collect()
            }
            TableElement::LastTotalCell if info.last_column => {
                totals.map(|(a, b)| (a, b, c1, c1)).into_iter().collect()
            }
            _ => Vec::new(),
        }
    };

    let mut cells: HashMap<CellRef, Format> = HashMap::new();
    // Edges on the line above row `r` (r1 + 1: below the table), and on
    // the line left of column `c`.
    let mut above: HashMap<(u32, u32), Edge> = HashMap::new();
    let mut left: HashMap<(u32, u32), Edge> = HashMap::new();
    for kind in ORDER {
        let Some(element) = style.element(kind) else {
            continue;
        };
        for area in areas(kind) {
            lay(&element.dxf, area, &mut cells, &mut above, &mut left);
        }
    }
    let mut out = Vec::new();
    for r in r0..=r1 {
        for c in c0..=c1 {
            let at = CellRef::new(r, c);
            let mut f = cells.remove(&at).unwrap_or_default();
            f.edges = [
                left.get(&(r, c)).copied(),
                (c == c1).then(|| left.get(&(r, c1 + 1)).copied()).flatten(),
                above.get(&(r, c)).copied(),
                (r == r1)
                    .then(|| above.get(&(r1 + 1, c)).copied())
                    .flatten(),
            ];
            out.push((at, f));
        }
    }
    out
}

/// Lay one element's format over an area of the table.
fn lay(
    dxf: &Dxf,
    (r0, r1, c0, c1): Area,
    cells: &mut HashMap<CellRef, Format>,
    above: &mut HashMap<(u32, u32), Edge>,
    left: &mut HashMap<(u32, u32), Edge>,
) {
    for r in r0..=r1 {
        for c in c0..=c1 {
            let f = cells.entry(CellRef::new(r, c)).or_default();
            if let Some(font) = &dxf.font {
                f.bold = font.bold.or(f.bold);
                f.italic = font.italic.or(f.italic);
                f.strike = font.strike.or(f.strike);
                f.underline = font.underline.or(f.underline);
                f.color = font.color.or(f.color);
            }
            if dxf.fill.is_some() {
                f.fill.clone_from(&dxf.fill);
            }
        }
    }
    let Some(b) = &dxf.border else { return };
    let set = |map: &mut HashMap<(u32, u32), Edge>, key, e: Edge| {
        if e.style != BorderStyle::None {
            map.insert(key, e);
        }
    };
    for c in c0..=c1 {
        set(above, (r0, c), b.top);
        set(above, (r1 + 1, c), b.bottom);
        for r in r0 + 1..=r1 {
            set(above, (r, c), b.horizontal);
        }
    }
    for r in r0..=r1 {
        set(left, (r, c0), b.left);
        set(left, (r, c1 + 1), b.right);
        for c in c0 + 1..=c1 {
            set(left, (r, c), b.vertical);
        }
    }
}

/// A new cell format for the cell at `at`: its own with the table's
/// format under it, and a key naming it; `None` when nothing changes.
fn merged(
    styles: &Styles,
    sheet: &SheetData,
    at: CellRef,
    f: &Format,
) -> Option<(String, Pending)> {
    let base = base_style(sheet, at);
    let xf = styles.xf(base).clone();
    let own = styles.font(xf.font_id).cloned().unwrap_or_default();
    let normal = styles.normal_font().cloned().unwrap_or_default();
    let mut font = own.clone();
    if own.bold == normal.bold {
        font.bold = f.bold.unwrap_or(own.bold);
    }
    if own.italic == normal.italic {
        font.italic = f.italic.unwrap_or(own.italic);
    }
    if own.strike == normal.strike {
        font.strike = f.strike.unwrap_or(own.strike);
    }
    if own.underline == normal.underline {
        font.underline = f.underline.unwrap_or(own.underline);
    }
    if own.color == normal.color && f.color.is_some() {
        font.color = f.color;
    }
    let fill = match (styles.fill(xf.fill_id), &f.fill) {
        (
            Fill::None
            | Fill::Pattern {
                pattern: Pattern::None,
                ..
            },
            Some(fill),
        ) => Some(fill),
        _ => None,
    };
    let own_border = |at: CellRef| {
        styles
            .border(styles.xf(base_style(sheet, at)).border_id)
            .cloned()
            .unwrap_or_default()
    };
    let mut border = own_border(at);
    let none = |e: &Edge| e.style == BorderStyle::None;
    let [l, r, t, b] = f.edges;
    // An edge the cell or its neighbour on that line sets itself stays.
    let neighbour = |dr: i64, dc: i64| {
        let row = u32::try_from(i64::from(at.row) + dr).ok()?;
        let col = u32::try_from(i64::from(at.col) + dc).ok()?;
        Some(own_border(CellRef::new(row, col)))
    };
    let mut changed = false;
    let mut take = |slot: &mut Edge, edge: Option<Edge>, other: Option<Edge>| {
        if let Some(e) = edge
            && none(slot)
            && other.as_ref().is_none_or(none)
        {
            *slot = e;
            changed = true;
        }
    };
    take(&mut border.left, l, neighbour(0, -1).map(|n| n.right));
    take(&mut border.right, r, neighbour(0, 1).map(|n| n.left));
    take(&mut border.top, t, neighbour(-1, 0).map(|n| n.bottom));
    take(&mut border.bottom, b, neighbour(1, 0).map(|n| n.top));
    let font = (font != own).then_some(font);
    if font.is_none() && fill.is_none() && !changed {
        return None;
    }
    let key = format!("{base}|{font:?}|{fill:?}|{border:?}");
    Some((
        key,
        Pending {
            xf,
            font,
            fill: fill.cloned(),
            border: changed.then_some(border),
        },
    ))
}

/// A merged cell format whose new font, fill and border are still to be
/// added to the styles.
struct Pending {
    xf: Xf,
    font: Option<Font>,
    fill: Option<Fill>,
    border: Option<Border>,
}

/// Add a merged format to `styles`; its index.
fn push_xf(styles: &mut Styles, p: Pending) -> u32 {
    let mut xf = p.xf;
    if let Some(font) = p.font {
        styles.fonts.push(font);
        xf.font_id = (styles.fonts.len() - 1) as u32;
    }
    if let Some(fill) = p.fill {
        styles.fills.push(fill);
        xf.fill_id = (styles.fills.len() - 1) as u32;
    }
    if let Some(border) = p.border {
        styles.borders.push(border);
        xf.border_id = (styles.borders.len() - 1) as u32;
    }
    styles.cell_xfs.push(xf);
    (styles.cell_xfs.len() - 1) as u32
}

#[cfg(test)]
mod tests {
    use super::*;
    use xlsx::CellRange;
    use xlsx::styles::ColorKind;

    fn medium2(header: u32, totals: u32) -> Vec<(CellRef, Format)> {
        let table = Table {
            range: CellRange {
                first: CellRef::new(1, 1),
                last: CellRef::new(5, 3),
            },
            header_rows: header,
            totals_rows: totals,
            style: None,
        };
        let info = TableStyleInfo {
            name: Some("TableStyleMedium2".into()),
            row_stripes: true,
            ..Default::default()
        };
        let style = xlsx::table::builtin("TableStyleMedium2").expect("Medium2");
        formats(&table, &info, style)
    }

    fn at(f: &[(CellRef, Format)], row: u32, col: u32) -> &Format {
        &f.iter()
            .find(|(c, _)| *c == CellRef::new(row, col))
            .expect("cell")
            .1
    }

    fn fill_theme(f: &Format) -> Option<(u32, f64)> {
        match &f.fill {
            Some(Fill::Pattern {
                fg:
                    Some(Color {
                        kind: ColorKind::Theme(t),
                        tint,
                    }),
                ..
            }) => Some((*t, *tint)),
            _ => None,
        }
    }

    #[test]
    fn header_stripes_and_totals() {
        let f = medium2(1, 1);
        let header = at(&f, 1, 2);
        assert_eq!(header.bold, Some(true));
        assert_eq!(fill_theme(header), Some((4, 0.0)));
        // The first body row is a first stripe, the second has none.
        assert!(fill_theme(at(&f, 2, 2)).is_some_and(|(t, tint)| t == 4 && tint > 0.7));
        assert_eq!(at(&f, 3, 2).fill, None);
        // Totals: bold, a double line above, the table's box below.
        let total = at(&f, 5, 1);
        assert_eq!(total.bold, Some(true));
        assert_eq!(total.edges[2].map(|e| e.style), Some(BorderStyle::Double));
        assert_eq!(total.edges[3].map(|e| e.style), Some(BorderStyle::Thin));
        assert_eq!(total.edges[0].map(|e| e.style), Some(BorderStyle::Thin));
        // Inside: the horizontal lines, no vertical ones.
        assert_eq!(
            at(&f, 3, 2).edges[2].map(|e| e.style),
            Some(BorderStyle::Thin)
        );
        assert_eq!(at(&f, 3, 2).edges[0], None);
    }

    #[test]
    fn no_header_starts_the_stripes_at_the_top() {
        let f = medium2(0, 0);
        assert!(fill_theme(at(&f, 1, 1)).is_some());
        assert_eq!(at(&f, 1, 1).bold, None);
        assert_eq!(at(&f, 2, 1).fill, None);
    }
}
