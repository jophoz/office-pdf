//! A worksheet part (`xl/worksheets/sheetN.xml`): column and row properties,
//! cells with their cached values, merges, print options, margins, page
//! setup, header and footer, and manual page breaks.

use std::collections::BTreeMap;
use std::sync::Arc;

use crate::refs::{CellRange, CellRef, MAX_COLS, MAX_ROWS};
use crate::strings::RichText;
use crate::xml::{
    El, attr, bool_attr, child, children, f32_attr, f64_attr, i32_attr, rel_id, text, u32_attr,
};

/// `sheetFormatPr`.
#[derive(Clone, Debug, PartialEq)]
pub struct SheetFormat {
    /// Characters of the Normal font's digits, plus padding (X3); 8 by default.
    pub base_col_width: u32,
    /// The width of columns without a `col` entry, in characters, when set.
    pub default_col_width: Option<f32>,
    /// Points; what Excel computed from the Normal font when written.
    pub default_row_height: Option<f32>,
    /// Rows without an entry are `default_row_height` tall, not autofit.
    pub custom_height: bool,
    /// Rows without an entry are hidden.
    pub zero_height: bool,
    /// `x14ac:dyDescent`: the default row's baseline over its bottom, as
    /// Excel stores it (0.05 per screen pixel).
    pub dy_descent: Option<f32>,
}

impl Default for SheetFormat {
    fn default() -> Self {
        Self {
            base_col_width: 8,
            default_col_width: None,
            default_row_height: None,
            custom_height: false,
            zero_height: false,
            dy_descent: None,
        }
    }
}

/// A `col` entry: columns `first..=last` (0-based).
#[derive(Clone, Debug, PartialEq)]
pub struct ColRange {
    pub first: u32,
    pub last: u32,
    /// Characters (`width` as stored, padding included).
    pub width: Option<f32>,
    pub custom_width: bool,
    pub hidden: bool,
    /// The format of the column's empty cells.
    pub style: Option<u32>,
    pub best_fit: bool,
    pub outline_level: u32,
}

/// A `row` entry's properties.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct RowProps {
    /// Points.
    pub height: Option<f32>,
    /// `height` was set by hand (otherwise Excel autofits and `height` is
    /// its last result).
    pub custom_height: bool,
    pub hidden: bool,
    /// The format of the row's empty cells (only when `customFormat`).
    pub style: Option<u32>,
    pub outline_level: u32,
}

#[derive(Clone, Debug, PartialEq)]
pub enum CellValue {
    /// No value: a cell kept for its format (fill, borders), or a formula
    /// never calculated.
    Empty,
    Number(f64),
    Text(Arc<RichText>),
    Bool(bool),
    /// `#DIV/0!`, `#N/A` …
    Error(String),
    /// `t="d"`: an ISO 8601 date as written.
    Date(String),
}

#[derive(Clone, Debug, PartialEq)]
pub struct Cell {
    pub value: CellValue,
    /// Index into `Styles::cell_xfs`.
    pub style: u32,
    /// The cell holds a formula; `value` is its cached result.
    pub formula: bool,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Orientation {
    /// What the printer driver does (portrait).
    #[default]
    Default,
    Portrait,
    Landscape,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum PageOrder {
    /// Down the rows, then over to the next columns.
    #[default]
    DownThenOver,
    OverThenDown,
}

/// `pageSetup`, with `sheetPr/pageSetUpPr@fitToPage`.
#[derive(Clone, Debug, PartialEq)]
pub struct PageSetup {
    /// `ST_PaperSize`: 1 Letter, 9 A4, … `None` when the file does not
    /// say: Excel then prints on the default printer's paper.
    pub paper_size: Option<u32>,
    /// Percent, 10–400; used unless `fit_to_page`.
    pub scale: u32,
    /// With `fit_to_page`: pages across and down, 0 = as many as needed.
    pub fit_to_width: u32,
    pub fit_to_height: u32,
    pub fit_to_page: bool,
    pub orientation: Orientation,
    pub page_order: PageOrder,
    /// `firstPageNumber` when `useFirstPageNumber`.
    pub first_page_number: Option<i32>,
    pub black_and_white: bool,
    pub draft: bool,
}

impl Default for PageSetup {
    fn default() -> Self {
        Self {
            paper_size: None,
            scale: 100,
            fit_to_width: 1,
            fit_to_height: 1,
            fit_to_page: false,
            orientation: Orientation::Default,
            page_order: PageOrder::DownThenOver,
            first_page_number: None,
            black_and_white: false,
            draft: false,
        }
    }
}

/// `pageMargins`, in inches.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Margins {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

impl Default for Margins {
    /// Excel's "Normal" margins, for a sheet without `pageMargins`
    /// (Excel always writes the element; not measured).
    fn default() -> Self {
        Self {
            left: 0.7,
            right: 0.7,
            top: 0.75,
            bottom: 0.75,
            header: 0.3,
            footer: 0.3,
        }
    }
}

/// `printOptions`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct PrintOptions {
    pub grid_lines: bool,
    /// Row numbers and column letters.
    pub headings: bool,
    pub horizontal_centered: bool,
    pub vertical_centered: bool,
}

/// `headerFooter`: each text in Excel's `&` code language (`&P`, `&N`,
/// `&D`, `&A`, `&L`/`&C`/`&R` sections …), as written; parsed by
/// [`crate::headfoot::HeaderFooterText::parse`].
#[derive(Clone, Debug, PartialEq)]
pub struct HeaderFooter {
    pub odd_header: Option<String>,
    pub odd_footer: Option<String>,
    pub even_header: Option<String>,
    pub even_footer: Option<String>,
    pub first_header: Option<String>,
    pub first_footer: Option<String>,
    pub different_odd_even: bool,
    pub different_first: bool,
    pub scale_with_doc: bool,
    pub align_with_margins: bool,
}

impl Default for HeaderFooter {
    fn default() -> Self {
        Self {
            odd_header: None,
            odd_footer: None,
            even_header: None,
            even_footer: None,
            first_header: None,
            first_footer: None,
            different_odd_even: false,
            different_first: false,
            scale_with_doc: true,
            align_with_margins: true,
        }
    }
}

/// A page break (`brk`): `id` is the 0-based row (or column) the new page
/// starts at.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Break {
    pub id: u32,
    /// Set by the user, not by page layout.
    pub manual: bool,
}

/// The parsed content of a worksheet part.
#[derive(Clone, Debug, Default)]
pub struct SheetData {
    pub format: SheetFormat,
    pub cols: Vec<ColRange>,
    pub rows: BTreeMap<u32, RowProps>,
    /// Row-major: `CellRef` orders by row, then column.
    pub cells: BTreeMap<CellRef, Cell>,
    pub merges: Vec<CellRange>,
    pub print_options: PrintOptions,
    pub margins: Margins,
    pub page_setup: PageSetup,
    pub header_footer: HeaderFooter,
    pub row_breaks: Vec<Break>,
    pub col_breaks: Vec<Break>,
    /// The relationship id of the sheet's drawing (pictures, charts).
    pub drawing_rel: Option<String>,
    /// The relationship id of the VML drawing with the pictures of the
    /// headers and footers (`legacyDrawingHF`).
    pub header_drawing_rel: Option<String>,
    /// Conditional formatting, in document order.
    pub conditional: Vec<crate::conditional::ConditionalFormat>,
    /// The relationship ids of the sheet's table parts (`tableParts`).
    pub table_rels: Vec<String>,
    /// The sheet's tables, read from those parts.
    pub tables: Vec<crate::table::Table>,
}

impl SheetData {
    /// The width of column `col` (0-based) in characters, when a `col`
    /// entry sets it.
    pub fn col(&self, col: u32) -> Option<&ColRange> {
        self.cols.iter().find(|c| (c.first..=c.last).contains(&col))
    }

    pub fn cell(&self, at: CellRef) -> Option<&Cell> {
        self.cells.get(&at)
    }

    /// The merge `at` is part of.
    pub fn merge_at(&self, at: CellRef) -> Option<&CellRange> {
        self.merges.iter().find(|m| m.contains(at))
    }

    pub(crate) fn parse(root: El, shared: &[Arc<RichText>]) -> Self {
        let mut sheet = SheetData::default();
        if let Some(f) = child(root, "sheetFormatPr") {
            sheet.format = SheetFormat {
                base_col_width: u32_attr(f, "baseColWidth").unwrap_or(8).min(255),
                default_col_width: f32_attr(f, "defaultColWidth").filter(|w| *w >= 0.0),
                default_row_height: f32_attr(f, "defaultRowHeight").filter(|h| *h >= 0.0),
                custom_height: bool_attr(f, "customHeight").unwrap_or(false),
                zero_height: bool_attr(f, "zeroHeight").unwrap_or(false),
                dy_descent: f
                    .attributes()
                    .find(|a| a.name() == "dyDescent")
                    .and_then(|a| a.value().parse().ok())
                    .filter(|d: &f32| d.is_finite() && *d >= 0.0),
            };
        }
        sheet.cols = child(root, "cols")
            .into_iter()
            .flat_map(|c| children(c, "col"))
            .filter_map(parse_col)
            .collect();
        if let Some(data) = child(root, "sheetData") {
            parse_sheet_data(data, shared, &mut sheet);
        }
        sheet.merges = child(root, "mergeCells")
            .into_iter()
            .flat_map(|m| children(m, "mergeCell"))
            .filter_map(|m| CellRange::parse(attr(m, "ref")?))
            .filter(|r| r.first != r.last)
            .collect();
        if let Some(p) = child(root, "printOptions") {
            let on = |name| bool_attr(p, name).unwrap_or(false);
            sheet.print_options = PrintOptions {
                grid_lines: on("gridLines"),
                headings: on("headings"),
                horizontal_centered: on("horizontalCentered"),
                vertical_centered: on("verticalCentered"),
            };
        }
        if let Some(m) = child(root, "pageMargins") {
            let d = Margins::default();
            let inch = |name, default| {
                f64_attr(m, name)
                    .filter(|v| (0.0..100.0).contains(v))
                    .unwrap_or(default)
            };
            sheet.margins = Margins {
                left: inch("left", d.left),
                right: inch("right", d.right),
                top: inch("top", d.top),
                bottom: inch("bottom", d.bottom),
                header: inch("header", d.header),
                footer: inch("footer", d.footer),
            };
        }
        sheet.page_setup = parse_page_setup(root);
        if let Some(hf) = child(root, "headerFooter") {
            let part = |name| child(hf, name).map(text);
            sheet.header_footer = HeaderFooter {
                odd_header: part("oddHeader"),
                odd_footer: part("oddFooter"),
                even_header: part("evenHeader"),
                even_footer: part("evenFooter"),
                first_header: part("firstHeader"),
                first_footer: part("firstFooter"),
                different_odd_even: bool_attr(hf, "differentOddEven").unwrap_or(false),
                different_first: bool_attr(hf, "differentFirst").unwrap_or(false),
                scale_with_doc: bool_attr(hf, "scaleWithDoc").unwrap_or(true),
                align_with_margins: bool_attr(hf, "alignWithMargins").unwrap_or(true),
            };
        }
        sheet.row_breaks = parse_breaks(root, "rowBreaks", MAX_ROWS);
        sheet.col_breaks = parse_breaks(root, "colBreaks", MAX_COLS);
        sheet.drawing_rel = child(root, "drawing").and_then(rel_id).map(str::to_string);
        sheet.header_drawing_rel = child(root, "legacyDrawingHF")
            .and_then(rel_id)
            .map(str::to_string);
        sheet.table_rels = child(root, "tableParts")
            .into_iter()
            .flat_map(|t| children(t, "tablePart"))
            .filter_map(|t| rel_id(t).map(str::to_string))
            .collect();
        let extensions = crate::conditional::extension_rules(root);
        sheet.conditional = children(root, "conditionalFormatting")
            .filter_map(|cf| crate::conditional::ConditionalFormat::parse(cf, &extensions))
            .collect();
        sheet
            .conditional
            .extend(crate::conditional::extension_formats(root));
        sheet
    }
}

fn parse_col(c: El) -> Option<ColRange> {
    let first = u32_attr(c, "min")?.clamp(1, MAX_COLS);
    let last = u32_attr(c, "max").unwrap_or(first).clamp(first, MAX_COLS);
    Some(ColRange {
        first: first - 1,
        last: last - 1,
        width: f32_attr(c, "width").filter(|w| (0.0..=255.0).contains(w)),
        custom_width: bool_attr(c, "customWidth").unwrap_or(false),
        hidden: bool_attr(c, "hidden").unwrap_or(false),
        style: u32_attr(c, "style"),
        best_fit: bool_attr(c, "bestFit").unwrap_or(false),
        outline_level: u32_attr(c, "outlineLevel").unwrap_or(0).min(7),
    })
}

/// Rows and cells. A row or cell without `r` follows the previous one; one
/// that would go backwards or off the grid is dropped.
fn parse_sheet_data(data: El, shared: &[Arc<RichText>], sheet: &mut SheetData) {
    let mut next_row = 0u32;
    for row in children(data, "row") {
        let r = match u32_attr(row, "r") {
            Some(r) if (1..=MAX_ROWS).contains(&r) => r - 1,
            Some(_) => continue,
            None => next_row,
        };
        if r >= MAX_ROWS {
            break;
        }
        next_row = r + 1;
        let props = RowProps {
            height: f32_attr(row, "ht").filter(|h| (0.0..=409.5).contains(h)),
            custom_height: bool_attr(row, "customHeight").unwrap_or(false),
            hidden: bool_attr(row, "hidden").unwrap_or(false),
            style: u32_attr(row, "s").filter(|_| bool_attr(row, "customFormat").unwrap_or(false)),
            outline_level: u32_attr(row, "outlineLevel").unwrap_or(0).min(7),
        };
        if props != RowProps::default() {
            sheet.rows.insert(r, props);
        }
        let mut next_col = 0u32;
        for c in children(row, "c") {
            let at = match attr(c, "r") {
                Some(a) => match CellRef::parse(a) {
                    // A cell's reference names its row; trust the row's.
                    Some(at) => CellRef::new(r, at.col),
                    None => continue,
                },
                None => CellRef::new(r, next_col),
            };
            if at.col >= MAX_COLS {
                break;
            }
            next_col = at.col + 1;
            sheet.cells.insert(at, parse_cell(c, shared));
        }
    }
}

fn parse_cell(c: El, shared: &[Arc<RichText>]) -> Cell {
    let v = child(c, "v").map(text);
    let value = match (attr(c, "t").unwrap_or("n"), v) {
        ("inlineStr", _) => match child(c, "is") {
            Some(is) => CellValue::Text(Arc::new(RichText::parse(is))),
            None => CellValue::Empty,
        },
        (_, None) => CellValue::Empty,
        ("s", Some(v)) => v
            .trim()
            .parse::<usize>()
            .ok()
            .and_then(|i| shared.get(i))
            .map_or(CellValue::Empty, |s| CellValue::Text(Arc::clone(s))),
        ("str", Some(v)) => CellValue::Text(Arc::new(RichText::plain(v))),
        ("b", Some(v)) => CellValue::Bool(matches!(v.trim(), "1" | "true")),
        ("e", Some(v)) => CellValue::Error(v),
        ("d", Some(v)) => CellValue::Date(v),
        (_, Some(v)) => match v.trim().parse::<f64>() {
            Ok(n) if n.is_finite() => CellValue::Number(n),
            // Not a number: keep what was written rather than lose it.
            _ => CellValue::Text(Arc::new(RichText::plain(v))),
        },
    };
    Cell {
        value,
        style: u32_attr(c, "s").unwrap_or(0),
        formula: child(c, "f").is_some(),
    }
}

fn parse_page_setup(root: El) -> PageSetup {
    let mut setup = PageSetup {
        fit_to_page: child(root, "sheetPr")
            .and_then(|p| child(p, "pageSetUpPr"))
            .and_then(|p| bool_attr(p, "fitToPage"))
            .unwrap_or(false),
        ..PageSetup::default()
    };
    let Some(p) = child(root, "pageSetup") else {
        return setup;
    };
    let d = PageSetup::default();
    setup.paper_size = u32_attr(p, "paperSize");
    setup.scale = u32_attr(p, "scale").map_or(d.scale, |s| s.clamp(10, 400));
    setup.fit_to_width = u32_attr(p, "fitToWidth")
        .unwrap_or(d.fit_to_width)
        .min(32767);
    setup.fit_to_height = u32_attr(p, "fitToHeight")
        .unwrap_or(d.fit_to_height)
        .min(32767);
    setup.orientation = match attr(p, "orientation") {
        Some("portrait") => Orientation::Portrait,
        Some("landscape") => Orientation::Landscape,
        _ => Orientation::Default,
    };
    setup.page_order = match attr(p, "pageOrder") {
        Some("overThenDown") => PageOrder::OverThenDown,
        _ => PageOrder::DownThenOver,
    };
    setup.first_page_number = i32_attr(p, "firstPageNumber")
        .filter(|_| bool_attr(p, "useFirstPageNumber").unwrap_or(false));
    setup.black_and_white = bool_attr(p, "blackAndWhite").unwrap_or(false);
    setup.draft = bool_attr(p, "draft").unwrap_or(false);
    setup
}

fn parse_breaks(root: El, name: &'static str, limit: u32) -> Vec<Break> {
    child(root, name)
        .into_iter()
        .flat_map(|b| children(b, "brk"))
        .filter_map(|b| {
            Some(Break {
                id: u32_attr(b, "id").filter(|id| *id < limit)?,
                manual: bool_attr(b, "man").unwrap_or(false),
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn parse(xml: &str, shared: &[Arc<RichText>]) -> SheetData {
        let doc = roxmltree::Document::parse(xml).unwrap();
        SheetData::parse(doc.root_element(), shared)
    }

    const NS: &str = r#"xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;

    #[test]
    fn cells_rows_and_columns() {
        let shared = [Arc::new(RichText::plain("olá"))];
        let xml = format!(
            r#"<worksheet {NS}>
  <sheetFormatPr baseColWidth="10" defaultRowHeight="15" zeroHeight="1"/>
  <cols><col min="2" max="4" width="20.7109375" customWidth="1" hidden="1" style="3"/><col min="0" max="99999" width="-5"/></cols>
  <sheetData>
    <row r="2" ht="30" customHeight="1" s="4" customFormat="1">
      <c r="A2" t="s"><v>0</v></c>
      <c r="B9" s="2"><v>1.5E3</v></c>
      <c t="b"><v>1</v></c>
      <c t="e"><f>1/0</f><v>#DIV/0!</v></c>
      <c t="str"><f>"x"&amp;"y"</f><v>xy</v></c>
      <c t="inlineStr"><is><t>inline</t></is></c>
      <c t="s"><v>7</v></c>
      <c t="d"><v>2025-01-31T00:00:00</v></c>
      <c><v>abc</v></c>
      <c r="Z0"><v>1</v></c>
      <c s="5"/>
    </row>
    <row><c><v>2</v></c></row>
    <row r="0"><c><v>3</v></c></row>
  </sheetData>
  <drawing r:id="rId7"/>
</worksheet>"#
        );
        let s = parse(&xml, &shared);
        assert_eq!(s.format.base_col_width, 10);
        assert_eq!(s.format.default_row_height, Some(15.0));
        assert!(s.format.zero_height);

        let c = s.col(2).unwrap();
        assert_eq!((c.first, c.last, c.hidden, c.style), (1, 3, true, Some(3)));
        assert!((c.width.unwrap() - 20.71).abs() < 0.01);
        let wide = &s.cols[1];
        assert_eq!((wide.first, wide.last, wide.width), (0, MAX_COLS - 1, None));

        let row = &s.rows[&1];
        assert_eq!(
            (row.height, row.custom_height, row.style),
            (Some(30.0), true, Some(4))
        );

        let at = |a| &s.cell(CellRef::parse(a).unwrap()).unwrap().value;
        assert_eq!(at("A2"), &CellValue::Text(Arc::clone(&shared[0])));
        assert_eq!(s.cell(CellRef::parse("B2").unwrap()).unwrap().style, 2);
        assert_eq!(at("B2"), &CellValue::Number(1500.0));
        assert_eq!(at("C2"), &CellValue::Bool(true));
        assert_eq!(at("D2"), &CellValue::Error("#DIV/0!".into()));
        assert!(s.cell(CellRef::parse("D2").unwrap()).unwrap().formula);
        assert_eq!(at("E2"), &CellValue::Text(Arc::new(RichText::plain("xy"))));
        assert_eq!(
            at("F2"),
            &CellValue::Text(Arc::new(RichText::plain("inline")))
        );
        assert_eq!(at("G2"), &CellValue::Empty, "shared index out of range");
        assert_eq!(at("H2"), &CellValue::Date("2025-01-31T00:00:00".into()));
        assert_eq!(at("I2"), &CellValue::Text(Arc::new(RichText::plain("abc"))));
        assert_eq!(at("J2"), &CellValue::Empty, "a bad reference is dropped");
        assert_eq!(s.cell(CellRef::parse("J2").unwrap()).unwrap().style, 5);
        assert_eq!(at("A3"), &CellValue::Number(2.0), "a row without r follows");
        assert_eq!(s.cells.len(), 11);
        assert_eq!(s.drawing_rel.as_deref(), Some("rId7"));
    }

    #[test]
    fn page_layout() {
        let xml = format!(
            r#"<worksheet {NS}>
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <sheetData/>
  <mergeCells><mergeCell ref="B2:D3"/><mergeCell ref="A1"/><mergeCell ref="B2:?"/></mergeCells>
  <printOptions horizontalCentered="1" gridLines="1"/>
  <pageMargins left="0.25" right="0.25" top="1" bottom="1" header="0.5" footer="nan"/>
  <pageSetup paperSize="9" scale="1000" fitToWidth="1" fitToHeight="0" orientation="landscape" pageOrder="overThenDown" firstPageNumber="5" useFirstPageNumber="1"/>
  <headerFooter differentFirst="1"><oddHeader>&amp;C&amp;A</oddHeader><oddFooter>Página &amp;P de &amp;N</oddFooter></headerFooter>
  <rowBreaks count="2" manualBreakCount="1"><brk id="20" max="16383" man="1"/><brk id="40"/></rowBreaks>
  <colBreaks><brk id="99999" man="1"/></colBreaks>
</worksheet>"#
        );
        let s = parse(&xml, &[]);
        assert_eq!(s.merges, [CellRange::parse("B2:D3").unwrap()]);
        assert!(s.merge_at(CellRef::new(2, 3)).is_some());
        assert!(s.print_options.horizontal_centered && s.print_options.grid_lines);
        assert!(!s.print_options.vertical_centered);
        assert_eq!(
            (s.margins.left, s.margins.top, s.margins.header),
            (0.25, 1.0, 0.5)
        );
        assert_eq!(s.margins.footer, 0.3, "unparsable: the default");
        let p = &s.page_setup;
        assert_eq!((p.paper_size, p.scale), (Some(9), 400));
        assert!(p.fit_to_page);
        assert_eq!((p.fit_to_width, p.fit_to_height), (1, 0));
        assert_eq!(p.orientation, Orientation::Landscape);
        assert_eq!(p.page_order, PageOrder::OverThenDown);
        assert_eq!(p.first_page_number, Some(5));
        let hf = &s.header_footer;
        assert_eq!(hf.odd_header.as_deref(), Some("&C&A"));
        assert_eq!(hf.odd_footer.as_deref(), Some("Página &P de &N"));
        assert!(hf.different_first && hf.scale_with_doc);
        assert_eq!(
            s.row_breaks,
            [
                Break {
                    id: 20,
                    manual: true
                },
                Break {
                    id: 40,
                    manual: false
                }
            ]
        );
        assert!(s.col_breaks.is_empty());
    }
}
