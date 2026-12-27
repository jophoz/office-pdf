//! Tables (ListObjects): the table parts a sheet's `tableParts` name, and
//! the table styles that format them, the workbook's own (`tableStyles` of
//! `styles.xml`) and Excel's built-in ones, which a workbook names but
//! does not carry.

use std::collections::HashMap;
use std::sync::OnceLock;

use crate::conditional::{Dxf, DxfFont};
use crate::refs::CellRange;
use crate::styles::{Border, BorderStyle, Color, ColorKind, Edge, Fill, Pattern};
use crate::xml::{El, attr, bool_attr, child, children, u32_attr};

/// A part of a table that a table style formats (`ST_TableStyleType`).
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum TableElement {
    WholeTable,
    HeaderRow,
    TotalRow,
    FirstColumn,
    LastColumn,
    FirstRowStripe,
    SecondRowStripe,
    FirstColumnStripe,
    SecondColumnStripe,
    FirstHeaderCell,
    LastHeaderCell,
    FirstTotalCell,
    LastTotalCell,
}

impl TableElement {
    fn parse(s: &str) -> Option<Self> {
        Some(match s {
            "wholeTable" => Self::WholeTable,
            "headerRow" => Self::HeaderRow,
            "totalRow" => Self::TotalRow,
            "firstColumn" => Self::FirstColumn,
            "lastColumn" => Self::LastColumn,
            "firstRowStripe" => Self::FirstRowStripe,
            "secondRowStripe" => Self::SecondRowStripe,
            "firstColumnStripe" => Self::FirstColumnStripe,
            "secondColumnStripe" => Self::SecondColumnStripe,
            "firstHeaderCell" => Self::FirstHeaderCell,
            "lastHeaderCell" => Self::LastHeaderCell,
            "firstTotalCell" => Self::FirstTotalCell,
            "lastTotalCell" => Self::LastTotalCell,
            _ => return None,
        })
    }
}

/// What a table style gives one of its elements; `size` is a stripe's
/// height (rows) or width (columns).
#[derive(Clone, Debug, PartialEq)]
pub struct StyleElement {
    pub kind: TableElement,
    pub dxf: Dxf,
    pub size: u32,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct TableStyle {
    pub elements: Vec<StyleElement>,
}

impl TableStyle {
    pub fn element(&self, kind: TableElement) -> Option<&StyleElement> {
        self.elements.iter().find(|e| e.kind == kind)
    }

    /// A `tableStyle` of `styles.xml`, its elements' formats taken from
    /// the workbook's `dxfs`.
    pub(crate) fn parse(node: El, dxfs: &[Dxf]) -> Self {
        Self {
            elements: children(node, "tableStyleElement")
                .filter_map(|e| {
                    Some(StyleElement {
                        kind: TableElement::parse(attr(e, "type")?)?,
                        dxf: u32_attr(e, "dxfId")
                            .and_then(|d| dxfs.get(d as usize))
                            .cloned()
                            .unwrap_or_default(),
                        size: u32_attr(e, "size").unwrap_or(1).clamp(1, 9),
                    })
                })
                .collect(),
        }
    }
}

/// `tableStyleInfo`: the style a table names and which of its optional
/// elements show.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct TableStyleInfo {
    pub name: Option<String>,
    pub first_column: bool,
    pub last_column: bool,
    pub row_stripes: bool,
    pub column_stripes: bool,
}

/// A table: its cells (header and totals rows included) and its style.
#[derive(Clone, Debug, PartialEq)]
pub struct Table {
    pub range: CellRange,
    pub header_rows: u32,
    pub totals_rows: u32,
    pub style: Option<TableStyleInfo>,
}

impl Table {
    pub(crate) fn parse(root: El) -> Option<Self> {
        let range = CellRange::parse(attr(root, "ref")?)?;
        let rows = range.last.row - range.first.row + 1;
        Some(Self {
            range,
            header_rows: u32_attr(root, "headerRowCount").unwrap_or(1).min(rows),
            totals_rows: u32_attr(root, "totalsRowCount").unwrap_or(0).min(rows),
            style: child(root, "tableStyleInfo").map(|s| {
                let on = |name| bool_attr(s, name).unwrap_or(false);
                TableStyleInfo {
                    name: attr(s, "name").map(str::to_string),
                    first_column: on("showFirstColumn"),
                    last_column: on("showLastColumn"),
                    row_stripes: on("showRowStripes"),
                    column_stripes: on("showColumnStripes"),
                }
            }),
        })
    }
}

/// One of Excel's built-in table styles (`TableStyleLight1` …
/// `TableStyleDark11`), dumped from Excel by
/// `tools/office-export/table-styles.ps1`.
pub fn builtin(name: &str) -> Option<&'static TableStyle> {
    static STYLES: OnceLock<HashMap<String, TableStyle>> = OnceLock::new();
    STYLES
        .get_or_init(|| parse_builtin(include_str!("table_styles.txt")))
        .get(name)
}

fn parse_builtin(text: &str) -> HashMap<String, TableStyle> {
    let mut styles: HashMap<String, TableStyle> = HashMap::new();
    for line in text.lines().filter(|l| !l.starts_with('#')) {
        let mut words = line.split_whitespace();
        let (Some(name), Some(kind)) = (words.next(), words.next().and_then(TableElement::parse))
        else {
            continue;
        };
        let mut dxf = Dxf::default();
        let mut size = 1;
        for word in words {
            let Some((key, value)) = word.split_once('=') else {
                continue;
            };
            let font = || DxfFont::default();
            match key {
                "fill" => {
                    dxf.fill = parse_color(value).map(|c| Fill::Pattern {
                        pattern: Pattern::Solid,
                        fg: Some(c),
                        bg: None,
                    })
                }
                "color" => dxf.font.get_or_insert_with(font).color = parse_color(value),
                "bold" => dxf.font.get_or_insert_with(font).bold = Some(value == "1"),
                "italic" => dxf.font.get_or_insert_with(font).italic = Some(value == "1"),
                "strike" => dxf.font.get_or_insert_with(font).strike = Some(value == "1"),
                "size" => size = value.parse().unwrap_or(1),
                edge => {
                    let Some((style, color)) = value.split_once(':') else {
                        continue;
                    };
                    let e = Edge {
                        style: BorderStyle::parse(style),
                        color: parse_color(color),
                    };
                    let b = dxf.border.get_or_insert_with(Border::default);
                    match edge {
                        "left" => b.left = e,
                        "right" => b.right = e,
                        "top" => b.top = e,
                        "bottom" => b.bottom = e,
                        "vertical" => b.vertical = e,
                        "horizontal" => b.horizontal = e,
                        _ => {}
                    }
                }
            }
        }
        styles
            .entry(name.to_string())
            .or_default()
            .elements
            .push(StyleElement { kind, dxf, size });
    }
    styles
}

/// `theme:tint` or `#RRGGBB`.
fn parse_color(s: &str) -> Option<Color> {
    if let Some(hex) = s.strip_prefix('#') {
        let byte = |i: usize| u8::from_str_radix(hex.get(i..i + 2)?, 16).ok();
        return Some(Color {
            kind: ColorKind::Argb([0xFF, byte(0)?, byte(2)?, byte(4)?]),
            tint: 0.0,
        });
    }
    let (theme, tint) = s.split_once(':')?;
    Some(Color {
        kind: ColorKind::Theme(theme.parse().ok()?),
        tint: tint.parse::<f64>().ok()?.clamp(-1.0, 1.0),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn builtin_styles_parse() {
        let medium2 = builtin("TableStyleMedium2").expect("Medium2");
        let header = medium2.element(TableElement::HeaderRow).expect("header");
        assert_eq!(
            header.dxf.fill,
            Some(Fill::Pattern {
                pattern: Pattern::Solid,
                fg: Some(Color {
                    kind: ColorKind::Theme(4),
                    tint: 0.0
                }),
                bg: None,
            })
        );
        let font = header.dxf.font.as_ref().expect("font");
        assert_eq!(font.bold, Some(true));
        assert_eq!(font.color.map(|c| c.kind), Some(ColorKind::Theme(0)));
        let whole = medium2.element(TableElement::WholeTable).expect("whole");
        let border = whole.dxf.border.as_ref().expect("border");
        assert_eq!(border.horizontal.style, BorderStyle::Thin);
        assert_eq!(border.vertical.style, BorderStyle::None);
        let total = medium2.element(TableElement::TotalRow).expect("total");
        let top = total.dxf.border.as_ref().map(|b| b.top.style);
        assert_eq!(top, Some(BorderStyle::Double));
        for (kind, n) in [("Light", 21), ("Medium", 28), ("Dark", 11)] {
            let all = (1..=n).all(|i| builtin(&format!("TableStyle{kind}{i}")).is_some());
            assert!(all, "{kind}");
        }
    }

    #[test]
    fn parses_a_table_part() {
        let xml = r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ref="B2:E7" totalsRowCount="1"><tableStyleInfo name="TableStyleLight9" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>"#;
        let doc = roxmltree::Document::parse(xml).expect("xml");
        let t = Table::parse(doc.root_element()).expect("table");
        assert_eq!((t.header_rows, t.totals_rows), (1, 1));
        let s = t.style.expect("style");
        assert_eq!(s.name.as_deref(), Some("TableStyleLight9"));
        assert!(s.first_column && s.row_stripes && !s.last_column && !s.column_stripes);
    }
}
