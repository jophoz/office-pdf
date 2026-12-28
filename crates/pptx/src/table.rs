//! Tables (roadmap P6): the `a:tbl` of a graphic frame and the table styles
//! of `ppt/tableStyles.xml`, resolved as PowerPoint's PDF export applies
//! them (docs/MEASUREMENTS.md "Tabelas"):
//!
//! - a style is laid in parts, in the order of `a:tblStyle`: the whole
//!   table, row bands, column bands, last and first column, last row, the
//!   south corners, first row, the north corners. Each part covers a region
//!   (a row, a column, a cell) and gives the fill and text of its cells and
//!   the borders of its edges: `left`/`right`/`top`/`bottom` on the
//!   region's outline, `insideH`/`insideV` inside it. A later part wins an
//!   edge or a fill; text properties lie over each other;
//! - row bands count from the first row under the header, column bands
//!   from the first column after the first column;
//! - a cell's own borders win over the style, but an inner edge takes only
//!   the upper cell's `lnB` and the left cell's `lnR` (a lower cell's `lnT`
//!   is ignored); the outline takes each cell's own side;
//! - without `a:tableStyleId` the table is drawn in "No Style, Table Grid";
//!   an id the file does not define falls back to the built-in styles
//!   kept here.
//!
//! Colours stay unresolved, and style references (`lnRef`, `fillRef`) point
//! into the theme's style matrix: the converter resolves both per slide.

use drawingml::props::{Color, Fill, Line, PictureSource, StyleRef};
use drawingml::text::{Anchor, RunProps, TextBody};

use crate::EMU_PER_POINT;
use crate::xml::{El, attr, bool_attr, child, children, f64_attr};

/// `a:graphicData @uri` of a table.
pub const TABLE_URI: &str = "http://schemas.openxmlformats.org/drawingml/2006/table";

/// The style PowerPoint uses when a table names none: "No Style, Table
/// Grid".
pub const TABLE_GRID: &str = "{5940675A-B579-460E-94D1-54222C63F5DA}";

/// More rows or columns than this, or more cells than [`MAX_CELLS`], are
/// left out, so a hostile file cannot make the converter allocate without
/// bound (PowerPoint itself stops at 75 x 75).
const MAX_GRID: usize = 1000;
const MAX_CELLS: usize = 100_000;

/// Built-in styles, as PowerPoint writes them into `tableStyles.xml`: the
/// one it inserts tables with ("Medium Style 2 - Accent 1", the default of
/// python-pptx and others that do not write its definition) and "No Style,
/// Table Grid".
const BUILT_IN: &str = r#"<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:tblStyle styleId="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" styleName="Medium Style 2 - Accent 1"><a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="dk1"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:left><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:left><a:right><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:right><a:top><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:top><a:bottom><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:bottom><a:insideH><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:insideH><a:insideV><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:insideV></a:tcBdr><a:fill><a:solidFill><a:schemeClr val="accent1"><a:tint val="20000"/></a:schemeClr></a:solidFill></a:fill></a:tcStyle></a:wholeTbl><a:band1H><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="accent1"><a:tint val="40000"/></a:schemeClr></a:solidFill></a:fill></a:tcStyle></a:band1H><a:band2H><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2H><a:band1V><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="accent1"><a:tint val="40000"/></a:schemeClr></a:solidFill></a:fill></a:tcStyle></a:band1V><a:band2V><a:tcStyle><a:tcBdr/></a:tcStyle></a:band2V><a:lastCol><a:tcTxStyle b="on"><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="lt1"/></a:tcTxStyle><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:lastCol><a:firstCol><a:tcTxStyle b="on"><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="lt1"/></a:tcTxStyle><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:firstCol><a:lastRow><a:tcTxStyle b="on"><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="lt1"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:top><a:ln w="38100" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:top></a:tcBdr><a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:lastRow><a:firstRow><a:tcTxStyle b="on"><a:fontRef idx="minor"><a:prstClr val="black"/></a:fontRef><a:schemeClr val="lt1"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:bottom><a:ln w="38100" cmpd="sng"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:bottom></a:tcBdr><a:fill><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:fill></a:tcStyle></a:firstRow></a:tblStyle><a:tblStyle styleId="{5940675A-B579-460E-94D1-54222C63F5DA}" styleName="No Style, Table Grid"><a:wholeTbl><a:tcTxStyle><a:fontRef idx="minor"><a:scrgbClr r="0" g="0" b="0"/></a:fontRef><a:schemeClr val="tx1"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:left><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></a:left><a:right><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></a:right><a:top><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></a:top><a:bottom><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></a:bottom><a:insideH><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></a:insideH><a:insideV><a:ln w="12700" cmpd="sng"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></a:insideV></a:tcBdr><a:fill><a:noFill/></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle></a:tblStyleLst>"#;

fn no_pictures(_: El) -> Option<drawingml::Picture> {
    None
}

/// A border of a table style: its own outline or a theme line.
#[derive(Clone, Debug)]
pub enum StyleLine {
    Own(Line),
    Ref(StyleRef),
}

/// A fill of a table style: its own or a theme fill.
#[derive(Clone, Debug)]
pub enum StyleFill {
    Own(Fill),
    Ref(StyleRef),
}

fn style_ref(node: El) -> StyleRef {
    StyleRef {
        index: attr(node, "idx")
            .and_then(|v| v.trim().parse().ok())
            .unwrap_or(0),
        color: Color::parse_in(node),
    }
}

/// `a:tcPr`.
#[derive(Clone, Debug, Default)]
pub struct CellProps {
    /// `marL`, `marR`, `marT`, `marB`, in points.
    pub margins: [Option<f32>; 4],
    pub anchor: Option<Anchor>,
    /// `vert`: `horz`, `vert`, `vert270` …
    pub vertical: Option<String>,
    /// `lnL`, `lnR`, `lnT`, `lnB`, `lnTlToBr`, `lnBlToTr`.
    pub borders: [Option<Line>; 6],
    pub fill: Option<Fill>,
}

const CELL_BORDERS: [&str; 6] = ["lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr"];

impl CellProps {
    fn parse(node: El, pictures: &mut PictureSource) -> Self {
        let emu = |name| f64_attr(node, name).map(|v| (v / EMU_PER_POINT) as f32);
        Self {
            margins: [emu("marL"), emu("marR"), emu("marT"), emu("marB")],
            anchor: attr(node, "anchor").and_then(|v| {
                Some(match v.trim() {
                    "t" => Anchor::Top,
                    "ctr" => Anchor::Center,
                    "b" => Anchor::Bottom,
                    "just" => Anchor::Justified,
                    "dist" => Anchor::Distributed,
                    _ => return None,
                })
            }),
            vertical: attr(node, "vert").map(str::to_string),
            borders: CELL_BORDERS.map(|name| {
                node.children()
                    .find(|n| n.is_element() && n.tag_name().name() == name)
                    .map(|ln| Line::parse(ln, pictures))
            }),
            fill: Fill::parse_in(node, pictures),
        }
    }
}

/// `a:tc`.
#[derive(Clone, Debug, Default)]
pub struct Cell {
    pub grid_span: usize,
    pub row_span: usize,
    /// `hMerge`/`vMerge`: covered by a cell to the left or above.
    pub merged: bool,
    pub text: Option<TextBody>,
    pub props: CellProps,
}

#[derive(Clone, Debug)]
pub struct Row {
    /// `h`, in points: the least height; text makes a row taller.
    pub height: f64,
    /// One per grid column (missing ones are empty cells).
    pub cells: Vec<Cell>,
}

/// The style options of `a:tblPr`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct TableFlags {
    pub first_row: bool,
    pub first_col: bool,
    pub last_row: bool,
    pub last_col: bool,
    pub band_row: bool,
    pub band_col: bool,
}

/// `a:tbl`.
#[derive(Clone, Debug)]
pub struct Table {
    pub flags: TableFlags,
    /// `a:tblPr`'s own fill: the background, over the style's.
    pub fill: Option<Fill>,
    /// `a:tableStyleId`.
    pub style_id: Option<String>,
    /// `a:gridCol @w`, in points.
    pub columns: Vec<f64>,
    pub rows: Vec<Row>,
}

impl Table {
    /// The `a:tbl` under a graphic frame's `a:graphicData`.
    pub fn parse(tbl: El, pictures: &mut PictureSource) -> Self {
        let pr = child(tbl, "tblPr");
        let flag = |name| pr.and_then(|p| bool_attr(p, name)).unwrap_or(false);
        let columns: Vec<f64> = child(tbl, "tblGrid")
            .into_iter()
            .flat_map(|g| children(g, "gridCol"))
            .take(MAX_GRID)
            .map(|c| f64_attr(c, "w").map_or(0.0, |w| w.clamp(0.0, 1e9) / EMU_PER_POINT))
            .collect();
        let rows = children(tbl, "tr")
            .take(MAX_GRID.min(MAX_CELLS / columns.len().max(1)))
            .map(|tr| {
                let mut cells: Vec<Cell> = children(tr, "tc")
                    .take(columns.len())
                    .map(|tc| {
                        let span = |name| {
                            attr(tc, name)
                                .and_then(|v| v.trim().parse::<usize>().ok())
                                .unwrap_or(1)
                                .clamp(1, MAX_GRID)
                        };
                        Cell {
                            grid_span: span("gridSpan"),
                            row_span: span("rowSpan"),
                            merged: bool_attr(tc, "hMerge") == Some(true)
                                || bool_attr(tc, "vMerge") == Some(true),
                            text: child(tc, "txBody").map(TextBody::parse),
                            props: child(tc, "tcPr")
                                .map(|p| CellProps::parse(p, pictures))
                                .unwrap_or_default(),
                        }
                    })
                    .collect();
                cells.resize_with(columns.len(), || Cell {
                    grid_span: 1,
                    row_span: 1,
                    ..Cell::default()
                });
                Row {
                    height: f64_attr(tr, "h").map_or(0.0, |h| h.clamp(0.0, 1e9) / EMU_PER_POINT),
                    cells,
                }
            })
            .collect();
        Self {
            flags: TableFlags {
                first_row: flag("firstRow"),
                first_col: flag("firstCol"),
                last_row: flag("lastRow"),
                last_col: flag("lastCol"),
                band_row: flag("bandRow"),
                band_col: flag("bandCol"),
            },
            fill: pr.and_then(|p| Fill::parse_in(p, pictures)),
            style_id: pr
                .and_then(|p| child(p, "tableStyleId"))
                .and_then(|i| i.text())
                .map(|t| t.trim().to_string()),
            columns,
            rows,
        }
    }
}

// ---------------------------------------------------------------- styles

/// The parts of a table style, in the order they are laid.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Part {
    WholeTable,
    Band1H,
    Band2H,
    Band1V,
    Band2V,
    LastCol,
    FirstCol,
    LastRow,
    SouthEast,
    SouthWest,
    FirstRow,
    NorthEast,
    NorthWest,
}

const PARTS: [(Part, &str); 13] = [
    (Part::WholeTable, "wholeTbl"),
    (Part::Band1H, "band1H"),
    (Part::Band2H, "band2H"),
    (Part::Band1V, "band1V"),
    (Part::Band2V, "band2V"),
    (Part::LastCol, "lastCol"),
    (Part::FirstCol, "firstCol"),
    (Part::LastRow, "lastRow"),
    (Part::SouthEast, "seCell"),
    (Part::SouthWest, "swCell"),
    (Part::FirstRow, "firstRow"),
    (Part::NorthEast, "neCell"),
    (Part::NorthWest, "nwCell"),
];

/// The sides of `a:tcBdr`.
const LEFT: usize = 0;
const RIGHT: usize = 1;
const TOP: usize = 2;
const BOTTOM: usize = 3;
const INSIDE_H: usize = 4;
const INSIDE_V: usize = 5;
const TL_BR: usize = 6;
const BL_TR: usize = 7;
const STYLE_BORDERS: [&str; 8] = [
    "left", "right", "top", "bottom", "insideH", "insideV", "tl2br", "tr2bl",
];

/// One part of a table style (`a:wholeTbl`, `a:firstRow` …).
#[derive(Clone, Debug, Default)]
pub struct StylePart {
    /// `a:tcTxStyle`: bold, italic, font and colour, as run properties.
    pub text: RunProps,
    /// By [`STYLE_BORDERS`] order.
    pub borders: [Option<StyleLine>; 8],
    pub fill: Option<StyleFill>,
}

/// `on`/`off`; `def` and anything else leave the property alone.
fn on_off(node: El, name: &str) -> Option<bool> {
    match attr(node, name)?.trim() {
        "on" => Some(true),
        "off" => Some(false),
        _ => None,
    }
}

impl StylePart {
    fn parse(node: El) -> Self {
        let mut part = StylePart::default();
        if let Some(tx) = child(node, "tcTxStyle") {
            part.text.bold = on_off(tx, "b");
            part.text.italic = on_off(tx, "i");
            let font_ref = child(tx, "fontRef");
            part.text.latin = match font_ref.and_then(|f| attr(f, "idx")) {
                Some("major") => Some("+mj-lt".into()),
                Some("minor") => Some("+mn-lt".into()),
                _ => child(tx, "font")
                    .and_then(|f| child(f, "latin"))
                    .and_then(|l| attr(l, "typeface"))
                    .map(String::from),
            };
            // The colour after the font; else the font reference's.
            part.text.fill = Color::parse_in(tx)
                .or_else(|| font_ref.and_then(Color::parse_in))
                .map(Fill::Solid);
        }
        if let Some(tc) = child(node, "tcStyle") {
            if let Some(bdr) = child(tc, "tcBdr") {
                part.borders = STYLE_BORDERS.map(|name| {
                    let side = bdr
                        .children()
                        .find(|n| n.is_element() && n.tag_name().name() == name)?;
                    if let Some(ln) = child(side, "ln") {
                        Some(StyleLine::Own(Line::parse(ln, &mut no_pictures)))
                    } else {
                        child(side, "lnRef").map(|r| StyleLine::Ref(style_ref(r)))
                    }
                });
            }
            part.fill = style_fill(tc);
        }
        part
    }
}

/// `a:fill` (own) or `a:fillRef` under `node`.
fn style_fill(node: El) -> Option<StyleFill> {
    if let Some(fill) = child(node, "fill") {
        Fill::parse_in(fill, &mut no_pictures).map(StyleFill::Own)
    } else {
        child(node, "fillRef").map(|r| StyleFill::Ref(style_ref(r)))
    }
}

/// `a:tblStyle`.
#[derive(Clone, Debug)]
pub struct TableStyle {
    pub id: String,
    pub name: String,
    /// `a:tblBg`: under every cell.
    pub background: Option<StyleFill>,
    /// By [`PARTS`] order.
    pub parts: [Option<StylePart>; 13],
}

impl TableStyle {
    fn parse(node: El) -> Self {
        Self {
            id: attr(node, "styleId").unwrap_or("").trim().to_string(),
            name: attr(node, "styleName").unwrap_or("").to_string(),
            background: child(node, "tblBg").and_then(|bg| {
                Fill::parse_in(bg, &mut no_pictures)
                    .map(StyleFill::Own)
                    .or_else(|| child(bg, "fillRef").map(|r| StyleFill::Ref(style_ref(r))))
            }),
            parts: PARTS.map(|(_, name)| {
                node.children()
                    .find(|n| n.is_element() && n.tag_name().name() == name)
                    .map(StylePart::parse)
            }),
        }
    }

    pub fn part(&self, part: Part) -> Option<&StylePart> {
        let i = PARTS.iter().position(|(p, _)| *p == part)?;
        self.parts[i].as_ref()
    }
}

/// `ppt/tableStyles.xml`.
#[derive(Clone, Debug, Default)]
pub struct TableStyles {
    /// `def`: the style PowerPoint gives new tables.
    pub default: Option<String>,
    pub styles: Vec<TableStyle>,
}

impl TableStyles {
    /// The styles of a `tblStyleLst` document; malformed XML reads as none.
    pub fn parse(xml: &str) -> Self {
        let Ok(doc) = opc::parse_xml("tableStyles", xml) else {
            return Self::default();
        };
        let root = doc.root_element();
        Self {
            default: attr(root, "def").map(|d| d.trim().to_string()),
            styles: children(root, "tblStyle").map(TableStyle::parse).collect(),
        }
    }

    fn built_in() -> &'static TableStyles {
        static BUILT_IN_STYLES: std::sync::OnceLock<TableStyles> = std::sync::OnceLock::new();
        BUILT_IN_STYLES.get_or_init(|| TableStyles::parse(BUILT_IN))
    }

    /// The style a table with `id` is drawn in: the file's, else a
    /// built-in one; no id means "No Style, Table Grid".
    pub fn get(&self, id: Option<&str>) -> Option<&TableStyle> {
        let id = id.unwrap_or(TABLE_GRID);
        let find = |s: &TableStyle| s.id.eq_ignore_ascii_case(id);
        self.styles
            .iter()
            .find(|s| find(s))
            .or_else(|| Self::built_in().styles.iter().find(|s| find(s)))
    }
}

// ---------------------------------------------------------------- resolved

/// A cell as drawn: where it sits in the grid and what the style gives it.
#[derive(Clone, Debug)]
pub struct PlacedCell<'t> {
    pub row: usize,
    pub col: usize,
    pub rows: usize,
    pub cols: usize,
    pub cell: &'t Cell,
    /// The cell's own fill, else the style's.
    pub fill: Option<StyleFill>,
    /// What the style gives the cell's text.
    pub text: RunProps,
    /// Top-left to bottom-right, bottom-left to top-right.
    pub diagonals: [Option<StyleLine>; 2],
}

/// A table with its style applied.
#[derive(Clone, Debug)]
pub struct Resolved<'t> {
    /// The cells that draw (merged cells are covered), in row order.
    pub cells: Vec<PlacedCell<'t>>,
    /// `rows + 1` grid lines of `cols` edges, top to bottom; None draws
    /// nothing (no border, or inside a merged cell).
    pub horizontal: Vec<Vec<Option<StyleLine>>>,
    /// `rows` rows of `cols + 1` edges, left to right.
    pub vertical: Vec<Vec<Option<StyleLine>>>,
    /// The table's own fill, else the style's background.
    pub background: Option<StyleFill>,
}

/// An inclusive region of the grid: rows `r0..=r1`, columns `c0..=c1`.
#[derive(Clone, Copy)]
struct Region {
    r0: usize,
    r1: usize,
    c0: usize,
    c1: usize,
}

/// The regions each part of the style covers in a `rows` × `cols` table.
fn regions(part: Part, flags: TableFlags, rows: usize, cols: usize) -> Vec<Region> {
    let (last_r, last_c) = (rows - 1, cols - 1);
    let row = |r| Region {
        r0: r,
        r1: r,
        c0: 0,
        c1: last_c,
    };
    let col = |c| Region {
        r0: 0,
        r1: last_r,
        c0: c,
        c1: c,
    };
    let cell = |r, c| Region {
        r0: r,
        r1: r,
        c0: c,
        c1: c,
    };
    // Band rows and columns, and their parity (0 for band 1).
    let band_rows = || {
        let first = usize::from(flags.first_row);
        let end = if flags.last_row { last_r } else { rows };
        (first..end.max(first)).map(move |r| (r, (r - first) % 2))
    };
    let band_cols = || {
        let first = usize::from(flags.first_col);
        let end = if flags.last_col { last_c } else { cols };
        (first..end.max(first)).map(move |c| (c, (c - first) % 2))
    };
    match part {
        Part::WholeTable => vec![Region {
            r0: 0,
            r1: last_r,
            c0: 0,
            c1: last_c,
        }],
        Part::Band1H | Part::Band2H if flags.band_row => {
            let parity = usize::from(part == Part::Band2H);
            band_rows()
                .filter(|&(_, p)| p == parity)
                .map(|(r, _)| row(r))
                .collect()
        }
        Part::Band1V | Part::Band2V if flags.band_col => {
            let parity = usize::from(part == Part::Band2V);
            band_cols()
                .filter(|&(_, p)| p == parity)
                .map(|(c, _)| col(c))
                .collect()
        }
        Part::LastCol if flags.last_col => vec![col(last_c)],
        Part::FirstCol if flags.first_col => vec![col(0)],
        Part::LastRow if flags.last_row => vec![row(last_r)],
        Part::FirstRow if flags.first_row => vec![row(0)],
        Part::SouthEast if flags.last_row && flags.last_col => vec![cell(last_r, last_c)],
        Part::SouthWest if flags.last_row && flags.first_col => vec![cell(last_r, 0)],
        Part::NorthEast if flags.first_row && flags.last_col => vec![cell(0, last_c)],
        Part::NorthWest if flags.first_row && flags.first_col => vec![cell(0, 0)],
        _ => Vec::new(),
    }
}

impl Table {
    /// The table drawn in `style`; None when it has no rows or columns.
    pub fn resolve(&self, style: Option<&TableStyle>) -> Option<Resolved<'_>> {
        let (rows, cols) = (self.rows.len(), self.columns.len());
        if rows == 0 || cols == 0 {
            return None;
        }
        // Each grid slot's style fill, text and diagonals, before merges.
        let mut fills: Vec<Option<StyleFill>> = vec![None; rows * cols];
        let mut texts: Vec<RunProps> = vec![RunProps::default(); rows * cols];
        let mut diagonals: Vec<[Option<StyleLine>; 2]> = vec![Default::default(); rows * cols];
        let mut horizontal: Vec<Vec<Option<StyleLine>>> = vec![vec![None; cols]; rows + 1];
        let mut vertical: Vec<Vec<Option<StyleLine>>> = vec![vec![None; cols + 1]; rows];

        for (i, &(part, _)) in PARTS.iter().enumerate() {
            let Some(sp) = style.and_then(|s| s.parts[i].as_ref()) else {
                continue;
            };
            for reg in regions(part, self.flags, rows, cols) {
                for r in reg.r0..=reg.r1 {
                    for c in reg.c0..=reg.c1 {
                        let k = r * cols + c;
                        if sp.fill.is_some() {
                            fills[k] = sp.fill.clone();
                        }
                        texts[k] = sp.text.over(&texts[k]);
                        for (d, side) in [TL_BR, BL_TR].into_iter().enumerate() {
                            if sp.borders[side].is_some() {
                                diagonals[k][d] = sp.borders[side].clone();
                            }
                        }
                    }
                }
                let b = &sp.borders;
                let set = |slot: &mut Option<StyleLine>, side: usize| {
                    if b[side].is_some() {
                        *slot = b[side].clone();
                    }
                };
                for c in reg.c0..=reg.c1 {
                    set(&mut horizontal[reg.r0][c], TOP);
                    set(&mut horizontal[reg.r1 + 1][c], BOTTOM);
                    for line in horizontal.iter_mut().take(reg.r1 + 1).skip(reg.r0 + 1) {
                        set(&mut line[c], INSIDE_H);
                    }
                }
                for line in vertical.iter_mut().take(reg.r1 + 1).skip(reg.r0) {
                    set(&mut line[reg.c0], LEFT);
                    set(&mut line[reg.c1 + 1], RIGHT);
                    for slot in line.iter_mut().take(reg.c1 + 1).skip(reg.c0 + 1) {
                        set(slot, INSIDE_V);
                    }
                }
            }
        }

        // The cells that draw: each one not covered by an earlier cell's
        // span, spanning as far as the grid allows.
        let mut covered = vec![false; rows * cols];
        let mut cells = Vec::new();
        for (r, row) in self.rows.iter().enumerate() {
            for (c, cell) in row.cells.iter().enumerate() {
                if covered[r * cols + c] {
                    continue;
                }
                let (nr, nc) = if cell.merged {
                    (1, 1)
                } else {
                    (cell.row_span.min(rows - r), cell.grid_span.min(cols - c))
                };
                for rr in r..r + nr {
                    for cc in c..c + nc {
                        covered[rr * cols + cc] = true;
                    }
                }
                let k = r * cols + c;
                let own = &cell.props.borders;
                let mut diag = diagonals[k].clone();
                for (d, side) in [4, 5].into_iter().enumerate() {
                    if let Some(line) = &own[side] {
                        diag[d] = Some(StyleLine::Own(line.clone()));
                    }
                }
                cells.push(PlacedCell {
                    row: r,
                    col: c,
                    rows: nr,
                    cols: nc,
                    cell,
                    fill: cell
                        .props
                        .fill
                        .clone()
                        .map(StyleFill::Own)
                        .or_else(|| fills[k].clone()),
                    text: texts[k].clone(),
                    diagonals: diag,
                });
            }
        }

        // The cells' own borders: an inner edge takes the upper cell's
        // bottom and the left cell's right; the outline each cell's side.
        for pc in &cells {
            let own = &pc.cell.props.borders;
            let (r_end, c_end) = (pc.row + pc.rows, pc.col + pc.cols);
            let line = |i: usize| own[i].clone().map(StyleLine::Own);
            if let Some(l) = line(3) {
                horizontal[r_end][pc.col..c_end].fill(Some(l));
            }
            if pc.row == 0
                && let Some(l) = line(2)
            {
                horizontal[0][pc.col..c_end].fill(Some(l));
            }
            for v in vertical.iter_mut().take(r_end).skip(pc.row) {
                if let Some(l) = line(1) {
                    v[c_end] = Some(l);
                }
                if pc.col == 0
                    && let Some(l) = line(0)
                {
                    v[0] = Some(l);
                }
            }
        }
        // Nothing inside a merged cell.
        for pc in &cells {
            for h in horizontal
                .iter_mut()
                .take(pc.row + pc.rows)
                .skip(pc.row + 1)
            {
                for slot in h.iter_mut().skip(pc.col).take(pc.cols) {
                    *slot = None;
                }
            }
            for v in vertical.iter_mut().skip(pc.row).take(pc.rows) {
                for slot in v.iter_mut().take(pc.col + pc.cols).skip(pc.col + 1) {
                    *slot = None;
                }
            }
        }

        Some(Resolved {
            cells,
            horizontal,
            vertical,
            background: self
                .fill
                .clone()
                .map(StyleFill::Own)
                .or_else(|| style.and_then(|s| s.background.clone())),
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    fn table(xml: &str) -> Table {
        let xml = format!("<a:tbl {NS}>{xml}</a:tbl>");
        let doc = roxmltree::Document::parse(&xml).unwrap();
        Table::parse(doc.root_element(), &mut no_pictures)
    }

    fn width(line: &Option<StyleLine>) -> Option<f32> {
        match line {
            Some(StyleLine::Own(l)) => l.width,
            _ => None,
        }
    }

    fn grid(rows: usize, cols: usize, flags: &str) -> String {
        let cols_xml = "<a:gridCol w=\"1270000\"/>".repeat(cols);
        let row = format!("<a:tr h=\"370840\">{}</a:tr>", "<a:tc/>".repeat(cols));
        format!(
            "<a:tblPr {flags}><a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId></a:tblPr><a:tblGrid>{cols_xml}</a:tblGrid>{}",
            row.repeat(rows)
        )
    }

    #[test]
    fn grid_rows_and_cells() {
        let t = table(
            r#"<a:tblPr firstRow="1" bandRow="1"/><a:tblGrid><a:gridCol w="1905000"/><a:gridCol w="1905000"/></a:tblGrid>
            <a:tr h="12700"><a:tc gridSpan="2"><a:txBody><a:bodyPr/><a:p><a:r><a:t>x</a:t></a:r></a:p></a:txBody><a:tcPr marL="254000" anchor="ctr"><a:lnR w="25400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnR><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></a:tcPr></a:tc><a:tc hMerge="1"/><a:tc/></a:tr>
            <a:tr h="-5"/>"#,
        );
        assert_eq!(t.columns, [150.0, 150.0]);
        assert!(t.flags.first_row && t.flags.band_row && !t.flags.last_col);
        assert_eq!(t.style_id, None);
        assert_eq!(t.rows[0].height, 1.0);
        // The cell beyond the grid is dropped; a short row is filled.
        assert_eq!(t.rows[0].cells.len(), 2);
        assert_eq!(t.rows[1].cells.len(), 2);
        assert_eq!(t.rows[1].height, 0.0);
        let c = &t.rows[0].cells[0];
        assert_eq!((c.grid_span, c.row_span), (2, 1));
        assert_eq!(c.props.margins[0], Some(20.0));
        assert_eq!(c.props.anchor, Some(Anchor::Center));
        assert_eq!(c.props.borders[1].as_ref().unwrap().width, Some(2.0));
        assert!(matches!(c.props.fill, Some(Fill::Solid(_))));
        assert!(t.rows[0].cells[1].merged);
    }

    #[test]
    fn style_parts_layer_by_region() {
        // probe-tables slide 2: every option but banded rows.
        let t = table(&grid(
            5,
            4,
            r#"firstRow="1" lastRow="1" firstCol="1" lastCol="1" bandCol="1""#,
        ));
        let styles = TableStyles::default();
        let style = styles.get(t.style_id.as_deref()).unwrap();
        assert_eq!(style.name, "Medium Style 2 - Accent 1");
        let r = t.resolve(Some(style)).unwrap();
        // The header's bottom and the total row's top are 3 pt, other
        // inner lines 1 pt.
        assert_eq!(width(&r.horizontal[1][2]), Some(3.0));
        assert_eq!(width(&r.horizontal[4][2]), Some(3.0));
        assert_eq!(width(&r.horizontal[2][2]), Some(1.0));
        assert_eq!(width(&r.vertical[2][1]), Some(1.0));
        // Column bands start after the first column: column 1 is band 1
        // (tinted 40 %), column 2 band 2 (the whole table's 20 %).
        let fill_tint = |row: usize, col: usize| {
            let c = r
                .cells
                .iter()
                .find(|c| c.row == row && c.col == col)
                .unwrap();
            match &c.fill {
                Some(StyleFill::Own(Fill::Solid(color))) => color.transforms.tint,
                _ => panic!("no fill"),
            }
        };
        assert_eq!(fill_tint(2, 1), Some(0.4));
        assert_eq!(fill_tint(2, 2), Some(0.2));
        assert_eq!(fill_tint(2, 0), None);
        assert_eq!(fill_tint(0, 2), None);
        // Header text is bold over the whole table's font.
        let head = &r.cells[1];
        assert_eq!(head.text.bold, Some(true));
        assert_eq!(head.text.latin.as_deref(), Some("+mn-lt"));
        assert_eq!(r.cells[4].text.bold, Some(true)); // first column
        assert_eq!(r.cells[5].text.bold, None);
    }

    #[test]
    fn own_borders_and_merges() {
        let red = r#"<a:solidFill><a:srgbClr val="C00000"/></a:solidFill>"#;
        let t = table(&format!(
            r#"<a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="12700"/><a:gridCol w="12700"/><a:gridCol w="12700"/></a:tblGrid>
            <a:tr h="0"><a:tc gridSpan="2"/><a:tc hMerge="1"/><a:tc/></a:tr>
            <a:tr h="0"><a:tc rowSpan="2"><a:tcPr><a:lnR w="28575">{red}</a:lnR></a:tcPr></a:tc><a:tc><a:tcPr><a:lnT w="38100">{red}</a:lnT><a:lnL w="38100">{red}</a:lnL></a:tcPr></a:tc><a:tc><a:tcPr><a:lnR w="25400">{red}</a:lnR></a:tcPr></a:tc></a:tr>
            <a:tr h="0"><a:tc vMerge="1"/><a:tc><a:tcPr><a:lnB w="25400">{red}</a:lnB></a:tcPr></a:tc><a:tc/></a:tr>"#
        ));
        let styles = TableStyles::default();
        let r = t.resolve(styles.get(None)).unwrap();
        // No id: the table grid, 1 pt everywhere.
        assert_eq!(width(&r.horizontal[0][2]), Some(1.0));
        assert_eq!(r.cells.len(), 7);
        assert_eq!((r.cells[0].rows, r.cells[0].cols), (1, 2));
        assert_eq!((r.cells[2].rows, r.cells[2].cols), (2, 1));
        // Inside the merges: nothing.
        assert!(r.vertical[0][1].is_none());
        assert!(r.horizontal[2][0].is_none());
        // The left cell's right border spans its rows; the lower cell's
        // top and the right cell's left are ignored.
        assert_eq!(width(&r.vertical[1][1]), Some(2.25));
        assert_eq!(width(&r.vertical[2][1]), Some(2.25));
        assert_eq!(width(&r.horizontal[1][1]), Some(1.0));
        // The outline takes a cell's own side; the bottom one too.
        assert_eq!(width(&r.vertical[1][3]), Some(2.0));
        assert_eq!(width(&r.horizontal[3][1]), Some(2.0));
    }

    #[test]
    fn style_with_references_and_corners() {
        let xml = format!(
            r#"<a:tblStyleLst {NS} def="{{X}}"><a:tblStyle styleId="{{X}}" styleName="T"><a:tblBg><a:fillRef idx="2"><a:schemeClr val="accent1"/></a:fillRef></a:tblBg>
            <a:wholeTbl><a:tcStyle><a:tcBdr><a:insideV><a:lnRef idx="1"><a:schemeClr val="accent1"/></a:lnRef></a:insideV></a:tcBdr></a:tcStyle></a:wholeTbl>
            <a:firstCol><a:tcTxStyle b="on" i="off"/><a:tcStyle><a:tcBdr><a:right><a:ln w="25400"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln></a:right></a:tcBdr></a:tcStyle></a:firstCol>
            <a:nwCell><a:tcStyle><a:tcBdr><a:right><a:ln><a:noFill/></a:ln></a:right></a:tcBdr></a:tcStyle></a:nwCell>
            </a:tblStyle></a:tblStyleLst>"#
        );
        let styles = TableStyles::parse(&xml);
        assert_eq!(styles.default.as_deref(), Some("{X}"));
        let style = styles.get(Some("{x}")).unwrap();
        assert!(matches!(
            style.background,
            Some(StyleFill::Ref(StyleRef { index: 2, .. }))
        ));
        let mut t = table(&grid(3, 3, r#"firstRow="1" firstCol="1""#));
        t.style_id = Some("{X}".into());
        let r = t.resolve(Some(style)).unwrap();
        assert!(matches!(r.vertical[0][2], Some(StyleLine::Ref(_))));
        assert_eq!(width(&r.vertical[1][1]), Some(2.0));
        // The north-west corner's right side has no fill.
        assert!(matches!(
            &r.vertical[0][1],
            Some(StyleLine::Own(Line {
                fill: Some(Fill::None),
                ..
            }))
        ));
        assert_eq!(r.cells[3].text.bold, Some(true));
        assert_eq!(r.cells[3].text.italic, Some(false));
        assert!(matches!(r.background, Some(StyleFill::Ref(_))));
        // An unknown id and malformed XML: no style.
        assert!(styles.get(Some("{nope}")).is_none());
        assert!(TableStyles::parse("<a").styles.is_empty());
    }

    #[test]
    fn empty_and_hostile_tables() {
        assert!(table("").resolve(None).is_none());
        let t = table(
            r#"<a:tblGrid><a:gridCol w="NaN"/></a:tblGrid><a:tr h="1e400"><a:tc gridSpan="99999999" rowSpan="-1"/></a:tr>"#,
        );
        let r = t.resolve(None).unwrap();
        assert_eq!(t.columns, [0.0]);
        assert_eq!((r.cells[0].rows, r.cells[0].cols), (1, 1));
        // A grid of 1000 columns keeps 100 rows.
        let wide = format!(
            "<a:tblGrid>{}</a:tblGrid>{}",
            "<a:gridCol w=\"1\"/>".repeat(1200),
            "<a:tr/>".repeat(150)
        );
        let t = table(&wide);
        assert_eq!((t.columns.len(), t.rows.len()), (1000, 100));
    }
}
