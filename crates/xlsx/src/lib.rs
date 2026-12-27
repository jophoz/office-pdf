//! SpreadsheetML reader for the XLSX converter (roadmap X1), the number
//! formatter ([`numfmt`], X2), the header and footer codes ([`headfoot`],
//! X5) and the sheets' pictures and charts ([`drawing`]).
//!
//! [`Workbook::from_bytes`] (or [`Workbook::read`]) reads a package through
//! `opc` (which caps part sizes): `xl/workbook.xml` (sheets, defined names,
//! `date1904`), the shared string table, `styles.xml`, the theme and every
//! worksheet. Values are the cached results Excel wrote (`<v>`); cell
//! formulas are not evaluated ([`formula`] works out only those of
//! conditional formatting). Colours stay as written: resolving them is X4.
//!
//! Malformed input never panics. A missing or unreadable workbook part is an
//! error; a missing styles, strings or theme part reads as empty, and a
//! sheet whose part is missing or not XML is kept empty with
//! [`Sheet::error`] saying why.

pub mod conditional;
pub mod drawing;
pub mod formula;
pub mod header_pictures;
pub mod headfoot;
pub mod numfmt;
pub mod refs;
pub mod sheet;
pub mod strings;
pub mod styles;
pub mod table;
mod xml;

use std::io::{Read, Seek};
use std::sync::Arc;

use drawingml::Theme;
use drawingml::props::StyleMatrix;
use opc::{Limits, Package};

pub use refs::{CellRange, CellRef};
pub use sheet::{Cell, CellValue, SheetData};
pub use strings::{RichText, Run};
pub use styles::{Color, ColorKind, Styles};

use crate::xml::{attr, bool_attr, child, children, rel_id, u32_attr};

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum SheetState {
    #[default]
    Visible,
    Hidden,
    /// Hidden so that only code can show it again.
    VeryHidden,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SheetKind {
    Worksheet,
    /// A sheet that is one chart (its drawing is read later).
    Chartsheet,
    /// A dialog or macro sheet: not printed.
    Other,
}

#[derive(Clone, Debug)]
pub struct Sheet {
    pub name: String,
    pub state: SheetState,
    pub kind: SheetKind,
    /// The sheet's part, as resolved from the workbook's relationships.
    pub part: Option<String>,
    pub data: SheetData,
    /// The drawing part (`xl/drawings/drawingN.xml`), when the sheet has one.
    pub drawing: Option<String>,
    /// The printed pictures of the drawing part.
    pub pictures: Vec<drawing::SheetPicture>,
    /// The printed charts of the drawing part.
    pub charts: Vec<drawing::SheetChart>,
    /// The printed shapes, connectors and groups of the drawing part.
    pub shapes: Vec<drawing::SheetShape>,
    /// The pictures of the headers and footers (`&G`).
    pub header_pictures: Vec<header_pictures::HeaderPicture>,
    /// Why the part could not be read, when it could not.
    pub error: Option<String>,
}

/// A `definedName`.
#[derive(Clone, Debug, PartialEq)]
pub struct DefinedName {
    pub name: String,
    /// The sheet (index into [`Workbook::sheets`]) the name is local to.
    pub local_sheet: Option<usize>,
    pub hidden: bool,
    pub formula: String,
}

#[derive(Clone, Debug)]
pub struct Workbook {
    pub sheets: Vec<Sheet>,
    pub styles: Styles,
    /// The package's theme, or Office's defaults (no colours) without one.
    pub theme: Theme,
    /// The theme's style matrix (`a:fmtScheme`), which shapes' style
    /// references pick fills and outlines from.
    pub theme_styles: StyleMatrix,
    pub shared_strings: Vec<Arc<RichText>>,
    pub defined_names: Vec<DefinedName>,
    /// Serial dates count from 1904-01-01 instead of 1899-12-30.
    pub date1904: bool,
}

#[derive(Debug)]
pub enum Error {
    Package(opc::Error),
    /// The package is not a workbook (no `workbook` root).
    NotAWorkbook(String),
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Error::Package(e) => e.fmt(f),
            Error::NotAWorkbook(part) => write!(f, "{part} is not a SpreadsheetML workbook"),
        }
    }
}

impl std::error::Error for Error {}

impl From<opc::Error> for Error {
    fn from(e: opc::Error) -> Self {
        Self::Package(e)
    }
}

/// The last segment of a relationship type, which transitional
/// (`schemas.openxmlformats.org`) and strict (`purl.oclc.org`) share.
fn rel_kind(rel_type: &str) -> &str {
    rel_type.rsplit('/').next().unwrap_or(rel_type)
}

impl Workbook {
    /// Read a workbook from the bytes of an `.xlsx`.
    pub fn from_bytes(bytes: Vec<u8>, limits: Limits) -> Result<Self, Error> {
        Self::read(&Package::from_bytes(bytes, limits)?)
    }

    /// Read a workbook from an open package.
    pub fn read<R: Read + Seek>(pkg: &Package<R>) -> Result<Self, Error> {
        let main = pkg.main_part()?;
        let xml = pkg.required_text(&main)?;
        let doc = opc::parse_xml(&main, &xml)?;
        let root = doc.root_element();
        if root.tag_name().name() != "workbook" {
            return Err(Error::NotAWorkbook(main));
        }
        let rels = pkg.relationships(&main)?;
        let related = |kind: &str| {
            rels.iter()
                .find(|r| !r.external && rel_kind(&r.rel_type) == kind)
                .map(|r| r.target.clone())
        };

        let styles = match related("styles") {
            Some(part) => read_part(pkg, &part, Styles::parse)?.unwrap_or_default(),
            None => Styles::default(),
        };
        let shared_strings: Vec<Arc<RichText>> = match related("sharedStrings") {
            Some(part) => read_part(pkg, &part, strings::parse_shared_strings)?
                .unwrap_or_default()
                .into_iter()
                .map(Arc::new)
                .collect(),
            None => Vec::new(),
        };
        let (theme, theme_styles) = match related("theme") {
            Some(part) => pkg
                .text(&part)?
                .map(|xml| (Theme::parse(&xml, None, None), StyleMatrix::parse(&xml)))
                .unwrap_or_default(),
            None => Default::default(),
        };

        let date1904 = child(root, "workbookPr")
            .and_then(|p| bool_attr(p, "date1904"))
            .unwrap_or(false);

        let mut sheets = Vec::new();
        for s in child(root, "sheets")
            .into_iter()
            .flat_map(|n| children(n, "sheet"))
        {
            let rel = rel_id(s).and_then(|id| rels.iter().find(|r| r.id == id && !r.external));
            let kind = match rel.map(|r| rel_kind(&r.rel_type)) {
                Some("worksheet") | None => SheetKind::Worksheet,
                Some("chartsheet") => SheetKind::Chartsheet,
                Some(_) => SheetKind::Other,
            };
            let mut sheet = Sheet {
                name: attr(s, "name").unwrap_or("").to_string(),
                state: match attr(s, "state") {
                    Some("hidden") => SheetState::Hidden,
                    Some("veryHidden") => SheetState::VeryHidden,
                    _ => SheetState::Visible,
                },
                kind,
                part: rel.map(|r| r.target.clone()),
                data: SheetData::default(),
                drawing: None,
                pictures: Vec::new(),
                charts: Vec::new(),
                shapes: Vec::new(),
                header_pictures: Vec::new(),
                error: None,
            };
            if kind == SheetKind::Worksheet {
                read_sheet(pkg, &shared_strings, &mut sheet)?;
            }
            sheets.push(sheet);
        }

        let defined_names = child(root, "definedNames")
            .into_iter()
            .flat_map(|n| children(n, "definedName"))
            .filter_map(|n| {
                Some(DefinedName {
                    name: attr(n, "name")?.to_string(),
                    local_sheet: u32_attr(n, "localSheetId")
                        .map(|i| i as usize)
                        .filter(|i| *i < sheets.len()),
                    hidden: bool_attr(n, "hidden").unwrap_or(false),
                    formula: n.text().unwrap_or("").trim().to_string(),
                })
            })
            .collect();

        Ok(Self {
            sheets,
            styles,
            theme,
            theme_styles,
            shared_strings,
            defined_names,
            date1904,
        })
    }

    /// A defined name local to `sheet`, else the workbook-wide one.
    /// Names compare case-insensitively, as in Excel.
    pub fn defined_name(&self, name: &str, sheet: usize) -> Option<&DefinedName> {
        let mut named = self
            .defined_names
            .iter()
            .filter(|d| d.name.eq_ignore_ascii_case(name));
        let local = named.clone().find(|d| d.local_sheet == Some(sheet));
        local.or_else(|| named.find(|d| d.local_sheet.is_none()))
    }

    /// The print area of `sheet` (`_xlnm.Print_Area`): its ranges on that
    /// sheet, `None` when it has none.
    pub fn print_area(&self, sheet: usize) -> Option<Vec<CellRange>> {
        let areas = self.areas_on(self.defined_name("_xlnm.Print_Area", sheet)?, sheet);
        (!areas.is_empty()).then_some(areas)
    }

    /// The rows and columns repeated on every printed page
    /// (`_xlnm.Print_Titles`): `(rows, cols)`, each a whole-row or
    /// whole-column range.
    pub fn print_titles(&self, sheet: usize) -> (Option<CellRange>, Option<CellRange>) {
        let Some(name) = self.defined_name("_xlnm.Print_Titles", sheet) else {
            return (None, None);
        };
        let areas = self.areas_on(name, sheet);
        (
            areas.iter().find(|r| r.whole_rows()).copied(),
            areas.iter().find(|r| r.whole_cols()).copied(),
        )
    }

    /// The ranges of `name` on `sheet`: those naming it, or unqualified.
    fn areas_on(&self, name: &DefinedName, sheet: usize) -> Vec<CellRange> {
        let sheet_name = self.sheets.get(sheet).map(|s| s.name.to_lowercase());
        refs::formula_areas(&name.formula)
            .into_iter()
            .filter(|(on, _)| {
                on.as_ref()
                    .is_none_or(|n| sheet_name.as_ref() == Some(&n.to_lowercase()))
            })
            .map(|(_, r)| r)
            .collect()
    }
}

/// Parse an optional part with `parse`, `None` when the package lacks it.
fn read_part<R: Read + Seek, T>(
    pkg: &Package<R>,
    part: &str,
    parse: impl FnOnce(roxmltree::Node) -> T,
) -> Result<Option<T>, Error> {
    let Some(xml) = pkg.text(part)? else {
        return Ok(None);
    };
    let doc = opc::parse_xml(part, &xml)?;
    Ok(Some(parse(doc.root_element())))
}

/// Read a worksheet part into `sheet`. A missing or malformed part leaves
/// the sheet empty with `error` set; a size limit is still an error.
fn read_sheet<R: Read + Seek>(
    pkg: &Package<R>,
    shared: &[Arc<RichText>],
    sheet: &mut Sheet,
) -> Result<(), Error> {
    let Some(part) = sheet.part.clone() else {
        sheet.error = Some("no worksheet relationship".into());
        return Ok(());
    };
    let xml = match pkg.text(&part) {
        Ok(Some(xml)) => xml,
        Ok(None) => {
            sheet.error = Some(format!("missing part {part}"));
            return Ok(());
        }
        Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
        Err(e) => {
            sheet.error = Some(e.to_string());
            return Ok(());
        }
    };
    let doc = match opc::parse_xml(&part, &xml) {
        Ok(doc) => doc,
        Err(e) => {
            sheet.error = Some(e.to_string());
            return Ok(());
        }
    };
    sheet.data = SheetData::parse(doc.root_element(), shared);
    let needs_rels = sheet.data.drawing_rel.is_some()
        || sheet.data.header_drawing_rel.is_some()
        || !sheet.data.table_rels.is_empty();
    let rels = if needs_rels {
        pkg.relationships(&part)?
    } else {
        Vec::new()
    };
    let target = |id: &str| {
        rels.iter()
            .find(|r| r.id == id && !r.external)
            .map(|r| r.target.clone())
    };
    if let Some(id) = &sheet.data.drawing_rel {
        sheet.drawing = target(id);
    }
    if let Some(part) = sheet.data.header_drawing_rel.as_deref().and_then(target) {
        // A damaged VML drawing loses the header pictures, not the sheet.
        match header_pictures::read(pkg, &part) {
            Ok(pictures) => sheet.header_pictures = pictures,
            Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
            Err(_) => {}
        }
    }
    for id in &sheet.data.table_rels {
        // A damaged table loses its formatting, not the sheet.
        let Some(part) = target(id) else { continue };
        let xml = match pkg.text(&part) {
            Ok(Some(xml)) => xml,
            Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
            _ => continue,
        };
        if let Ok(doc) = opc::parse_xml(&part, &xml)
            && let Some(table) = table::Table::parse(doc.root_element())
        {
            sheet.data.tables.push(table);
        }
    }
    if let Some(part) = &sheet.drawing {
        // A damaged drawing loses its pictures, not the sheet.
        match drawing::read_pictures(pkg, part) {
            Ok(pictures) => sheet.pictures = pictures,
            Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
            Err(_) => {}
        }
        match drawing::read_charts(pkg, part) {
            Ok(charts) => sheet.charts = charts,
            Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
            Err(_) => {}
        }
        match drawing::read_shapes(pkg, part) {
            Ok(shapes) => sheet.shapes = shapes,
            Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
            Err(_) => {}
        }
    }
    Ok(())
}
