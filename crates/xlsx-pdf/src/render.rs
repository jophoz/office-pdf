//! Drawing a sheet's cells (roadmap X4): fills, text and borders, page by
//! page, as Excel prints them. The placement rules come from
//! `xlsx/probe-cells` (docs/MEASUREMENTS.md, "Desenho das células").

use std::cell::RefCell;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::time::Duration;

use drawingml::{ImageEmbedder, Theme};
use office_fonts::metrics::HintedAdvances;
use office_fonts::table::FontTable;
use office_fonts::{EmbeddedFonts, FontContext, FontEntry, FontIndex, FontSetup, register_font};
use opc::guard::Deadline;
use pdf_out::canvas::Content;
use pdf_out::document::{DocumentWriter, Metadata, PageResources};
use pdf_out::shading::{AxialGradient, GradientFunction, write_axial_pattern};
use pdf_out::tiling::{write_image_tiling, write_rgb_image};
use pdf_writer::types::ColorSpaceOperand;
use pdf_writer::{Name, Ref};
use text_layout::{Align, BreakRules, LineBox, ParagraphStyle, Span, draw_paragraph, layout};
use xlsx::drawing::{Anchor, Marker};
use xlsx::numfmt::{self, FormatColor, Locale, Part};
use xlsx::sheet::SheetData;
use xlsx::styles::{
    Alignment, BorderStyle, Edge, Fill, Font, FontScheme, HAlign, Underline, VAlign,
};
use xlsx::{Cell, CellRange, CellRef, CellValue, SheetKind, SheetState, Styles, Workbook};

use crate::chart::{ChartText, WorkbookScheme};
use crate::color::{self, Role};
use crate::conditional::{Bar, Marks};
use crate::error::{DEFAULT_MAX_PAGES, Error, guard};
use crate::grid::{FontMetrics, Grid, PRINT_DPI};
use crate::headfoot::{self, Fields, HeaderImage, Normal, PageNumber};
use crate::headings;
use crate::page::{self, Block, Layout, Sizes, Titles};
use crate::pattern::{self, Tile};
use drawingml_pdf::paint::Painter;
use drawingml_pdf::place::Placement;

/// Blank between a cell's edge and its text, on either side:
/// `⌈MDW / 4⌉ + 4` printer pixels, with the maximum digit width of the
/// text's own font at 600 dpi (Calibri 13 px at 8 pt to 68 at 60, Arial 14
/// to 74, the same for any text length; docs/MEASUREMENTS.md, "Desenho das
/// células"). Aptos Narrow 11 gives 16 (1.92 pt). In grid units at the
/// sheet's print `scale`, like [`line_box`].
pub(crate) fn text_pad(metrics: &FontMetrics, size: f32, scale: f32) -> f32 {
    let mdw = metrics.with_size(size * scale).max_digit_width(PRINT_DPI);
    (mdw.div_ceil(4) + 4) as f32 * PX / scale
}

impl Shown {
    /// The style of the text's first run, whose font sets the cell's
    /// padding ([`text_pad`]).
    fn first_style(&self) -> Option<&TextStyle> {
        match self {
            Shown::Text(runs) => runs.first().map(|(_, s)| s),
            Shown::Value { style, .. } => Some(style),
        }
    }
}

/// Most copies of a cell's text that `fill` alignment repeats: a zero-width
/// character would otherwise repeat without end.
const MAX_FILL_COPIES: usize = 1024;

/// From a top-aligned cell's edge to the text's external leading (4 printer
/// pixels; the ascent follows the leading).
const TOP_PAD: f32 = 0.48;
/// Text is clipped this far inside the cell's edges (inside a thin border).
const EDGE_INSET: f32 = 0.48;
/// How far Excel stretches the page across and down: it lays the page out
/// in printer pixels and maps them to points as if
/// the paper were one pixel narrower and one shorter than it is: A4's 4961
/// by 7016 pixels at 600 dpi fill 595.32 by 841.92 pt as 4960 by 7015, from
/// the top left corner. Cell edges drift 0.1 px per column (+0.83 px over 8
/// columns of `xlsx/probe-center`), text 0.02 pt down 97 pt below the top.
/// A page centred horizontally keeps whole pixels across (`parse-basics`,
/// `probe-pagination`), though centred vertically it stretches down
/// (docs/MEASUREMENTS.md, "Grade impressa").
fn device_stretch(w: f32, h: f32, centered_across: bool) -> (f32, f32) {
    let stretch = |pt: f32| {
        let px = (pt * PRINT_DPI / 72.0).round();
        if px > 1.0 { px / (px - 1.0) } else { 1.0 }
    };
    let sx = if centered_across { 1.0 } else { stretch(w) };
    (sx, stretch(h))
}

/// Centred text that does not wrap sits this many printer pixels right of
/// the middle of its cell, in any font, size, column width and print scale
/// (docs/MEASUREMENTS.md, "Desenho das células"; `xlsx/probe-center`).
const CENTER_SHIFT_PX: f32 = 4.0;
/// Wrapped lines align as if the cell's right edge were this many printer
/// pixels further right (same sources; lines differ by up to a pixel).
const WRAP_RIGHT_PX: f32 = 3.0;

/// Excel's horizontal placement of centred and right aligned lines, over
/// the layout's: unwrapped and centred, the blank on the left half of the
/// room's in whole printer pixels (the half pixel dropped) plus
/// [`CENTER_SHIFT_PX`]; wrapped, the room [`WRAP_RIGHT_PX`] wider on the
/// right, centred the same way without the shift. `px` is one printer pixel
/// in grid units.
pub(crate) fn place_on_pixels(
    para: &mut text_layout::Paragraph,
    align: Align,
    wraps: bool,
    room: f32,
    px: f32,
) {
    for line in &mut para.lines {
        let blank = room - line.width;
        let half = |extra: f32| (((blank / px).round() + extra) / 2.0).floor() * px - blank / 2.0;
        let shift = match (align, wraps) {
            (Align::Center, false) => half(0.0) + CENTER_SHIFT_PX * px,
            (Align::Center, true) => half(WRAP_RIGHT_PX),
            (Align::Right, true) => WRAP_RIGHT_PX * px,
            _ => continue,
        };
        for f in &mut line.fragments {
            f.x += shift;
        }
    }
}

/// One indent level, in spaces of the Normal font at 600 dpi, whatever the
/// cell's own font: 63 printer pixels under Calibri 11 (21 px spaces, in
/// Calibri 11 and 20 and Arial 11 text), 51 under Aptos Narrow 11 (17;
/// `xlsx/probe-fit-fill`, `xlsx/probe-cells`).
const INDENT_SPACES: f32 = 3.0;
/// Printer pixels a font's text line adds to its GDI height (the default
/// row of that font, `grid`).
pub(crate) const LINE_PADDING: f32 = 8.0;

/// Text turned a quarter (`textRotation` 90 or 180), in printer pixels
/// (`xlsx/probe-text-rotation`, docs/MEASUREMENTS.md "Texto girado"): the
/// lines start this much nearer the cell's bottom than the text pad (the
/// top keeps the pad) ...
const QUARTER_BOTTOM_PX: f32 = 7.0;
/// ... and their block is the text height this much wider, on the right.
const QUARTER_BOX_PX: f32 = 5.0;
/// The baseline sits this fraction of the font's ppem towards the descent
/// from where the ascent puts it, in whole pixels.
const QUARTER_SHIFT_PER_PPEM: f32 = 1.0 / 60.0;
/// A slanted cell's sides and fill sit this many printer pixels left of
/// its grid lines (half a thin line; `xlsx/probe-text-rotation`, sheet
/// "Bordas").
const SLANT_SHIFT_PX: f32 = 4.0;
/// Stacked text (`textRotation` 255): bottom aligned, its last baseline
/// sits the GDI descent and this many printer pixels over the cell's
/// bottom (`xlsx/probe-text-rotation`, sheets "Pilha" and "Pilha2").
const STACK_BOTTOM_PX: f32 = 6.0;
/// Oblique text (`textRotation` 1–89 and 91–179), in printer pixels
/// (`xlsx/probe-text-rotation`, sheet "Obliquos"; docs/MEASUREMENTS.md
/// "Texto girado"): bottom aligned, its baseline sits this much nearer the
/// bottom than the text pad (plus a part that grows with the cosine) ...
const OBLIQUE_BOTTOM_PX: f32 = 2.0;
/// ... and top aligned, its box this much further from the top.
const OBLIQUE_TOP_PX: f32 = 2.0;

const PX: f32 = 72.0 / PRINT_DPI;

pub struct Options<'a> {
    pub screen_dpi: f32,
    pub locale: &'a Locale,
    pub font_setup: FontSetup,
    /// What headers and footers show for `&F` and `&Z`.
    pub file_name: Option<&'a str>,
    pub file_path: Option<&'a str>,
    /// The print time for `&D` and `&T`, as an Excel serial date in local
    /// time (the converter does not read the clock); blank when `None`.
    pub now: Option<f64>,
    /// The most pages a job may print.
    pub max_pages: usize,
    /// How long drawing may take; checked between print areas and pages.
    pub timeout: Option<Duration>,
}

impl Default for Options<'static> {
    fn default() -> Self {
        Self {
            screen_dpi: crate::grid::DEFAULT_SCREEN_DPI,
            locale: &numfmt::PT_BR,
            font_setup: FontSetup::from_env(),
            file_name: None,
            file_path: None,
            now: None,
            max_pages: DEFAULT_MAX_PAGES,
            timeout: Some(Duration::from_secs(60)),
        }
    }
}

/// A font the document draws with, by face.
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub(crate) struct FontKey {
    pub name: String,
    pub bold: bool,
    pub italic: bool,
}

/// A cell font resolved: face, size in points (rounded to the printer's
/// pixels, as Excel prints 11 pt at 11.04), colour and decorations.
#[derive(Clone, Debug)]
pub(crate) struct TextStyle {
    pub(crate) key: FontKey,
    pub(crate) size: f32,
    /// The size in the file, before the printer's rounding.
    pub(crate) nominal: f32,
    pub(crate) color: [u8; 3],
    underline: Underline,
    strike: bool,
    /// Measured but not drawn: a number format's `_x` or `?` blank.
    blank: bool,
}

/// A font size as printed at `scale`, in grid units: Excel rounds the
/// scaled size to the printer's pixels (11 pt at 70 % prints at 7.68).
fn printer_size(size: f32, scale: f32) -> f32 {
    (size * scale * PRINT_DPI / 72.0).round().max(1.0) * PX / scale
}

fn font_name(font: &Font, theme: &Theme, normal: &str) -> String {
    match (&font.name, font.scheme) {
        (Some(n), _) if !n.is_empty() => n.clone(),
        (_, Some(FontScheme::Major)) => theme.major.clone(),
        (_, Some(FontScheme::Minor)) => theme.minor.clone(),
        _ => normal.to_string(),
    }
}

pub(crate) fn text_style(
    font: Option<&Font>,
    wb: &Workbook,
    normal: &str,
    scale: f32,
) -> TextStyle {
    let default = Font::default();
    let f = font.unwrap_or(&default);
    TextStyle {
        key: FontKey {
            name: font_name(f, &wb.theme, normal),
            bold: f.bold,
            italic: f.italic,
        },
        size: printer_size(f.size.unwrap_or(11.0), scale),
        nominal: f.size.unwrap_or(11.0),
        color: color::resolve(f.color.as_ref(), Role::Foreground, &wb.styles, &wb.theme),
        underline: f.underline,
        strike: f.strike,
        blank: false,
    }
}

/// A run's style: its `rPr` over the cell's font.
fn run_style(run: &Font, cell: &TextStyle, wb: &Workbook, scale: f32) -> TextStyle {
    TextStyle {
        key: FontKey {
            name: run
                .name
                .clone()
                .filter(|n| !n.is_empty())
                .unwrap_or_else(|| cell.key.name.clone()),
            bold: run.bold,
            italic: run.italic,
        },
        size: run.size.map_or(cell.size, |s| printer_size(s, scale)),
        nominal: run.size.unwrap_or(cell.nominal),
        color: run.color.as_ref().map_or(cell.color, |c| {
            color::resolve(Some(c), Role::Foreground, &wb.styles, &wb.theme)
        }),
        underline: run.underline,
        strike: run.strike,
        blank: false,
    }
}

/// The registered fonts with their grid metrics per em.
pub(crate) struct Fonts {
    entries: Vec<(FontEntry, FontMetrics)>,
    by_key: HashMap<FontKey, usize>,
    /// Faces for characters the cell fonts lack, each with the characters
    /// it draws (`office_fonts::rescue_fonts`: Arial, Cambria Math, Sans
    /// Serif Collection, Segoe UI Symbol …, as Excel picks them).
    rescue: Vec<(FontEntry, HashSet<char>)>,
    /// Each face's `hdmx` records by PDF name: its hinted advances at some
    /// sizes ([`Fonts::device_widths`]).
    hdmx: HashMap<String, HintedAdvances>,
    /// No hinted advances: a size the font's `hdmx` lacks.
    unhinted: HashMap<char, u8>,
}

/// The `hdmx` records of a registered face for `chars`.
fn face_hdmx(entry: &FontEntry, chars: &HashSet<char>) -> HintedAdvances {
    match (&entry.font_path, &entry.embedded_data) {
        (Some(path), _) => office_fonts::metrics::file_hdmx(path, entry.face_index, chars),
        (None, Some(data)) => office_fonts::metrics::data_hdmx(data, entry.face_index, chars),
        (None, None) => Vec::new(),
    }
}

/// Units per point of Excel's text layout: the printer's 600-dpi pixels,
/// in grid units at `scale`. Each advance rounds to them, or comes from the
/// font's `hdmx` (docs/MEASUREMENTS.md "Avanços no Excel").
pub(crate) fn advance_grid(scale: f32) -> f32 {
    scale * PRINT_DPI / 72.0
}

impl Fonts {
    /// `font`'s hinted advances at `size` points as printed: the `hdmx`
    /// record for its 600-dpi ppem, empty when the font has none
    /// ([`Span::device_widths`]).
    pub(crate) fn device_widths(&self, font: &FontEntry, size: f32) -> Option<&HashMap<char, u8>> {
        let ppem = (size * PRINT_DPI / 72.0).round();
        let record = self
            .hdmx
            .get(&font.pdf_name)
            .and_then(|records| records.iter().find(|(p, _)| f32::from(*p) == ppem));
        Some(record.map_or(&self.unhinted, |(_, w)| w))
    }

    /// `key` when it is registered.
    pub(crate) fn known<'k>(&self, key: &'k FontKey) -> Option<&'k FontKey> {
        self.by_key.contains_key(key).then_some(key)
    }

    pub(crate) fn get(&self, key: &FontKey) -> &(FontEntry, FontMetrics) {
        &self.entries[self.by_key[key]]
    }

    /// The face that draws a piece from [`Fonts::pieces`]: the rescue face,
    /// else `key`'s.
    pub(crate) fn face(&self, key: &FontKey, rescue: Option<usize>) -> &FontEntry {
        match rescue.and_then(|i| self.rescue.get(i)) {
            Some((e, _)) => e,
            None => &self.get(key).0,
        }
    }

    /// `text` cut where `key`'s font lacks a character a rescue face draws.
    pub(crate) fn pieces<'t>(&self, text: &'t str, key: &FontKey) -> Vec<(&'t str, Option<usize>)> {
        text_layout::rescue_pieces(text, &self.get(key).0, &self.rescue)
    }

    /// The advance of `text` in `key`'s font at `size`, each piece in the
    /// face that draws it, as the cell lays it out at `scale`.
    fn width(&self, text: &str, key: &FontKey, size: f32, scale: f32) -> f32 {
        let (own, metrics) = self.get(key);
        let spans: Vec<Span> = self
            .pieces(text, key)
            .into_iter()
            .map(|(t, r)| {
                let font = self.face(key, r);
                Span {
                    letter_spacing: crate::grid::synthetic_bold_spacing(own),
                    advance_grid: Some(advance_grid(scale)),
                    device_widths: self.device_widths(font, size * scale),
                    overhang: italic_overhang(metrics, size, scale),
                    ..Span::new(t, font, size)
                }
            })
            .collect();
        layout(&spans, f32::MAX, false, &ParagraphStyle::default())
            .lines
            .first()
            .map_or(0.0, |l| l.width)
    }
}

/// Excel's faces for characters the cell fonts lack: Thai in Tahoma, Han in
/// MS Gothic, Hangul in Malgun Gothic and emoji in Segoe UI Emoji, where
/// the face is installed and has the glyph; everything else in Word's order
/// (`office_fonts::rescue_fonts`), which Excel shares (`xlsx/probe-glyph-fallback`,
/// docs/MEASUREMENTS.md "Fonte para o que falta").
/// The faces of the shapes' text, out of the workbook's fonts (`keys`
/// were registered with the cells'), with every rescue face.
fn shape_fonts(fonts: &Fonts, keys: &HashSet<FontKey>) -> drawingml_pdf::text::Fonts {
    let faces = keys
        .iter()
        .filter_map(|k| {
            let (entry, _) = fonts.entries.get(*fonts.by_key.get(k)?)?;
            let key = drawingml_pdf::text::FontKey {
                name: k.name.clone(),
                bold: k.bold,
                italic: k.italic,
            };
            Some((key, entry.clone()))
        })
        .collect::<Vec<_>>();
    let hdmx = faces
        .iter()
        .map(|(_, e)| e)
        .chain(fonts.rescue.iter().map(|(e, _)| e))
        .filter_map(|e| Some((e.pdf_name.clone(), fonts.hdmx.get(&e.pdf_name)?.clone())))
        .collect();
    drawingml_pdf::text::Fonts::from_registered(
        faces,
        fonts
            .rescue
            .iter()
            .map(|(e, c)| (e.clone(), c.clone()))
            .collect(),
        hdmx,
        drawingml_pdf::App::Excel,
    )
}

fn excel_rescue_fonts(missing: &HashSet<char>, index: &FontIndex) -> Vec<(String, HashSet<char>)> {
    let face_for = |c: char| match c as u32 {
        0x0E00..=0x0E7F => Some("Tahoma"),
        0x1100..=0x11FF | 0x3130..=0x318F | 0xAC00..=0xD7AF => Some("Malgun Gothic"),
        0x3400..=0x4DBF | 0x4E00..=0x9FFF | 0xF900..=0xFAFF | 0x20000..=0x2FFFF => {
            Some("MS Gothic")
        }
        0x1F000..=0x1FAFF => Some("Segoe UI Emoji"),
        _ => None,
    };
    let mut groups: Vec<(String, HashSet<char>)> = Vec::new();
    let mut rest = HashSet::new();
    let empty = EmbeddedFonts::new();
    let mut files: HashMap<&str, Option<(Vec<u8>, u32)>> = HashMap::new();
    for &c in missing {
        let Some(name) = face_for(c) else {
            rest.insert(c);
            continue;
        };
        let file = files
            .entry(name)
            .or_insert_with(|| office_fonts::font_file(name, &empty, index));
        let covered = file.as_ref().is_some_and(|(data, i)| {
            ttf_parser::Face::parse(data, *i).is_ok_and(|f| f.glyph_index(c).is_some())
        });
        if !covered {
            rest.insert(c);
            continue;
        }
        match groups.iter_mut().find(|(n, _)| n == name) {
            Some((_, chars)) => {
                chars.insert(c);
            }
            None => groups.push((name.to_string(), HashSet::from([c]))),
        }
    }
    groups.sort_by(|a, b| a.0.cmp(&b.0));
    groups.extend(office_fonts::rescue_fonts(&rest, index));
    groups
}

/// A line of text in `style`: ascent and the line step, as Excel spaces
/// wrapped lines (the font's default row height), and the GDI descent; in
/// grid units at `scale`. The step is `nominal`'s at 100 % scaled, in whole
/// printer pixels (Calibri 11: 121, 85 and 61 at 100, 70 and 50 %;
/// `xlsx/probe-border-baseline`).
pub(crate) fn line_box(m: &FontMetrics, size: f32, nominal: f32, scale: f32) -> (LineBox, f32) {
    let full = m.with_size(nominal).print_height() as f32 + LINE_PADDING;
    let m = m.with_size(size * scale);
    let px = PX / scale;
    let (ascent, descent) = m.ascent_descent(PRINT_DPI);
    let (ascent, descent) = (ascent as f32 * px, descent as f32 * px);
    let step = (full * scale).round() * px;
    (
        LineBox {
            ascent,
            descent: step - ascent,
        },
        descent,
    )
}

/// Excel's italic overhang in grid units at `scale`: after a run in an
/// italic face it moves on by the face's GDI ascent sheared by its italic
/// angle, in whole printer pixels, inside a line and at its end
/// (`xlsx/probe-header-footer`, sheet "Italico"; docs/MEASUREMENTS.md
/// "Itálico no Excel").
pub(crate) fn italic_overhang(m: &FontMetrics, size: f32, scale: f32) -> f32 {
    let m = m.with_size(size * scale);
    let (ascent, _) = m.ascent_descent(PRINT_DPI);
    (ascent as f32 * m.slant).round() * PX / scale
}

/// The font's external leading (GDI's, from the hhea line gap) in grid
/// units at `scale`: Excel puts it above the ascent of a top-aligned or
/// centred line (docs/MEASUREMENTS.md, "Desenho das células").
pub(crate) fn external_leading(m: &FontMetrics, size: f32, scale: f32) -> f32 {
    let m = m.with_size(size * scale);
    let (ascent, descent) = m.ascent_descent(PRINT_DPI);
    m.text_height(PRINT_DPI).saturating_sub(ascent + descent) as f32 * PX / scale
}

/// How far under the baseline a bottom-aligned line ends at the least: the
/// Normal font's GDI descent and the row padding less a pixel. Lines in
/// fonts no larger than the Normal sit there (Calibri 11 and Times New
/// Roman 14 as Normal: 25 + 7 and 28 + 7 printer pixels, whatever the
/// cell's font); in grid units at `scale`.
///
/// Printed at a scale, that distance as at 100 % taken from 4 pixels under
/// the row's bottom edge, scaled, less those 4 pixels: Calibri 11 sits 32,
/// 21, 19 to 20 and 14 pixels up at 100, 70, 64 and 50 %
/// (`probe-pagination`, `probe-print-gridlines`, `probe-header-footer`,
/// `probe-center`), where the font's own descent there would give 24, 23
/// and 19.
///
/// `descent` is what larger fonts in the row ask for
/// ([`Grid::baseline_descent`]) and `lift` what its
/// borders add ([`lifted_rows`]), in printer pixels at 100 %.
pub(crate) fn row_baseline(descent: f32, lift: f32, scale: f32) -> f32 {
    scaled_bottom(descent + lift, scale)
}

/// How far over a row's bottom edge its bottom-aligned text asks to be, in
/// printer pixels at 100 % ([`Grid::baseline_descent`]): the most of its
/// cells' fonts, on this page or not, and of the sheet's default row.
fn row_descent(ctx: &Ctx, fonts: &Fonts, grid: &Grid, sheet: &SheetData, row: u32) -> f32 {
    let wb = ctx.wb;
    let mut most = grid.least_descent();
    let mut add = |s: &TextStyle| {
        if let Some(key) = fonts.known(&s.key) {
            let m = fonts.get(key).1.with_size(s.nominal);
            most = most.max(grid.baseline_descent(&m));
        }
    };
    let cells = CellRef::new(row, 0)..=CellRef::new(row, u32::MAX);
    for (_, cell) in sheet.cells.range(cells) {
        let xf = wb.styles.xf(cell.style);
        if matches!(cell.value, CellValue::Empty) || xf.alignment.vertical != VAlign::Bottom {
            continue;
        }
        let style = text_style(wb.styles.font(xf.font_id), wb, &ctx.normal, ctx.scale);
        match &cell.value {
            CellValue::Text(rich) if rich.is_rich() => {
                for run in &rich.runs {
                    match &run.font {
                        Some(f) => add(&run_style(f, &style, wb, ctx.scale)),
                        None => add(&style),
                    }
                }
            }
            _ => add(&style),
        }
    }
    most
}

/// What `row` rises ([`lifted_rows`]), in printer pixels at 100 %.
fn lift(lifted: &HashSet<u32>, row: u32) -> f32 {
    if lifted.contains(&row) {
        BORDER_LIFT_PX
    } else {
        0.0
    }
}

/// The rows whose bottom-aligned text rises [`BORDER_LIFT_PX`] for their
/// borders: a border wider than a thin one (medium, thick, double, medium
/// dashes) under any cell of the row, or over one of the next row, lifts the
/// whole row's text, whatever the width; also on an empty cell, in a hidden
/// column or off the print area (`xlsx/probe-border-baseline`). Only the
/// cells' own borders count, not a table style's (`xlsx/probe-tables`), so
/// `sheet` is the file's, before [`crate::table::apply`].
fn lifted_rows(sheet: &SheetData, styles: &Styles) -> HashSet<u32> {
    let wide = |e: &Edge| {
        matches!(
            e.style,
            BorderStyle::Medium
                | BorderStyle::Thick
                | BorderStyle::Double
                | BorderStyle::MediumDashed
                | BorderStyle::MediumDashDot
                | BorderStyle::MediumDashDotDot
                | BorderStyle::SlantDashDot
        )
    };
    let mut rows = HashSet::new();
    for (at, cell) in &sheet.cells {
        let Some(border) = styles.border(styles.xf(cell.style).border_id) else {
            continue;
        };
        if wide(&border.bottom) {
            rows.insert(at.row);
        }
        if wide(&border.top)
            && let Some(above) = at.row.checked_sub(1)
        {
            rows.insert(above);
        }
    }
    rows
}

/// A bottom-aligned baseline's height over the row's bottom edge, `full`
/// printer pixels at 100 %, printed at `scale` ([`row_baseline`]); in grid
/// units.
fn scaled_bottom(full: f32, scale: f32) -> f32 {
    ((full + BOTTOM_ANCHOR_PX) * scale - BOTTOM_ANCHOR_PX).round() * PX / scale
}

/// Printer pixels under a row's bottom edge from which Excel scales the
/// bottom-aligned baseline ([`row_baseline`]).
const BOTTOM_ANCHOR_PX: f32 = 4.0;

/// Printer pixels a row's bottom-aligned baseline rises, at 100 %, when a
/// cell of the row has a border wider than a thin one under it
/// ([`lifted_rows`]).
const BORDER_LIFT_PX: f32 = 8.0;

/// What a cell shows.
enum Shown {
    /// Text that wraps or overflows into empty neighbours.
    Text(Vec<(String, TextStyle)>),
    /// A number, date, boolean or error on one line: never overflows;
    /// shortened (General) or `#`-filled when too wide.
    Value {
        parts: Vec<Part>,
        general: Option<f64>,
        style: TextStyle,
    },
}

fn format_color(c: FormatColor) -> [u8; 3] {
    match c {
        FormatColor::Black => [0, 0, 0],
        FormatColor::Blue => [0, 0, 255],
        FormatColor::Cyan => [0, 255, 255],
        FormatColor::Green => [0, 255, 0],
        FormatColor::Magenta => [255, 0, 255],
        FormatColor::Red => [255, 0, 0],
        FormatColor::White => [255, 255, 255],
        FormatColor::Yellow => [255, 255, 0],
        FormatColor::Indexed(n) => {
            let c = xlsx::Color {
                kind: xlsx::ColorKind::Indexed(n + 7),
                tint: 0.0,
            };
            color::resolve(
                Some(&c),
                Role::Foreground,
                &Styles::default(),
                &Theme::default(),
            )
        }
    }
}

struct Ctx<'a> {
    wb: &'a Workbook,
    locale: &'a Locale,
    normal: String,
    /// The sheet's print scale (text sizes round to printer pixels at it).
    scale: f32,
}

impl Ctx<'_> {
    fn shown(&self, cell: &Cell) -> Option<Shown> {
        let wb = self.wb;
        let xf = wb.styles.xf(cell.style);
        let style = text_style(wb.styles.font(xf.font_id), wb, &self.normal, self.scale);
        match &cell.value {
            CellValue::Empty => None,
            CellValue::Text(rich) => {
                let f = numfmt::format_cell(cell, &wb.styles, wb.date1904, self.locale);
                let color = f.color.map(format_color);
                // A text section (`"x"@`) changes the text; plain text keeps
                // its runs.
                let plain_text = f.plain() == rich.text();
                let runs = if plain_text && rich.is_rich() {
                    rich.runs
                        .iter()
                        .map(|r| {
                            let s = r
                                .font
                                .as_ref()
                                .map_or(style.clone(), |f| run_style(f, &style, wb, self.scale));
                            (r.text.clone(), s)
                        })
                        .collect()
                } else {
                    // Blanks (`_x`) as their characters, measured but not
                    // drawn; fills dropped.
                    let mut runs: Vec<(String, TextStyle)> = Vec::new();
                    for p in &f.parts {
                        let (t, blank) = match p {
                            Part::Text(t) => (t.clone(), false),
                            Part::Space(c) => (c.to_string(), true),
                            Part::Fill(_) => continue,
                        };
                        match runs.last_mut() {
                            Some((r, s)) if s.blank == blank => r.push_str(&t),
                            _ => runs.push((
                                t,
                                TextStyle {
                                    blank,
                                    ..style.clone()
                                },
                            )),
                        }
                    }
                    runs
                };
                Some(Shown::Text(
                    runs.into_iter()
                        .map(|(t, mut s)| {
                            if let Some(c) = color {
                                s.color = c;
                            }
                            (t, s)
                        })
                        .collect(),
                ))
            }
            value => {
                let f = numfmt::format_cell(cell, &wb.styles, wb.date1904, self.locale);
                let mut style = style;
                if let Some(c) = f.color {
                    style.color = format_color(c);
                }
                let code = numfmt::format_code(&wb.styles, xf.num_fmt_id, self.locale).to_string();
                let general = match value {
                    CellValue::Number(n) if code.eq_ignore_ascii_case("general") => Some(*n),
                    _ => None,
                };
                let parts = if f.hashes {
                    vec![Part::Fill('#')]
                } else {
                    f.parts
                };
                Some(Shown::Value {
                    parts,
                    general,
                    style,
                })
            }
        }
    }

    /// The style a cell or an empty cell of its row and column takes.
    fn style_at(&self, sheet: &SheetData, at: CellRef) -> u32 {
        crate::conditional::base_style(sheet, at)
    }
}

/// Every character the document may draw in each face: the cells' text,
/// and what shortening and `#` fills add.
fn collect_fonts(ctx: &Ctx, sheets: &[&SheetData]) -> (HashSet<FontKey>, HashSet<char>) {
    let mut keys = HashSet::new();
    let mut chars: HashSet<char> = "0123456789#E+-.,% ".chars().collect();
    chars.insert(ctx.locale.decimal);
    for sheet in sheets {
        for cell in sheet.cells.values() {
            match ctx.shown(cell) {
                Some(Shown::Text(runs)) => {
                    for (t, s) in runs {
                        chars.extend(t.chars());
                        keys.insert(s.key);
                    }
                }
                Some(Shown::Value { parts, style, .. }) => {
                    for p in parts {
                        match p {
                            Part::Text(t) => chars.extend(t.chars()),
                            Part::Space(c) | Part::Fill(c) => {
                                chars.insert(c);
                            }
                        }
                    }
                    keys.insert(style.key);
                }
                None => {}
            }
        }
    }
    (keys, chars)
}

/// The cells a sheet prints: its print areas (each on its own pages, in
/// order), else A1 to the last cell with a value or a visible format (fill
/// or border), merges included.
pub fn print_ranges(wb: &Workbook, index: usize) -> Vec<CellRange> {
    match wb.print_area(index) {
        Some(areas) => areas,
        None => used_range(wb, index).into_iter().collect(),
    }
}

fn used_range(wb: &Workbook, index: usize) -> Option<CellRange> {
    let sheet = &wb.sheets[index].data;
    let mut range: Option<CellRange> = None;
    let mut grow = |at: CellRef| {
        range = Some(match range {
            None => CellRange {
                first: at,
                last: at,
            },
            Some(r) => CellRange {
                first: CellRef::new(r.first.row.min(at.row), r.first.col.min(at.col)),
                last: CellRef::new(r.last.row.max(at.row), r.last.col.max(at.col)),
            },
        });
    };
    for (at, cell) in &sheet.cells {
        let xf = wb.styles.xf(cell.style);
        let visible_format = *wb.styles.fill(xf.fill_id) != Fill::None
            || wb.styles.border(xf.border_id).is_some_and(|b| {
                [b.left, b.right, b.top, b.bottom]
                    .iter()
                    .any(|e| e.style != BorderStyle::None)
            });
        if cell.value != CellValue::Empty || visible_format {
            grow(*at);
        }
    }
    for m in &sheet.merges {
        grow(m.first);
        grow(m.last);
    }
    // Excel prints from A1 to the last used cell.
    range.map(|r| CellRange {
        first: CellRef::new(0, 0),
        last: r.last,
    })
}

/// Convert a workbook to PDF. A panic on the way is returned as
/// [`Error::Panic`], never propagated.
pub fn convert(bytes: Vec<u8>, options: &Options) -> Result<Vec<u8>, Error> {
    guard(|| {
        let wb = Workbook::from_bytes(bytes, Default::default())?;
        render(&wb, options)
    })
}

/// Draw a workbook's visible worksheets.
pub fn render(wb: &Workbook, options: &Options) -> Result<Vec<u8>, Error> {
    let deadline = Deadline::new(options.timeout);
    let lifted: Vec<HashSet<u32>> = wb
        .sheets
        .iter()
        .map(|s| lifted_rows(&s.data, &wb.styles))
        .collect();
    // Table styles, then conditional formats over them, become the
    // cells' own.
    let tabled = crate::table::apply(wb);
    let applied = crate::conditional::apply(&tabled, options.now, options.locale);
    let wb: &Workbook = &applied.wb;
    let no_marks = Marks::default();
    let normal_font = wb.styles.normal_font();
    let normal = normal_font
        .map(|f| font_name(f, &wb.theme, &wb.theme.minor))
        .unwrap_or_else(|| "Calibri".into());
    let normal_size = normal_font.and_then(|f| f.size).unwrap_or(11.0);
    let ctx = Ctx {
        wb,
        locale: options.locale,
        normal: normal.clone(),
        scale: 1.0,
    };
    let index = FontIndex::for_setup(&options.font_setup);
    let printed: Vec<usize> = (0..wb.sheets.len())
        .filter(|&i| {
            let s = &wb.sheets[i];
            s.state == SheetState::Visible && s.kind == SheetKind::Worksheet
        })
        .collect();
    let sheets: Vec<&SheetData> = printed.iter().map(|&i| &wb.sheets[i].data).collect();

    let mut doc = DocumentWriter::new();
    let (mut keys, mut chars) = collect_fonts(&ctx, &sheets);
    let hf_normal = Normal {
        name: &normal,
        size: normal_size,
    };
    let mut field_chars: String = printed
        .iter()
        .map(|&i| wb.sheets[i].name.as_str())
        .collect();
    field_chars.extend(
        options
            .file_name
            .into_iter()
            .chain(options.file_path)
            .flat_map(str::chars),
    );
    for sheet in &sheets {
        headfoot::collect(sheet, &hf_normal, &field_chars, &mut keys, &mut chars);
    }
    if sheets.iter().any(|s| s.print_options.headings) {
        keys.insert(text_style(normal_font, wb, &normal, 1.0).key);
        chars.extend('A'..='Z');
    }
    // The sheets' charts, laid out up to their text.
    let scheme = WorkbookScheme(&wb.theme);
    let charts: HashMap<usize, Vec<(Anchor, drawingml_pdf::chart::Prepared)>> = printed
        .iter()
        .map(|&i| {
            let prepared = wb.sheets[i]
                .charts
                .iter()
                .map(|c| (c.anchor, drawingml_pdf::chart::prepare(&c.chart, &scheme)))
                .collect();
            (i, prepared)
        })
        .collect();
    for prepared in charts.values() {
        for (_, c) in prepared {
            crate::chart::collect(&c.labels(), &wb.theme, &mut keys, &mut chars);
        }
    }
    // The shapes' text is laid out as PowerPoint lays it out, in the same
    // fonts: each face goes into the PDF once.
    let (mut shape_keys, mut shape_chars) = (HashSet::new(), HashSet::new());
    for &i in &printed {
        crate::shapes::collect(wb, i, index, &mut shape_keys, &mut shape_chars);
    }
    let shape_keys: HashSet<FontKey> = shape_keys
        .into_iter()
        .map(|k: drawingml_pdf::text::FontKey| FontKey {
            name: k.name,
            bold: k.bold,
            italic: k.italic,
        })
        .collect();
    keys.extend(shape_keys.iter().cloned());
    chars.extend(shape_chars);
    let mut keys: Vec<FontKey> = keys.into_iter().collect();
    keys.sort_by(|a, b| (&a.name, a.bold, a.italic).cmp(&(&b.name, b.bold, b.italic)));
    let embedded = EmbeddedFonts::new();
    let table = FontTable::new();
    let files = RefCell::default();
    let font_ctx = FontContext {
        embedded_fonts: &embedded,
        font_table: &table,
        used_chars: &chars,
        word_text: false,
        extra_glyphs: None,
        font_index: index,
        font_files: &files,
    };
    let mut fonts = Fonts {
        entries: Vec::new(),
        by_key: HashMap::new(),
        rescue: Vec::new(),
        hdmx: HashMap::new(),
        unhinted: HashMap::new(),
    };
    for (i, key) in keys.iter().enumerate() {
        let entry = doc.with_parts(|pdf, alloc| {
            register_font(
                pdf,
                &key.name,
                key.bold,
                key.italic,
                format!("F{}", i + 1),
                &mut || alloc(),
                &font_ctx,
            )
        });
        let metrics = entry
            .font_path
            .as_ref()
            .and_then(|p| std::fs::read(p).ok())
            .and_then(|data| FontMetrics::from_font_data(&data, entry.face_index, 1.0))
            .unwrap_or_else(|| FontMetrics::arial(1.0));
        fonts.by_key.insert(key.clone(), fonts.entries.len());
        fonts
            .hdmx
            .insert(entry.pdf_name.clone(), face_hdmx(&entry, &chars));
        fonts.entries.push((entry, metrics));
    }
    let missing: HashSet<char> = fonts
        .entries
        .iter()
        .flat_map(|(e, _)| e.missing_chars.iter().copied())
        .filter(|c| !c.is_whitespace() && !c.is_control())
        .collect();
    for (name, chars) in excel_rescue_fonts(&missing, index) {
        let pdf_name = format!("F{}", fonts.entries.len() + fonts.rescue.len() + 1);
        let ctx = FontContext {
            used_chars: &chars,
            ..font_ctx
        };
        let entry = doc.with_parts(|pdf, alloc| {
            register_font(pdf, &name, false, false, pdf_name, &mut || alloc(), &ctx)
        });
        fonts
            .hdmx
            .insert(entry.pdf_name.clone(), face_hdmx(&entry, ctx.used_chars));
        fonts.rescue.push((entry, chars));
    }
    // Pictures as stored: Excel already reduced them to 220 ppi on saving,
    // and its export keeps those pixels (docs/MEASUREMENTS.md, "Imagens").
    let mut embedder = ImageEmbedder::new(None).with_fonts(index);
    let pictures: HashMap<usize, Vec<(usize, Anchor, String)>> = printed
        .iter()
        .map(|&i| {
            let named = wb.sheets[i]
                .pictures
                .iter()
                .map(|p| {
                    let name = doc.with_parts(|pdf, alloc| {
                        embedder.embed(pdf, alloc, &p.picture, (72.0, 72.0))
                    });
                    (p.order, p.anchor, name)
                })
                .collect();
            (i, named)
        })
        .collect();
    // The pictures of the headers and footers, by section.
    let header_images: HashMap<usize, HashMap<String, HeaderImage>> = printed
        .iter()
        .map(|&i| {
            let named = wb.sheets[i]
                .header_pictures
                .iter()
                .map(|p| {
                    let name = doc.with_parts(|pdf, alloc| {
                        embedder.embed(pdf, alloc, &p.picture, (p.width, p.height))
                    });
                    let image = HeaderImage {
                        name,
                        width: p.width,
                        height: p.height,
                    };
                    (p.section.clone(), image)
                })
                .collect();
            (i, named)
        })
        .collect();
    let shape_fonts = shape_fonts(&fonts, &shape_keys);
    let resources = PageResources {
        fonts: fonts
            .entries
            .iter()
            .map(|(e, _)| e)
            .chain(fonts.rescue.iter().map(|(e, _)| e))
            .map(|e| (e.pdf_name.clone(), e.font_ref))
            .collect::<Vec<(String, Ref)>>(),
        xobjects: embedder.xobjects().to_vec(),
        ..Default::default()
    };

    let normal_metrics = FontMetrics::find(&normal, normal_size, index);
    // Lay every sheet out first: `&N` counts the whole job's pages.
    let mut jobs = Vec::new();
    for &i in &printed {
        let sheet = &wb.sheets[i].data;
        let grid = Grid::new(normal_metrics.clone(), &sheet.format, options.screen_dpi);
        let has_area = wb.print_area(i).is_some();
        let (title_rows, title_cols) = wb.print_titles(i);
        let titles = Titles {
            rows: title_rows.map(|r| (r.first.row, r.last.row)),
            cols: title_cols.map(|r| (r.first.col, r.last.col)),
        };
        // A shape reaches the cell its anchor ends in even at offset 0.
        let anchors: Vec<(Anchor, bool)> = pictures
            .get(&i)
            .into_iter()
            .flatten()
            .map(|(_, a, _)| (*a, false))
            .chain(
                charts
                    .get(&i)
                    .into_iter()
                    .flatten()
                    .map(|(a, _)| (*a, false)),
            )
            .chain(wb.sheets[i].shapes.iter().map(|s| (s.anchor, true)))
            .collect();
        let mut areas = print_ranges(wb, i);
        if !has_area {
            // Excel prints the pictures and charts too: the range grows to
            // hold them.
            if let Some(p) = picture_range(sheet, &grid, &anchors) {
                areas = vec![match areas.first() {
                    Some(a) => CellRange {
                        first: CellRef::new(0, 0),
                        last: CellRef::new(a.last.row.max(p.0), a.last.col.max(p.1)),
                    },
                    None => CellRange {
                        first: CellRef::new(0, 0),
                        last: CellRef::new(p.0, p.1),
                    },
                }];
            }
        }
        for area in areas {
            if deadline.expired() {
                return Err(Error::Timeout);
            }
            let area = if has_area {
                area
            } else {
                overflow_range(&ctx, sheet, area, &fonts, &grid)
            };
            // The sizes cover the area and the titles before it.
            let first_col = titles
                .cols
                .map_or(area.first.col, |(a, _)| a.min(area.first.col));
            let first_row = titles
                .rows
                .map_or(area.first.row, |(a, _)| a.min(area.first.row));
            let last_col = titles
                .cols
                .map_or(area.last.col, |(_, b)| b.max(area.last.col));
            let last_row = titles
                .rows
                .map_or(area.last.row, |(_, b)| b.max(area.last.row));
            let sizes = Sizes {
                first_col,
                first_row,
                cols: (first_col..=last_col)
                    .map(|c| grid.col_width(sheet, c))
                    .collect(),
                rows: (first_row..=last_row)
                    .map(|r| grid.row_height(sheet, r, None))
                    .collect(),
            };
            let used: usize = jobs
                .iter()
                .map(|(_, l, ..): &(_, Layout, _, _)| l.pages.len())
                .sum();
            let headings = |scale: f32| {
                if sheet.print_options.headings {
                    headings::size(&normal_metrics, scale, area.last.row)
                } else {
                    (0.0, 0.0)
                }
            };
            let left = options.max_pages - used;
            let mut layout = page::paginate(sheet, area, titles, &sizes, headings, left)
                .ok_or(Error::TooManyPages(options.max_pages))?;
            if !has_area && titles == Titles::default() {
                let drawings: Vec<CellRange> = anchors
                    .iter()
                    .map(|&(a, reaches)| anchor_cells(sheet, &grid, a, reaches))
                    .collect();
                layout.pages.retain(|p| {
                    p.body()
                        .is_none_or(|b| !blank_page(sheet, b.range, &drawings))
                });
            }
            jobs.push((i, layout, grid.col_scale(), grid.row_scale()));
        }
    }
    let job_pages: u32 = jobs.iter().map(|(_, l, ..)| l.pages.len() as u32).sum();
    let fields = Fields::new(
        options.file_name,
        options.file_path,
        options.now,
        options.locale,
    );
    let indent = normal_metrics.space_width(PRINT_DPI) as f32 * PX * INDENT_SPACES;

    let mut pages = 0;
    let mut sheet_page = 0;
    let mut last_sheet = None;
    let tiles = RefCell::new(Vec::new());
    // Each tile's pattern per page height: it hangs from the page's top.
    let mut tile_patterns: HashMap<(usize, u32), Ref> = HashMap::new();
    for (i, layout, col_scale, row_scale) in &jobs {
        let lifted = &lifted[*i];
        let sheet = &wb.sheets[*i].data;
        let grid = Grid::new(normal_metrics.clone(), &sheet.format, options.screen_dpi);
        let no_pictures = Vec::new();
        let sheet_pictures = pictures.get(i).unwrap_or(&no_pictures);
        let no_charts = Vec::new();
        let sheet_charts = charts.get(i).unwrap_or(&no_charts);
        let no_images = HashMap::new();
        let header_pictures = headfoot::Pictures {
            images: header_images.get(i).unwrap_or(&no_images),
            stretch: (*col_scale, *row_scale),
        };
        if last_sheet != Some(*i) {
            sheet_page = 0;
            last_sheet = Some(*i);
        }
        let sheet_ctx = Ctx {
            wb,
            locale: options.locale,
            normal: normal.clone(),
            scale: layout.scale,
        };
        let marks = applied.marks.get(i).unwrap_or(&no_marks);
        for page in &layout.pages {
            if deadline.expired() {
                return Err(Error::Timeout);
            }
            let page_tiles = RefCell::new(BTreeSet::new());
            let gradients = RefCell::new(Vec::new());
            let mut content = Content::new();
            let mut chart_patterns = Vec::new();
            let mut soft_masks = Vec::new();
            content.save_state();
            let stretch = device_stretch(
                page.width,
                page.height,
                sheet.print_options.horizontal_centered,
            );
            let page_matrix = [
                stretch.0,
                0.0,
                0.0,
                stretch.1,
                0.0,
                page.height * (1.0 - stretch.1),
            ];
            content.transform(page_matrix);
            if sheet.print_options.headings {
                let style = text_style(normal_font, wb, &normal, layout.scale);
                headings::draw(&mut content, page, &layout.sizes, &fonts, &style, |row| {
                    let descent = row_descent(&sheet_ctx, &fonts, &grid, sheet, row);
                    row_baseline(descent, lift(lifted, row), layout.scale)
                });
            }
            for (b, block) in page.blocks.iter().enumerate() {
                // Pictures print with the body, not in repeated titles.
                let body = b + 1 == page.blocks.len();
                let drawer = PageDrawer {
                    ctx: &sheet_ctx,
                    sheet,
                    fonts: &fonts,
                    block,
                    scale: layout.scale,
                    sizes: &layout.sizes,
                    indent,
                    hidden_edges: RefCell::default(),
                    grid: &grid,
                    picture_scale: (*col_scale, *row_scale),
                    stretch,
                    tiles: &tiles,
                    page_tiles: &page_tiles,
                    marks,
                    lifted,
                    page_matrix,
                    gradients: &gradients,
                };
                drawer.draw(&mut content);
                // Pictures, charts and shapes over the cells, in the
                // drawing's order.
                let sheet_shapes = &wb.sheets[*i].shapes;
                if body
                    && (!sheet_pictures.is_empty()
                        || !sheet_charts.is_empty()
                        || !sheet_shapes.is_empty())
                {
                    let mut items: Vec<(usize, Anchor, Frame)> = wb.sheets[*i]
                        .charts
                        .iter()
                        .zip(sheet_charts)
                        .enumerate()
                        .map(|(k, (c, (a, _)))| (c.order, *a, Frame::Chart(k)))
                        .chain(
                            sheet_pictures
                                .iter()
                                .enumerate()
                                .map(|(k, (order, a, _))| (*order, *a, Frame::Picture(k))),
                        )
                        .chain(
                            sheet_shapes
                                .iter()
                                .enumerate()
                                .map(|(k, s)| (s.order, s.anchor, Frame::Shape(k))),
                        )
                        .collect();
                    items.sort_by_key(|(order, _, _)| *order);
                    let anchors: Vec<Anchor> = items.iter().map(|(_, a, _)| *a).collect();
                    let frames = drawer.frames(&anchors);
                    if !frames.is_empty() {
                        drawer.enter_cells(&mut content, wb.print_area(*i).is_none());
                        // Back to y up, with y_up = -y_grid: a placement in
                        // grid space on a page 0 pt tall.
                        content.transform([1.0, 0.0, 0.0, -1.0, 0.0, 0.0]);
                        let mut painter = Painter::new(
                            std::mem::replace(&mut content, Content::new()),
                            &mut doc,
                            &mut embedder,
                            0.0,
                        );
                        painter.scale = f64::from(layout.scale);
                        let (x, y) = block.origin;
                        painter.base = pdf_out::canvas::concat(
                            [layout.scale, 0.0, 0.0, layout.scale, x, y],
                            page_matrix,
                        );
                        let host = ChartText {
                            fonts: &fonts,
                            theme: &wb.theme,
                        };
                        for (n, frame) in frames {
                            let (x, y, w, h) = frame;
                            match items[n].2 {
                                Frame::Chart(k) => {
                                    let place = Placement {
                                        x: f64::from(x),
                                        y: f64::from(y),
                                        w: f64::from(w),
                                        h: f64::from(h),
                                        rotation: 0.0,
                                        flip_h: false,
                                        flip_v: false,
                                    };
                                    drawingml_pdf::chart::draw(
                                        &mut painter,
                                        &host,
                                        &sheet_charts[k].1,
                                        &place,
                                    );
                                }
                                Frame::Picture(k) => {
                                    if let Some(p) = wb.sheets[*i].pictures.get(k)
                                        && crate::shapes::draw_with_effects(
                                            &mut painter,
                                            &shape_fonts,
                                            wb,
                                            p,
                                            drawer.picture_box(frame),
                                        )
                                    {
                                        continue;
                                    }
                                    // Back to grid space, y down.
                                    let content = &mut painter.content;
                                    content.save_state();
                                    content.transform([1.0, 0.0, 0.0, -1.0, 0.0, 0.0]);
                                    drawer.draw_picture(content, &sheet_pictures[k].2, frame);
                                    content.restore_state();
                                }
                                Frame::Shape(k) => {
                                    let shape = &sheet_shapes[k].shape;
                                    let place = crate::shapes::anchored(shape, frame);
                                    crate::shapes::walk(shape, place, None, &mut |s, p, fill| {
                                        crate::shapes::draw(
                                            &mut painter,
                                            &shape_fonts,
                                            wb,
                                            index,
                                            s,
                                            p,
                                            fill,
                                        )
                                    });
                                }
                            }
                        }
                        content = painter.content;
                        chart_patterns.extend(painter.patterns);
                        soft_masks.extend(painter.states);
                        content.restore_state();
                    }
                }
            }
            if sheet.print_options.grid_lines || sheet.print_options.headings {
                draw_frame(&mut content, page, &layout.sizes);
            }
            pages += 1;
            let number = PageNumber {
                job_page: pages,
                job_pages,
                number: match sheet.page_setup.first_page_number {
                    Some(first) => first.saturating_add(sheet_page),
                    None => pages as i32,
                },
                sheet_name: &wb.sheets[*i].name,
            };
            headfoot::draw(
                &mut content,
                sheet,
                (page.width, page.height),
                layout.scale,
                &number,
                &fields,
                &hf_normal,
                &fonts,
                wb,
                &header_pictures,
            );
            content.restore_state();
            sheet_page += 1;
            let mut page_resources = resources.clone();
            page_resources.patterns.extend(chart_patterns);
            page_resources.states = soft_masks;
            page_resources.xobjects = embedder.xobjects().to_vec();
            for &t in page_tiles.borrow().iter() {
                let key = (t, page.height.to_bits());
                let r = match tile_patterns.get(&key) {
                    Some(&r) => Some(r),
                    None => {
                        let tile = tiles.borrow()[t];
                        let r = doc.with_parts(|pdf, alloc| tile.write(pdf, alloc, page.height));
                        if let Some(r) = r {
                            tile_patterns.insert(key, r);
                        }
                        r
                    }
                };
                if let Some(r) = r {
                    page_resources.patterns.push((tile_resource(t), r));
                }
            }
            for (g, gradient) in gradients.borrow().iter().enumerate() {
                if let Some(r) = doc.with_parts(|pdf, alloc| gradient.write(pdf, alloc)) {
                    page_resources.patterns.push((gradient_resource(g), r));
                }
            }
            doc.add_page([page.width, page.height], content, &page_resources);
        }
    }
    if pages == 0 {
        // Excel refuses to print an empty workbook; a blank page keeps the
        // output a valid PDF.
        let (w, h) = page::paper_points(page::DEFAULT_PAPER).unwrap_or((595.32, 841.92));
        doc.add_page([w, h], Content::new(), &PageResources::default());
    }
    let expired = || deadline.expired();
    if !doc.with_parts(|pdf, _| embedder.flush(pdf, &expired)) {
        return Err(Error::Timeout);
    }
    Ok(doc.finish(&Metadata::default()))
}

/// What an anchored frame over the cells draws.
#[derive(Clone, Copy)]
enum Frame {
    Picture(usize),
    Chart(usize),
    Shape(usize),
}

/// The last row and column a sheet's pictures, charts and shapes reach,
/// for the print range of a sheet without a print area.
fn picture_range(sheet: &SheetData, grid: &Grid, anchors: &[(Anchor, bool)]) -> Option<(u32, u32)> {
    anchors
        .iter()
        .map(|&(a, reaches)| anchor_cells(sheet, grid, a, reaches).last)
        .map(|c| (c.row, c.col))
        .reduce(|(r, c), (row, col)| (r.max(row), c.max(col)))
}

/// The cells a picture, chart or shape covers, as printed. With `true`,
/// an anchor ends in its last cell even at offset 0 (a shape's:
/// `xlsx/probe-shapes`, the rounded rectangle that ends on column K's
/// edge prints K; a picture's does not, `probe-images`).
fn anchor_cells(sheet: &SheetData, grid: &Grid, anchor: Anchor, reaches: bool) -> CellRange {
    let (sx, sy) = (grid.col_scale(), grid.row_scale());
    // The cell `len` printed points past the start of `first`.
    let walk = |first: u32, len: f32, size: &dyn Fn(u32) -> f32, max: u32| {
        let mut at = first;
        let mut used = size(at);
        while used < len && at + 1 < max {
            at += 1;
            used += size(at);
        }
        at
    };
    let col_w = |c: u32| grid.col_width(sheet, c);
    let row_h = |r: u32| grid.row_height(sheet, r, None);
    let rows = |first: u32, len: f32| walk(first, len, &row_h, xlsx::refs::MAX_ROWS);
    let cols = |first: u32, len: f32| walk(first, len, &col_w, xlsx::refs::MAX_COLS);
    let (first, last) = match anchor {
        // A picture's corner at offset 0 does not reach into its cell.
        Anchor::TwoCell { from, to } => (
            CellRef::new(from.row, from.col),
            CellRef::new(
                if to.row_off > 0.0 || reaches {
                    to.row
                } else {
                    to.row.saturating_sub(1).max(from.row)
                },
                if to.col_off > 0.0 || reaches {
                    to.col
                } else {
                    to.col.saturating_sub(1).max(from.col)
                },
            ),
        ),
        Anchor::OneCell { from, size } => (
            CellRef::new(from.row, from.col),
            CellRef::new(
                rows(from.row, from.row_off * sy + size.1 * sy),
                cols(from.col, from.col_off * sx + size.0 * sx),
            ),
        ),
        Anchor::Absolute { at, size } => (
            CellRef::new(rows(0, at.1 * sy), cols(0, at.0 * sx)),
            CellRef::new(rows(0, (at.1 + size.1) * sy), cols(0, (at.0 + size.0) * sx)),
        ),
    };
    CellRange { first, last }
}

/// Whether Excel leaves out a page of a sheet printed without a print
/// area: nothing on it, neither a cell stored in its rows nor a picture,
/// chart or shape that reaches into it (`xlsx/probe-metafiles`: of the
/// four pages two pictures down and two across make, the fourth, empty,
/// does not print).
fn blank_page(sheet: &SheetData, body: CellRange, drawings: &[CellRange]) -> bool {
    let overlaps = |a: &CellRange| {
        a.first.row <= body.last.row
            && body.first.row <= a.last.row
            && a.first.col <= body.last.col
            && body.first.col <= a.last.col
    };
    let first = CellRef::new(body.first.row, 0);
    let last = CellRef::new(body.last.row, xlsx::refs::MAX_COLS);
    sheet.cells.range(first..=last).next().is_none() && !drawings.iter().any(overlaps)
}

/// The last column of the run of cells that text in `at`, aligned
/// `centerContinuous`, centres across: `at` and the empty cells right of it
/// aligned the same way (`xlsx/probe-fit-fill`). Only cells the sheet
/// stores count (Excel stores each cell it centres across), so a row or
/// column style does not run the line out to the last column.
fn center_run_end(ctx: &Ctx, sheet: &SheetData, at: CellRef) -> u32 {
    let mut end = at.col;
    while end + 1 < xlsx::refs::MAX_COLS {
        let next = CellRef::new(at.row, end + 1);
        let across = sheet.cell(next).is_some_and(|c| {
            c.value == CellValue::Empty
                && ctx.wb.styles.xf(c.style).alignment.horizontal == HAlign::CenterContinuous
        });
        if !across || sheet.merge_at(next).is_some() {
            break;
        }
        end += 1;
    }
    end
}

/// The print range grown to the columns that unwrapped text overflows
/// into: Excel prints them (probe-cells: "Times" in I8 puts its "s" on a
/// second page).
fn overflow_range(
    ctx: &Ctx,
    sheet: &SheetData,
    mut range: CellRange,
    fonts: &Fonts,
    grid: &Grid,
) -> CellRange {
    let empty = |at: CellRef| {
        sheet.cell(at).is_none_or(|c| c.value == CellValue::Empty) && sheet.merge_at(at).is_none()
    };
    for (at, cell) in &sheet.cells {
        if at.row < range.first.row || at.row > range.last.row || sheet.merge_at(*at).is_some() {
            continue;
        }
        let align = ctx.wb.styles.xf(cell.style).alignment;
        let leftish = matches!(
            align.horizontal,
            HAlign::General | HAlign::Left | HAlign::Center | HAlign::CenterContinuous
        );
        if align.wrap_text || !leftish {
            continue;
        }
        // Centred across the empty cells after it that are centred across
        // too, which the range takes in even with nothing to show.
        let mut start_w = grid.col_width(sheet, at.col);
        let mut c = at.col;
        if align.horizontal == HAlign::CenterContinuous {
            c = center_run_end(ctx, sheet, *at);
            start_w = (at.col..=c).map(|k| grid.col_width(sheet, k)).sum();
            range.last.col = range.last.col.max(c);
        }
        let Some(Shown::Text(runs)) = ctx.shown(cell) else {
            continue;
        };
        let pad = runs.first().map_or(0.0, |(_, s)| {
            text_pad(&fonts.get(&s.key).1, s.size, ctx.scale)
        });
        let mut need: f32 = runs
            .iter()
            .map(|(t, s)| fonts.width(t.trim_end(), &s.key, s.size, ctx.scale))
            .sum::<f32>()
            + pad;
        if matches!(align.horizontal, HAlign::Center | HAlign::CenterContinuous) {
            need = (need + start_w) / 2.0;
        }
        let mut have = start_w;
        while have < need && c + 1 < xlsx::refs::MAX_COLS && empty(CellRef::new(at.row, c + 1)) {
            c += 1;
            have += grid.col_width(sheet, c);
        }
        range.last.col = range.last.col.max(c);
    }
    range
}

/// With printed gridlines or headings, one frame round all a page's cells,
/// titles and headings: a thin border (8 printer pixels at any scale)
/// centred on the outer edges, over the drawings (`xlsx/probe-headings`).
fn draw_frame(content: &mut Content, page: &page::Page, sizes: &Sizes) {
    let (Some(first), Some(body)) = (page.blocks.first(), page.body()) else {
        return;
    };
    let r = body.range;
    let s = page.scale;
    let cols: f32 = (r.first.col..=r.last.col).map(|c| sizes.col(c)).sum();
    let rows: f32 = (r.first.row..=r.last.row).map(|c| sizes.row(c)).sum();
    let (left, top) = (
        first.origin.0 - page.headings.0,
        first.origin.1 + page.headings.1,
    );
    let (right, bottom) = (body.origin.0 + cols * s, body.origin.1 - rows * s);
    let w = 8.0 * PX;
    let h = w / 2.0;
    set_fill(content, [0, 0, 0]);
    content.rect(left - h, top - h, right - left + w, w);
    content.rect(left - h, bottom - h, right - left + w, w);
    content.rect(left - h, bottom - h, w, top - bottom + w);
    content.rect(right - h, bottom - h, w, top - bottom + w);
    content.fill_nonzero();
}

struct PageDrawer<'a> {
    ctx: &'a Ctx<'a>,
    sheet: &'a SheetData,
    fonts: &'a Fonts,
    block: &'a Block,
    /// Grid units to page units.
    scale: f32,
    /// Sizes as printed, in grid units.
    sizes: &'a Sizes,
    indent: f32,
    /// Vertical edges (row, column on their right) that overflowing text
    /// covers.
    hidden_edges: RefCell<HashSet<(u32, u32)>>,
    /// For columns and rows outside the print range (merges and pictures
    /// that reach past it).
    grid: &'a Grid,
    /// Printed points per stored point, across and down.
    picture_scale: (f32, f32),
    /// The page's [`device_stretch`], which pictures' sizes escape.
    stretch: (f32, f32),
    /// The document's pattern tiles, and the ones this page names.
    tiles: &'a RefCell<Vec<Tile>>,
    page_tiles: &'a RefCell<BTreeSet<usize>>,
    /// The sheet's data bars and icons.
    marks: &'a Marks,
    /// The rows whose text wide borders raise ([`lifted_rows`]).
    lifted: &'a HashSet<u32>,
    /// The page's transformation before the blocks' own.
    page_matrix: [f32; 6],
    /// The page's gradients, in the page's default space.
    gradients: &'a RefCell<Vec<Shade>>,
}

/// The resource name of the document's `i`th pattern tile.
fn tile_resource(i: usize) -> String {
    format!("Xp{i}")
}

/// The resource name of a page's `i`th gradient.
fn gradient_resource(i: usize) -> String {
    format!("Xg{i}")
}

/// Data bars, in printer pixels at 100 % (`xlsx/probe-data-bars`): the bar
/// keeps this far from the cell's left and right edges, from its top and
/// from its bottom.
const BAR_SIDE: f32 = 12.0;
const BAR_TOP: f32 = 11.0;
const BAR_BOTTOM: f32 = 21.0;
/// The width of the axis and of a bar's border.
const BAR_LINE: f32 = 8.0;
/// The axis's dashes, from the page's first row down: a gap, then a dash.
const AXIS_GAP: f32 = 8.0;
const AXIS_DASH: f32 = 24.0;
/// The tip of a gradient bar: its colour this far toward white.
const BAR_TIP_LIGHT: f64 = 0.85;
/// An icon is the cell font's printed size in pixels and this many more;
/// its left edge is in from the cell's by this share of the font's pixels
/// less a few (`xlsx/probe-icon-sets`, fitted over Calibri 8 to 48).
const ICON_EXTRA_PX: f32 = 8.0;
const ICON_LEFT_PER_PX: f32 = 0.125;
const ICON_LEFT_LESS_PX: f32 = 3.0;

impl PageDrawer<'_> {
    fn col_w(&self, c: u32) -> f32 {
        match c.checked_sub(self.sizes.first_col) {
            Some(i) if (i as usize) < self.sizes.cols.len() => self.sizes.cols[i as usize],
            _ => self.grid.col_width(self.sheet, c),
        }
    }

    fn row_h(&self, r: u32) -> f32 {
        match r.checked_sub(self.sizes.first_row) {
            Some(i) if (i as usize) < self.sizes.rows.len() => self.sizes.rows[i as usize],
            _ => self.grid.row_height(self.sheet, r, None),
        }
    }

    /// Left edge of column `c` from the page's first column (may be
    /// outside the page for merges that start before it).
    fn x(&self, c: u32) -> f32 {
        let first = self.block.range.first.col;
        if c >= first {
            (first..c).map(|k| self.col_w(k)).sum()
        } else {
            -(c..first).map(|k| self.col_w(k)).sum::<f32>()
        }
    }

    /// Top edge of row `r`, downward from the page's first row.
    fn y(&self, r: u32) -> f32 {
        let first = self.block.range.first.row;
        if r >= first {
            (first..r).map(|k| self.row_h(k)).sum()
        } else {
            -(r..first).map(|k| self.row_h(k)).sum::<f32>()
        }
    }

    /// The merge a cell belongs to.
    fn merge(&self, at: CellRef) -> Option<&CellRange> {
        self.sheet.merge_at(at)
    }

    /// A cell's rectangle (its merge's when merged): x, y down, w, h.
    fn rect(&self, at: CellRef) -> (f32, f32, f32, f32) {
        let (first, last) = match self.merge(at) {
            Some(m) => (m.first, m.last),
            None => (at, at),
        };
        let x = self.x(first.col);
        let y = self.y(first.row);
        (x, y, self.x(last.col + 1) - x, self.y(last.row + 1) - y)
    }

    fn draw(&self, content: &mut Content) {
        let b = self.block;
        let s = self.scale;
        let r = b.range;
        let width = self.x(r.last.col + 1);
        let height = self.y(r.last.row + 1);
        content.save_state();
        content.transform([s, 0.0, 0.0, s, b.origin.0, b.origin.1]);
        // Grid space: x right, y down from the page's first cell (flip).
        content.transform([1.0, 0.0, 0.0, -1.0, 0.0, 0.0]);
        // Room for the borders and the gridline frame, which keep their
        // printer widths at any scale.
        let pad = (2.0f32).max(8.0 * PX / s);
        content.rect(-pad, -pad, width + 2.0 * pad, height + 2.0 * pad);
        content.clip_nonzero();
        content.end_path();
        self.draw_fills(content);
        self.draw_bars(content);
        self.draw_text(content);
        if self.sheet.print_options.grid_lines {
            self.draw_gridlines(content);
        }
        self.draw_borders(content);
        content.restore_state();
    }

    /// A marker's point in grid space: the cell's corner plus the offset,
    /// which scales like the grid (probe-images).
    fn marker_point(&self, m: &Marker) -> (f32, f32) {
        let (sx, sy) = self.picture_scale;
        (
            self.x(m.col) + m.col_off * sx,
            self.y(m.row) + m.row_off * sy,
        )
    }

    /// The block's grid space (`draw`'s transform), clipped from the
    /// margins' corner to the end of its cells, as Excel clips charts and
    /// shapes (`xlsx/probe-shapes`: the outline of a shape that ends on the
    /// page's first column shows). Past the last cell of a sheet without a
    /// print area (`whole`) the shapes end, but not their effects
    /// (`xlsx/probe-effects`: a reflection four rows below them). Restore
    /// the state after.
    fn enter_cells(&self, content: &mut Content, whole: bool) {
        let b = self.block;
        let s = self.scale;
        let r = b.range;
        let inset = page::GRID_INSET / s;
        content.save_state();
        content.transform([s, 0.0, 0.0, s, b.origin.0, b.origin.1]);
        content.transform([1.0, 0.0, 0.0, -1.0, 0.0, 0.0]);
        const BEYOND: f32 = 10_000.0;
        let sizes = self.sizes;
        let end = |last: u32, first: u32, count: usize| {
            if whole && (last - first) as usize + 1 == count {
                BEYOND
            } else {
                inset
            }
        };
        content.rect(
            -inset,
            -inset,
            self.x(r.last.col + 1) + end(r.last.col, sizes.first_col, sizes.cols.len()),
            self.y(r.last.row + 1) + end(r.last.row, sizes.first_row, sizes.rows.len()),
        );
        content.clip_nonzero();
        content.end_path();
    }

    /// The boxes (grid space: x, y down, w, h) of the anchored frames
    /// that show in this block, with their indices.
    fn frames(&self, anchors: &[Anchor]) -> Vec<(usize, (f32, f32, f32, f32))> {
        let r = self.block.range;
        let (width, height) = (self.x(r.last.col + 1), self.y(r.last.row + 1));
        anchors
            .iter()
            .enumerate()
            .filter_map(|(k, a)| Some((k, self.anchor_box(a, width, height)?)))
            .collect()
    }

    /// Where an anchored picture or chart lands in grid space; None when
    /// it misses the block. Excel measures them from the margins' corner,
    /// 4 printer pixels up and left of the grid.
    fn anchor_box(&self, anchor: &Anchor, width: f32, height: f32) -> Option<(f32, f32, f32, f32)> {
        let (sx, sy) = self.picture_scale;
        let r = self.block.range;
        let inset = page::GRID_INSET / self.scale;
        // Skip frames that start past the block before measuring.
        if let Some((row, col)) = anchor.first_cell()
            && (row > r.last.row || col > r.last.col)
        {
            return None;
        }
        let (x, y, w, h) = match anchor {
            Anchor::TwoCell { from, to } => {
                let (x0, y0) = self.marker_point(from);
                let (x1, y1) = self.marker_point(to);
                (x0, y0, x1 - x0, y1 - y0)
            }
            Anchor::OneCell { from, size } => {
                let (x0, y0) = self.marker_point(from);
                (x0, y0, size.0 * sx, size.1 * sy)
            }
            // From the sheet's corner, cell A1.
            Anchor::Absolute { at, size } => (
                self.x(0) + at.0 * sx,
                self.y(0) + at.1 * sy,
                size.0 * sx,
                size.1 * sy,
            ),
        };
        let (x, y) = (x - inset, y - inset);
        // A line's box may be flat, not inside out; a box that ends on the
        // margins' corner still shows its outline.
        let corner = -inset - 0.01;
        if w < 0.0 || h < 0.0 || x >= width || y >= height || x + w < corner || y + h < corner {
            return None;
        }
        Some((x, y, w, h))
    }

    /// A picture over the cells in its box (grid space), in `draw`'s
    /// space; it stops at the page's cells.
    /// Where a picture framed by `(x, y, w, h)` prints.
    fn picture_box(&self, (x, y, w, h): (f32, f32, f32, f32)) -> (f32, f32, f32, f32) {
        (x, y, w / self.stretch.0, h / self.stretch.1)
    }

    fn draw_picture(&self, content: &mut Content, name: &str, (x, y, w, h): (f32, f32, f32, f32)) {
        let r = self.block.range;
        let (width, height) = (self.x(r.last.col + 1), self.y(r.last.row + 1));
        content.save_state();
        content.rect(0.0, 0.0, width, height);
        content.clip_nonzero();
        content.end_path();
        // Excel prints the picture in whole pixels: only its place
        // stretches with the page (`probe-images`: 627 px wide, 75.24 pt).
        let (x, y, w, h) = self.picture_box((x, y, w, h));
        // Grid space is y down: the image's top row goes at `y`.
        content.transform([w, 0.0, 0.0, -h, x, y + h]);
        content.x_object(Name(name.as_bytes()));
        content.restore_state();
    }

    fn cells(&self) -> impl Iterator<Item = CellRef> + '_ {
        let r = self.block.range;
        (r.first.row..=r.last.row)
            .flat_map(move |row| (r.first.col..=r.last.col).map(move |col| CellRef::new(row, col)))
            .filter(|at| self.row_h(at.row) > 0.0 && self.col_w(at.col) > 0.0)
    }

    /// The page resource name of `tile`'s pattern, which the page then
    /// names (`Xp` and the tile's place in the document's list).
    fn tile_name(&self, tile: Tile) -> String {
        let mut tiles = self.tiles.borrow_mut();
        let i = match tiles.iter().position(|t| *t == tile) {
            Some(i) => i,
            None => {
                tiles.push(tile);
                tiles.len() - 1
            }
        };
        self.page_tiles.borrow_mut().insert(i);
        tile_resource(i)
    }

    fn draw_fills(&self, content: &mut Content) {
        let wb = self.ctx.wb;
        // Excel fills a row's neighbouring cells of one colour as one
        // rectangle, a printer pixel past the right and bottom lines, which
        // the next cells cover (`xlsx/probe-tables`): no seams between them.
        let over = PX / self.scale;
        let mut run: Option<([u8; 3], f32, f32, f32, f32)> = None;
        let flush = |content: &mut Content, run: &mut Option<([u8; 3], f32, f32, f32, f32)>| {
            if let Some((rgb, x, y, w, h)) = run.take() {
                set_fill(content, rgb);
                content.rect(x, y, w + over, h + over);
                content.fill_nonzero();
            }
        };
        for at in self.cells() {
            // A merge takes its top-left cell's fill, drawn once.
            let owner = match self.merge(at) {
                Some(m) if m.first != at => {
                    let r = self.block.range;
                    // Drawn at the merge's first visible cell on this page.
                    let first_here =
                        CellRef::new(m.first.row.max(r.first.row), m.first.col.max(r.first.col));
                    if at != first_here {
                        continue;
                    }
                    m.first
                }
                _ => at,
            };
            let xf = wb.styles.xf(self.ctx.style_at(self.sheet, owner));
            let Some(paint) = fill_paint(wb.styles.fill(xf.fill_id), wb) else {
                continue;
            };
            let (x, y, w, h) = self.rect(owner);
            if let Paint::Solid(rgb) = paint
                && owner == at
                && self.merge(at).is_none()
                && self.slant(at).is_none()
            {
                match &mut run {
                    Some((c, rx, ry, rw, rh))
                        if *c == rgb && *ry == y && *rh == h && (*rx + *rw - x).abs() < 1e-3 =>
                    {
                        *rw = x + w - *rx;
                    }
                    _ => {
                        flush(content, &mut run);
                        run = Some((rgb, x, y, w, h));
                    }
                }
                continue;
            }
            flush(content, &mut run);
            // A slanted cell fills its parallelogram.
            let shape = |content: &mut Content| match self.slant(owner) {
                Some(dx) => {
                    let x = x - SLANT_SHIFT_PX * PX / self.scale;
                    content.move_to(x, y + h);
                    content.line_to(x + w, y + h);
                    content.line_to(x + w + dx, y);
                    content.line_to(x + dx, y);
                    content.close_path();
                }
                None => {
                    content.rect(x, y, w + over, h + over);
                }
            };
            match paint {
                Paint::Solid(rgb) => {
                    set_fill(content, rgb);
                    shape(content);
                    content.fill_nonzero();
                }
                Paint::Tile(tile) => {
                    let name = self.tile_name(tile);
                    content.save_state();
                    content.set_fill_color_space(ColorSpaceOperand::Pattern);
                    content.set_fill_pattern([], Name(name.as_bytes()));
                    shape(content);
                    content.fill_nonzero();
                    content.restore_state();
                }
                Paint::Gradient(g) => {
                    let shade =
                        Shade::cell(g, wb, [x, y, w + over, h + over], self.block_to_page());
                    let name = self.gradient_name(shade);
                    content.save_state();
                    content.set_fill_color_space(ColorSpaceOperand::Pattern);
                    content.set_fill_pattern([], Name(name.as_bytes()));
                    shape(content);
                    content.fill_nonzero();
                    content.restore_state();
                }
            }
        }
        flush(content, &mut run);
    }

    /// The block's space (y down) to the page's default one, where patterns
    /// live.
    fn block_to_page(&self) -> [f32; 6] {
        let (x, y) = self.block.origin;
        let block = [self.scale, 0.0, 0.0, -self.scale, x, y];
        pdf_out::canvas::concat(block, self.page_matrix)
    }

    /// Keep `shade` for this page; its pattern's name.
    fn gradient_name(&self, shade: Shade) -> String {
        let mut gradients = self.gradients.borrow_mut();
        gradients.push(shade);
        gradient_resource(gradients.len() - 1)
    }

    /// The cells' data bars: the bar, its border and the axis, inside the
    /// cell's margins.
    fn draw_bars(&self, content: &mut Content) {
        if self.marks.bars.is_empty() {
            return;
        }
        let r = self.block.range;
        for row in r.first.row..=r.last.row {
            if self.row_h(row) <= 0.0 {
                continue;
            }
            let in_row = self
                .marks
                .bars
                .range(CellRef::new(row, r.first.col)..=CellRef::new(row, r.last.col));
            for (&at, bar) in in_row {
                if self.col_w(at.col) <= 0.0 || self.merge(at).is_some_and(|m| m.first != at) {
                    continue;
                }
                self.draw_bar(content, at, bar);
            }
        }
    }

    fn draw_bar(&self, content: &mut Content, at: CellRef, bar: &Bar) {
        let (x, y, w, h) = self.rect(at);
        let left = x + BAR_SIDE * PX;
        let inside = w - 2.0 * BAR_SIDE * PX;
        let top = y + BAR_TOP * PX;
        let height = h - (BAR_TOP + BAR_BOTTOM) * PX;
        if inside <= 0.0 {
            return;
        }
        let axis_x = left + bar.origin as f32 * inside;
        let mut from = axis_x;
        if bar.axis.is_some() && bar.length != 0.0 {
            from += BAR_LINE / 2.0 * PX * bar.length.signum() as f32;
        }
        let tip = (from + bar.length as f32 * inside).clamp(left, left + inside);
        let (x0, x1) = (from.min(tip), from.max(tip));
        if height > 0.0 && x1 - x0 > 0.0 && (tip - from) * bar.length as f32 > 0.0 {
            if bar.gradient {
                let light = bar
                    .fill
                    .map(|c| c + ((255.0 - f64::from(c)) * BAR_TIP_LIGHT) as u8);
                let unit = |c: [u8; 3]| c.map(|v| f32::from(v) / 255.0);
                let name = self.gradient_name(Shade::Axial(AxialGradient {
                    coords: [from, top, tip, top],
                    matrix: self.block_to_page(),
                    function: GradientFunction::Stops(vec![
                        (0.0, unit(bar.fill)),
                        (1.0, unit(light)),
                    ]),
                }));
                content.save_state();
                content.set_fill_color_space(ColorSpaceOperand::Pattern);
                content.set_fill_pattern([], Name(name.as_bytes()));
                content.rect(x0, top, x1 - x0, height);
                content.fill_nonzero();
                content.restore_state();
            } else {
                set_fill(content, bar.fill);
                content.rect(x0, top, x1 - x0, height);
                content.fill_nonzero();
            }
            if let Some(border) = bar.border {
                let line = BAR_LINE * PX;
                set_fill(content, border);
                content.rect(x0, top, x1 - x0, height);
                if x1 - x0 > 2.0 * line && height > 2.0 * line {
                    content.rect(
                        x0 + line,
                        top + line,
                        x1 - x0 - 2.0 * line,
                        height - 2.0 * line,
                    );
                }
                content.fill_even_odd();
            }
        }
        if let Some(color) = bar.axis {
            // Dashes in step down the page, cut at the cell's top and bottom.
            set_fill(content, color);
            let pitch = (AXIS_GAP + AXIS_DASH) * PX;
            let mut k = (y / pitch).floor();
            loop {
                let start = (k * pitch + AXIS_GAP * PX).max(y);
                let end = ((k + 1.0) * pitch).min(y + h);
                if start >= y + h {
                    break;
                }
                if end > start {
                    content.rect(
                        axis_x - BAR_LINE / 2.0 * PX,
                        start,
                        BAR_LINE * PX,
                        end - start,
                    );
                }
                k += 1.0;
            }
            content.fill_nonzero();
        }
    }

    fn draw_text(&self, content: &mut Content) {
        let r = self.block.range;
        for row in r.first.row..=r.last.row {
            if self.row_h(row) <= 0.0 {
                continue;
            }
            // Bottom-aligned single lines share the row's baseline.
            let descent = row_descent(self.ctx, self.fonts, self.grid, self.sheet, row);
            let row_descent = row_baseline(descent, lift(self.lifted, row), self.scale);
            let mut items = Vec::new();
            for (at, cell) in self
                .sheet
                .cells
                .range(CellRef::new(row, 0)..=CellRef::new(row, u32::MAX))
            {
                if self.col_w(at.col) <= 0.0 && self.merge(*at).is_none() {
                    continue;
                }
                if let Some(m) = self.merge(*at)
                    && m.first != *at
                {
                    continue;
                }
                if !self.reaches_block(*at) {
                    continue;
                }
                // A value hidden by its bar or icon rule; the icon still
                // shows, placed as if it did.
                let hide = self.marks.hides_value(*at);
                if hide && !self.marks.icons.contains_key(at) {
                    continue;
                }
                let Some(shown) = self.ctx.shown(cell) else {
                    continue;
                };
                let align = self.ctx.wb.styles.xf(cell.style).alignment;
                // Text from outside the block shows only if it overflows
                // towards it.
                let inside =
                    (r.first.col..=r.last.col).contains(&at.col) || self.merge(*at).is_some();
                let toward = if at.col < r.first.col {
                    matches!(
                        align.horizontal,
                        HAlign::General | HAlign::Left | HAlign::Center | HAlign::CenterContinuous
                    )
                } else {
                    matches!(
                        align.horizontal,
                        HAlign::Right | HAlign::Center | HAlign::CenterContinuous
                    )
                };
                // Shrunk or repeated text keeps to its cell.
                let keeps = align.shrink_to_fit || align.horizontal == HAlign::Fill;
                if !inside
                    && (matches!(shown, Shown::Value { .. }) || align.wrap_text || keeps || !toward)
                {
                    continue;
                }
                items.push((*at, shown, align, hide));
            }
            for (at, shown, align, hide) in items {
                self.draw_cell(content, at, shown, align, row_descent, hide);
            }
        }
    }

    /// Whether a cell's text can show in the block: it is in the block's
    /// columns, its merge overlaps them, or only empty cells lie between it
    /// and the block's far edge cell (text overflows across them).
    fn reaches_block(&self, at: CellRef) -> bool {
        let r = self.block.range;
        if (r.first.col..=r.last.col).contains(&at.col) {
            return true;
        }
        if let Some(m) = self.merge(at) {
            return m.last.col >= r.first.col && m.first.col <= r.last.col;
        }
        // The block's own edge cell too: text stops at the first full one.
        let between = if at.col < r.first.col {
            at.col + 1..r.first.col + 1
        } else {
            r.last.col..at.col
        };
        between
            .into_iter()
            .all(|c| self.is_empty(CellRef::new(at.row, c)))
    }

    /// The layout spans of a cell's runs, each in its own font or the rescue
    /// face `rescues` names.
    fn cell_spans<'a>(
        &'a self,
        src: &'a [(String, TextStyle)],
        rescues: &[Option<usize>],
    ) -> Vec<Span<'a>> {
        src.iter()
            .zip(rescues)
            .map(|((t, s), &r)| {
                let (own, metrics) = self.fonts.get(&s.key);
                let font = self.fonts.face(&s.key, r);
                let (lb, _) = line_box(metrics, s.size, s.nominal, self.scale);
                Span {
                    text: t,
                    font,
                    size: s.size,
                    color: s.color,
                    line_box: lb,
                    kern: false,
                    letter_spacing: crate::grid::synthetic_bold_spacing(own),
                    rise: 0.0,
                    advance_grid: Some(advance_grid(self.scale)),
                    face_box: None,
                    device_widths: self.fonts.device_widths(font, s.size * self.scale),
                    hidden: s.blank,
                    overhang: italic_overhang(metrics, s.size, self.scale),
                    inked: false,
                }
            })
            .collect()
    }

    fn is_empty(&self, at: CellRef) -> bool {
        self.sheet
            .cell(at)
            .is_none_or(|c| c.value == CellValue::Empty)
            && self.merge(at).is_none()
    }

    fn draw_cell(
        &self,
        content: &mut Content,
        at: CellRef,
        shown: Shown,
        align: Alignment,
        row_descent: f32,
        hide: bool,
    ) {
        let (x, y, mut w, h) = self.rect(at);
        let numeric = matches!(shown, Shown::Value { .. });
        let halign = match align.horizontal {
            // General: numbers and dates right, booleans and errors centred,
            // text left.
            HAlign::General => match &shown {
                Shown::Value { .. } if is_number(self.sheet.cell(at).map(|c| &c.value)) => {
                    Align::Right
                }
                Shown::Value { .. } => Align::Center,
                Shown::Text(_) => Align::Left,
            },
            HAlign::Left | HAlign::Fill => Align::Left,
            HAlign::Center | HAlign::CenterContinuous => Align::Center,
            HAlign::Right => Align::Right,
            HAlign::Justify | HAlign::Distributed => Align::Justify,
        };
        let indent = align.indent as f32 * self.indent;
        let mut pad = shown.first_style().map_or(0.0, |s| {
            text_pad(&self.fonts.get(&s.key).1, s.size, self.ctx.scale)
        });
        // Turned a quarter: up (90) or down (180, that is -90).
        let quarter = match align.text_rotation {
            90 => Some(true),
            180 => Some(false),
            _ => None,
        };
        // Other angles, in degrees counter-clockwise.
        let oblique = match align.text_rotation {
            d @ 1..=89 => Some(d as f32),
            d @ 91..=179 => Some(90.0 - d as f32),
            _ => None,
        };
        // Stacked (255): a character to a line, each centred.
        let stacked = align.text_rotation == 255;
        let wrap = align.wrap_text || align.horizontal == HAlign::Justify || stacked;
        let level = quarter.is_none() && oblique.is_none() && !wrap;
        // Shrunk to its cell, repeated across it, or centred across the
        // empty cells after it that are centred across too.
        let shrink = level && align.shrink_to_fit && align.horizontal != HAlign::Fill;
        let fill = level && align.horizontal == HAlign::Fill;
        let across = level && align.horizontal == HAlign::CenterContinuous;
        let mut run_end = at.col;
        if across && self.merge(at).is_none() {
            run_end = center_run_end(self.ctx, self.sheet, at);
            w += (at.col + 1..=run_end).map(|c| self.col_w(c)).sum::<f32>();
            // Like a merged cell, the run hides the edges inside it.
            let mut hidden = self.hidden_edges.borrow_mut();
            for c in at.col + 1..=run_end {
                hidden.insert((at.row, c));
            }
        }
        let mut inner = match quarter {
            Some(_) => (h - 2.0 * pad + QUARTER_BOTTOM_PX * PX / self.scale).max(0.0),
            None => (w - 2.0 * pad - indent).max(0.0),
        };

        let (spans_src, mut clip) = match shown {
            Shown::Text(runs) => {
                // Unwrapped text runs on into empty neighbours.
                let mut left = x;
                let mut right = x + w;
                if !wrap && !shrink && !fill && self.merge(at).is_none() {
                    // Across the whole print range: text from a cell on
                    // another page continues on this one.
                    let page_first = self.sizes.first_col;
                    let page_last = page_first + self.sizes.cols.len() as u32 - 1;
                    if matches!(halign, Align::Left | Align::Center) {
                        let mut c = run_end + 1;
                        while c <= page_last && self.is_empty(CellRef::new(at.row, c)) {
                            right += self.col_w(c);
                            c += 1;
                        }
                    }
                    if matches!(halign, Align::Right | Align::Center) {
                        let mut c = at.col;
                        while c > page_first && self.is_empty(CellRef::new(at.row, c - 1)) {
                            c -= 1;
                            left -= self.col_w(c);
                        }
                    }
                }
                (runs, (left, right))
            }
            Shown::Value {
                parts,
                general,
                style,
            } => {
                // Shrunk or stacked, a number shows whole.
                let room = if shrink || stacked { f32::MAX } else { inner };
                let runs = self
                    .fit_value(&parts, general, &style, room)
                    .into_iter()
                    .map(|(text, blank)| {
                        let s = TextStyle {
                            blank,
                            ..style.clone()
                        };
                        (text, s)
                    })
                    .collect();
                (runs, (x, x + w))
            }
        };
        clip.0 += EDGE_INSET;
        clip.1 -= EDGE_INSET;

        // Characters the cell's font lacks go to their rescue faces; the
        // line box stays the cell font's.
        let mut rescues = Vec::new();
        let spans_src: Vec<(String, TextStyle)> = spans_src
            .iter()
            .flat_map(|(t, s)| {
                self.fonts
                    .pieces(t, &s.key)
                    .into_iter()
                    .map(|(piece, r)| (piece.to_string(), s.clone(), r))
                    .collect::<Vec<_>>()
            })
            .map(|(t, s, r)| {
                rescues.push(r);
                (t, s)
            })
            .collect();
        let mut spans_src = spans_src;
        if stacked {
            // A line break after every character but the last.
            let total: usize = spans_src.iter().map(|(t, _)| t.chars().count()).sum();
            let mut seen = 0;
            for (t, _) in &mut spans_src {
                let mut broken = String::with_capacity(t.len() * 2);
                for c in t.chars() {
                    broken.push(c);
                    seen += 1;
                    if seen < total {
                        broken.push('\n');
                    }
                }
                *t = broken;
            }
        }
        // The text's width on one line, trailing spaces included.
        let natural = |src: &[(String, TextStyle)], rescues: &[Option<usize>]| {
            let style = ParagraphStyle {
                count_trailing_spaces: true,
                ..ParagraphStyle::default()
            };
            let para = layout(&self.cell_spans(src, rescues), f32::MAX, false, &style);
            para.lines.first().map_or(0.0, |l| l.width)
        };
        if fill {
            // As many whole copies as fit between the pads, at least one.
            let one = natural(&spans_src, &rescues);
            if one > 0.0 {
                let copies = ((inner / one).floor() as usize).clamp(1, MAX_FILL_COPIES);
                let n = spans_src.len() * copies;
                spans_src = spans_src.iter().cloned().cycle().take(n).collect();
                rescues = rescues.repeat(copies);
            }
        }
        if shrink {
            let wide = natural(&spans_src, &rescues);
            if wide > inner && wide > 0.0 {
                let ratio = inner / wide;
                let px = PX / self.scale;
                for (_, s) in &mut spans_src {
                    let ppem = (s.size / px).round();
                    s.size = (ppem * ratio).floor().max(1.0) * px;
                    s.nominal = s.size;
                }
                if let Some((_, s)) = spans_src.first() {
                    pad = text_pad(&self.fonts.get(&s.key).1, s.size, self.ctx.scale);
                }
                inner = (w - 2.0 * pad - indent).max(0.0);
            }
        }
        let spans = self.cell_spans(&spans_src, &rescues);
        let wraps = wrap && !numeric;
        if hide && (quarter.is_some() || oblique.is_some()) {
            return;
        }
        if let Some(up) = quarter {
            self.draw_quarter(
                content,
                (x, y, w, h),
                up,
                &spans,
                &spans_src,
                align,
                wraps,
                pad,
            );
            return;
        }
        if let Some(degrees) = oblique {
            // A bordered cell turns into a parallelogram.
            let slanted = self.slant(at).is_some();
            let turn = Oblique {
                degrees,
                slanted,
                pad,
            };
            self.draw_oblique(
                content,
                (x, y, w, h),
                turn,
                &spans,
                &spans_src,
                align,
                wraps,
            );
            return;
        }
        // Stacked, the lines centre in a block as wide as a line turned a
        // quarter, placed across as that line is (`draw_quarter`).
        let mut stack_left = None;
        if stacked && let Some((_, s)) = spans_src.first() {
            let px = PX / self.scale;
            let metrics = self.fonts.get(&s.key).1.with_size(s.size * self.scale);
            let block = metrics.text_height(PRINT_DPI) as f32 * px + QUARTER_BOX_PX * px;
            let (lo, hi) = (x + pad, x + w - pad);
            stack_left = Some(match align.horizontal {
                HAlign::Right => hi - block,
                HAlign::Center | HAlign::CenterContinuous => {
                    lo + ((hi - lo - block) / px / 2.0).floor() * px
                }
                _ => lo,
            });
            inner = block;
        }
        let halign = if stacked { Align::Center } else { halign };
        let style = ParagraphStyle {
            align: halign,
            breaks: BreakRules::Excel,
            // A line that does not wrap keeps its trailing spaces in the
            // alignment (`xlsx/probe-center`).
            count_trailing_spaces: !wraps,
            ..ParagraphStyle::default()
        };
        // An icon: the size of the font's printed pixels and 8 more, its
        // left a little in from the cell's; text aligned left starts past
        // it (`xlsx/probe-icon-sets`).
        let icon = self
            .marks
            .icons
            .get(&at)
            .filter(|i| crate::icons::exists(&i.set, i.index))
            .zip(spans_src.first())
            .map(|(icon, (_, s))| {
                let px = PX / self.scale;
                let font_px = (s.size / px).round();
                let size = (font_px + ICON_EXTRA_PX) * px;
                let left = (font_px * ICON_LEFT_PER_PX - ICON_LEFT_LESS_PX).max(0.0) * px;
                (icon, size, left)
            });
        let shift = match icon {
            Some((_, size, _)) if matches!(halign, Align::Left | Align::Justify) => size,
            _ => 0.0,
        };
        inner = (inner - shift).max(0.0);
        let mut para = layout(&spans, inner, wraps, &style);
        place_on_pixels(&mut para, halign, wraps, inner, PX / self.scale);
        let Some(first) = para.lines.first() else {
            return;
        };
        let (first_style, first_metrics) = {
            let s = &spans_src[0].1;
            (s, &self.fonts.get(&s.key).1)
        };
        let (_, gdi_descent) = line_box(
            first_metrics,
            first_style.size,
            first_style.nominal,
            self.scale,
        );
        let leading = external_leading(first_metrics, first_style.size, self.scale);
        let top = match align.vertical {
            // The baseline 4 px + external leading + ascent under the top.
            VAlign::Top | VAlign::Justify | VAlign::Distributed => y + TOP_PAD + leading,
            // The block (external leading, the lines, the last descent)
            // centred in whole printer pixels, the odd one below it.
            VAlign::Center => {
                let last = para.lines.last().unwrap_or(first);
                let px = PX / self.scale;
                let descent = first_metrics
                    .with_size(first_style.size * self.scale)
                    .print_descent() as f32
                    * px;
                let block = leading + last.baseline + descent;
                let below = ((h - block) / px / 2.0 + 0.5).floor() * px;
                y + h - below - (block - leading)
            }
            VAlign::Bottom if para.lines.len() == 1 && !wrap => {
                y + h - row_descent - first.baseline
            }
            // Wrapped, the last baseline sits as far over the row's as that
            // is over the font's descent and 4 pixels: one more time what
            // larger text or a border raises the row
            // (`xlsx/probe-border-baseline`).
            VAlign::Bottom => {
                let descent = first_metrics.with_size(first_style.nominal).print_descent();
                let own = scaled_bottom(descent as f32 + 4.0, self.scale);
                let last = para.lines.last().unwrap_or(first).baseline;
                y + h - (2.0 * row_descent - own) - last
            }
        };
        // Stacked, the last baseline sits the GDI descent and 6 px over the
        // bottom; in the middle, halfway (whole pixels, the odd one above)
        // between that and the top.
        let top = if stacked {
            let px = PX / self.scale;
            let last = para.lines.last().unwrap_or(first);
            let high = y + TOP_PAD + leading;
            let low = y + h - gdi_descent - STACK_BOTTOM_PX * px - last.baseline;
            match align.vertical {
                VAlign::Top | VAlign::Justify | VAlign::Distributed => high,
                VAlign::Center => high + ((low - high) / px / 2.0).ceil() * px,
                VAlign::Bottom => low,
            }
        } else {
            top
        };
        let left = stack_left
            .unwrap_or(x + pad + shift + if halign == Align::Right { 0.0 } else { indent });
        if let Some((icon, size, inset)) = icon {
            // Its bottom on the first line's descent.
            let bottom = top + first.baseline + gdi_descent;
            crate::icons::draw(
                content,
                &icon.set,
                icon.index,
                x + inset,
                bottom - size,
                size,
            );
        }
        if hide {
            return;
        }

        content.save_state();
        content.rect(clip.0, y, (clip.1 - clip.0).max(0.0), h);
        content.clip_nonzero();
        content.end_path();
        // draw_paragraph works in PDF space (y up): flip back around the
        // paragraph's top.
        content.save_state();
        content.transform([1.0, 0.0, 0.0, -1.0, 0.0, 2.0 * top]);
        draw_paragraph(content, &para, &spans, left, top);
        content.restore_state();
        self.decorate(content, &para, &spans_src, left, top);
        content.restore_state();
        // Text that runs past its cell hides the vertical edges it crosses.
        if let Some((l, r)) = para.extent() {
            let (l, r) = ((left + l).max(clip.0), (left + r).min(clip.1));
            let range = self.block.range;
            let mut hidden = self.hidden_edges.borrow_mut();
            for c in range.first.col..=range.last.col + 1 {
                let edge = self.x(c);
                if edge > l + 0.01 && edge < r - 0.01 {
                    hidden.insert((at.row, c));
                }
            }
        }
    }

    /// Text turned a quarter, up (`textRotation` 90) or down (180): laid out
    /// as unturned text along the cell's height, the vertical alignment
    /// placing each line along it and the horizontal one the block of lines
    /// across (`xlsx/probe-text-rotation`, docs/MEASUREMENTS.md "Texto
    /// girado"). Unwrapped, it is not clipped to its cell.
    #[allow(clippy::too_many_arguments)]
    fn draw_quarter(
        &self,
        content: &mut Content,
        (x, y, w, h): (f32, f32, f32, f32),
        up: bool,
        spans: &[Span],
        runs: &[(String, TextStyle)],
        align: Alignment,
        wraps: bool,
        pad: f32,
    ) {
        let px = PX / self.scale;
        // Along the text: up, its start is the bottom; down, the top.
        let along = match (align.vertical, up) {
            (VAlign::Center, _) => Align::Center,
            (VAlign::Top, true) | (VAlign::Bottom, false) => Align::Right,
            _ => Align::Left,
        };
        let style = ParagraphStyle {
            align: along,
            breaks: BreakRules::Excel,
            count_trailing_spaces: !wraps,
            ..ParagraphStyle::default()
        };
        let room = (h - 2.0 * pad + QUARTER_BOTTOM_PX * px).max(0.0);
        let para = layout(spans, room, wraps, &style);
        let (Some(first), Some(last), Some((_, s))) =
            (para.lines.first(), para.lines.last(), runs.first())
        else {
            return;
        };
        let metrics = self.fonts.get(&s.key).1.with_size(s.size * self.scale);
        let (ascent, descent) = metrics.ascent_descent(PRINT_DPI);
        let (ascent, descent) = (ascent as f32 * px, descent as f32 * px);
        let height = metrics.text_height(PRINT_DPI) as f32 * px;
        let ppem = (s.size * self.scale * PRINT_DPI / 72.0).round();
        let shift = (ppem * QUARTER_SHIFT_PER_PPEM).round() * px;
        // Across: the block of lines between the pads; General keeps the
        // text's start corner (bottom right up, bottom left down).
        let lines = last.baseline - first.baseline;
        let block = lines + height + QUARTER_BOX_PX * px;
        let (lo, hi) = (x + pad, x + w - pad);
        let box_left = match align.horizontal {
            HAlign::Right => hi - block,
            HAlign::General if up => hi - block,
            HAlign::Center | HAlign::CenterContinuous => {
                lo + ((hi - lo - block) / px / 2.0).floor() * px
            }
            _ => lo,
        };
        // The text's frame: x along the lines from the start, y across them
        // towards the descent; the first baseline at `first.baseline`.
        let frame = if up {
            let x0 = box_left + ascent + shift - first.baseline;
            [
                0.0,
                -1.0,
                1.0,
                0.0,
                x0,
                y + h - pad + QUARTER_BOTTOM_PX * px,
            ]
        } else {
            let x0 = box_left + descent - shift + lines + first.baseline;
            [0.0, 1.0, -1.0, 0.0, x0, y + pad]
        };
        let clip = wraps.then_some((x, y, w, h));
        self.draw_in_frame(content, clip, frame, &para, spans, runs);
    }

    /// Oblique text (`textRotation` 1–89, and 91–179 for negative angles):
    /// one line, its box (the line by the text height and
    /// [`QUARTER_BOX_PX`], turned) between the pads across, its baseline
    /// placed by the vertical alignment (`xlsx/probe-text-rotation`, sheet
    /// "Obliquos"; docs/MEASUREMENTS.md "Texto girado"). Clipped to the
    /// cell.
    #[allow(clippy::too_many_arguments)]
    fn draw_oblique(
        &self,
        content: &mut Content,
        (x, y, w, h): (f32, f32, f32, f32),
        Oblique {
            degrees,
            slanted,
            pad,
        }: Oblique,
        spans: &[Span],
        runs: &[(String, TextStyle)],
        align: Alignment,
        wraps: bool,
    ) {
        let px = PX / self.scale;
        let Some((_, s)) = runs.first() else {
            return;
        };
        let metrics = self.fonts.get(&s.key).1.with_size(s.size * self.scale);
        let (ascent, descent) = metrics.ascent_descent(PRINT_DPI);
        let text_px = (ascent + descent) as f32;
        let height_px = metrics.text_height(PRINT_DPI) as f32;
        let leading_px = height_px - text_px;
        let ppem = (s.size * self.scale * PRINT_DPI / 72.0).round();
        let shift_px = (ppem * QUARTER_SHIFT_PER_PPEM).round();
        let y_max_px = metrics.y_max * ppem;
        let pad_px = pad / px;
        let (sin, cos) = degrees.to_radians().sin_cos();
        let rising = degrees > 0.0;
        let (sa, ca) = (sin.abs(), cos);
        // Up from the cell's bottom, in pixels: the lowest point of the
        // baseline bottom aligned, the highest under the box's top corner
        // top aligned.
        let low =
            pad_px - OBLIQUE_BOTTOM_PX + (text_px - y_max_px - pad_px + OBLIQUE_BOTTOM_PX) * cos;
        let high = h / px - (pad_px + OBLIQUE_TOP_PX + leading_px) - (y_max_px + shift_px) * cos;
        // Wrapped, a line is as long as fits between the two.
        let room = if wraps && sa > 0.0 {
            ((high - low) / sa * px).max(0.0)
        } else {
            f32::MAX
        };
        let style = ParagraphStyle {
            breaks: BreakRules::Excel,
            count_trailing_spaces: !wraps,
            ..ParagraphStyle::default()
        };
        let para = layout(spans, room, wraps, &style);
        let Some(first) = para.lines.first() else {
            return;
        };
        // Across: the turned box between the pads, the baseline the font's
        // top plus the shift from its ascent edge.
        let above = (y_max_px.round() + shift_px) * px;
        let below = (height_px + QUARTER_BOX_PX) * px - above;
        // A parallelogram's sides lean with the text: each pad counts from
        // the side at the height of the box's corner that touches it.
        let lean = |height_px: f32| {
            if slanted && sa > 0.0 {
                height_px * ca / sa * px * if rising { 1.0 } else { -1.0 }
            } else {
                0.0
            }
        };
        let (lo, hi) = (x + pad, x + w - pad);
        // Each line along the cell's height by the vertical alignment, the
        // lines a line apart across (towards the descent), and the block
        // of them between the pads by the horizontal one. A line's start
        // at height `y_l` (down the page) and `u` across lies at
        // x = (u − y_l cos) / sin.
        // Bottom aligned, the lines' starts share a height, top aligned
        // their ends: falling, the longest line sets it.
        let most = para
            .lines
            .iter()
            .map(|l| l.width / px * sa)
            .fold(0.0, f32::max);
        struct Placed {
            y: f32,
            offset: f32,
            left: f32,
            right: f32,
        }
        let place = |vertical: VAlign| -> Vec<Placed> {
            para.lines
                .iter()
                .map(|line| {
                    let len = line.width;
                    let rise = len / px * sa;
                    let (bottom, top) = if rising {
                        (low, high - rise)
                    } else {
                        (low + most, high - most + rise)
                    };
                    let start = match vertical {
                        VAlign::Bottom => bottom,
                        VAlign::Center => (bottom + top) / 2.0,
                        _ => top,
                    };
                    // Where its start goes for its box to touch the left pad
                    // and the right one.
                    let (left, right) = if rising {
                        let l = start + above / px * ca;
                        let r = start + rise - below / px * ca;
                        (
                            lo + lean(l) + above * sa,
                            hi + lean(r) - len * ca - below * sa,
                        )
                    } else {
                        let l = start - below / px * ca;
                        let r = start - rise + above / px * ca;
                        (
                            lo + lean(l) + below * sa,
                            hi + lean(r) - len * ca - above * sa,
                        )
                    };
                    Placed {
                        y: y + h - start * px,
                        offset: line.baseline - first.baseline,
                        left,
                        right,
                    }
                })
                .collect()
        };
        let placed = place(align.vertical);
        // The block's place across (u of the first line) that keeps every
        // line right of the left pad, and left of the right one.
        let u = |p: &Placed, at_x: f32| at_x * sin + p.y * cos - p.offset;
        let pick = |placed: &[Placed], bound: fn(&Placed) -> f32, leftmost: bool| {
            let us = placed.iter().map(|p| u(p, bound(p)));
            // u grows with x rising, shrinks falling.
            if leftmost == rising {
                us.fold(f32::MIN, f32::max)
            } else {
                us.fold(f32::MAX, f32::min)
            }
        };
        let at_left = pick(&placed, |p| p.left, true);
        let at_right = pick(&placed, |p| p.right, false);
        let x_of = |p: &Placed, u: f32| (u + p.offset - p.y * cos) / sin;
        let u_block = match align.horizontal {
            HAlign::Right => at_right,
            HAlign::General if !rising => at_right,
            HAlign::Center | HAlign::CenterContinuous => {
                // The first line's start halfway, in whole pixels, as the
                // lines lie bottom aligned (top aligned, as they lie): the
                // first one keeps that x at its own height.
                let base = match align.vertical {
                    VAlign::Center => place(VAlign::Bottom),
                    v => place(v),
                };
                let (l, r) = (
                    x_of(&base[0], pick(&base, |p| p.left, true)),
                    x_of(&base[0], pick(&base, |p| p.right, false)),
                );
                let mid = l + ((r - l) / px / 2.0).floor() * px;
                u(&placed[0], mid)
            }
            _ => at_left,
        };
        // Wrapped, the text overflowing the cell is clipped to a window of
        // whole columns from the left of its box, wide enough for it: in
        // effect only by the row and the page.
        let clip = if wraps {
            let right = self.x(self.block.range.last.col + 1);
            (-right, y, 3.0 * right, h)
        } else {
            (x, y, w, h)
        };
        for (line, p) in para.lines.iter().zip(&placed) {
            let start_x = x_of(p, u_block);
            let mut one = line.clone();
            one.top = first.top;
            one.baseline = first.baseline;
            let single = text_layout::Paragraph {
                height: one.height,
                lines: vec![one],
            };
            let frame = [
                cos,
                -sin,
                sin,
                cos,
                start_x - sin * first.baseline,
                p.y - cos * first.baseline,
            ];
            self.draw_in_frame(content, Some(clip), frame, &single, spans, runs);
        }
    }
}

/// How oblique text turns: by `degrees` counter-clockwise, in a cell drawn
/// as a parallelogram (`slanted`) or not, `pad` from its sides.
#[derive(Clone, Copy)]
struct Oblique {
    degrees: f32,
    slanted: bool,
    pad: f32,
}

impl PageDrawer<'_> {
    /// Draw `para` in a turned `frame` (its x along the lines, its y towards
    /// their descent), clipped to `clip` a little inside its edges.
    fn draw_in_frame(
        &self,
        content: &mut Content,
        clip: Option<(f32, f32, f32, f32)>,
        frame: [f32; 6],
        para: &text_layout::Paragraph,
        spans: &[Span],
        runs: &[(String, TextStyle)],
    ) {
        content.save_state();
        if let Some((x, y, w, h)) = clip {
            content.rect(
                x + EDGE_INSET,
                y + EDGE_INSET,
                (w - 2.0 * EDGE_INSET).max(0.0),
                (h - 2.0 * EDGE_INSET).max(0.0),
            );
            content.clip_nonzero();
            content.end_path();
        }
        content.transform(frame);
        content.save_state();
        content.transform([1.0, 0.0, 0.0, -1.0, 0.0, 0.0]);
        draw_paragraph(content, para, spans, 0.0, 0.0);
        content.restore_state();
        self.decorate(content, para, runs, 0.0, 0.0);
        content.restore_state();
    }

    /// A number's text, or what Excel shows when it does not fit: General
    /// with fewer digits, else `#` repeated across the cell. In runs, true
    /// for the blanks (`_x`, `?`): their characters, measured but not drawn.
    fn fit_value(
        &self,
        parts: &[Part],
        general: Option<f64>,
        style: &TextStyle,
        room: f32,
    ) -> Vec<(String, bool)> {
        let (font, _) = self.fonts.get(&style.key);
        let spacing = crate::grid::synthetic_bold_spacing(font);
        let width =
            |s: &str| font.word_width(s, style.size, false) + spacing * s.chars().count() as f32;
        let char_w = |c: char| font.char_width_1000(c) * style.size / 1000.0 + spacing;
        let fixed: f32 = parts
            .iter()
            .map(|p| match p {
                Part::Text(t) => width(t),
                Part::Space(c) => char_w(*c),
                Part::Fill(_) => 0.0,
            })
            .sum();
        let hashes = || {
            let n = (room / char_w('#').max(0.1)).floor().max(1.0) as usize;
            vec![("#".repeat(n.min(255)), false)]
        };
        if parts == [Part::Fill('#')] {
            return hashes();
        }
        if fixed > room + 0.01 {
            if let Some(v) = general {
                for chars in (1..11).rev() {
                    if let Some(s) = numfmt::general_number(v, chars, self.ctx.locale)
                        && width(&s) <= room + 0.01
                    {
                        return vec![(s, false)];
                    }
                }
            }
            return hashes();
        }
        let mut out: Vec<(String, bool)> = Vec::new();
        let mut put = |c: char, blank: bool| match out.last_mut() {
            Some((t, b)) if *b == blank => t.push(c),
            _ => out.push((c.to_string(), blank)),
        };
        let mut filled = false;
        for p in parts {
            match p {
                Part::Text(t) => t.chars().for_each(|c| put(c, false)),
                Part::Space(c) => put(*c, true),
                Part::Fill(c) if !filled => {
                    filled = true;
                    let n = ((room - fixed) / char_w(*c).max(0.1)).floor().max(0.0) as usize;
                    (0..n.min(512)).for_each(|_| put(*c, false));
                }
                Part::Fill(_) => {}
            }
        }
        out
    }

    /// Underlines and strikethroughs, from the font's own metrics.
    fn decorate(
        &self,
        content: &mut Content,
        para: &text_layout::Paragraph,
        runs: &[(String, TextStyle)],
        left: f32,
        top: f32,
    ) {
        for line in &para.lines {
            for frag in &line.fragments {
                let s = &runs[frag.span].1;
                if s.underline == Underline::None && !s.strike {
                    continue;
                }
                let (font, _) = self.fonts.get(&s.key);
                let baseline = top + line.baseline;
                let x = left + frag.x;
                set_fill(content, s.color);
                let round = |v: f32| ((v / PX).round().max(1.0)) * PX;
                let (pos, thick) = font.underline.map_or((0.065, 0.022), |(p, t, _)| (p, t));
                let pos = round(pos * s.size);
                let thick = round(thick * s.size);
                match s.underline {
                    Underline::None => {}
                    Underline::Single | Underline::SingleAccounting => {
                        content.rect(x, baseline + pos, frag.width, thick);
                    }
                    Underline::Double | Underline::DoubleAccounting => {
                        content.rect(x, baseline + pos, frag.width, thick);
                        content.rect(x, baseline + pos + 2.0 * thick, frag.width, thick);
                    }
                }
                if s.strike {
                    let (pos, size) = font.strikeout.unwrap_or((0.26, 0.05));
                    content.rect(
                        x,
                        baseline - round(pos * s.size),
                        frag.width,
                        round(size * s.size),
                    );
                }
                content.fill_nonzero();
            }
        }
    }

    /// The edge between `a` and `b` (`a` left of or above `b`): `b`'s own
    /// side wins over `a`'s (Excel stores one of them; for files that set
    /// both, unmeasured).
    fn edge(&self, a: Option<CellRef>, b: Option<CellRef>, vertical: bool) -> Option<Edge> {
        if let (Some(a), Some(b)) = (a, b)
            && let (Some(ma), Some(mb)) = (self.merge(a), self.merge(b))
            && ma == mb
        {
            return None;
        }
        let border = |at: CellRef| {
            let xf = self.ctx.wb.styles.xf(self.ctx.style_at(self.sheet, at));
            self.ctx.wb.styles.border(xf.border_id).cloned()
        };
        let from_b = b
            .and_then(border)
            .map(|bd| if vertical { bd.left } else { bd.top });
        let from_a = a
            .and_then(border)
            .map(|bd| if vertical { bd.right } else { bd.bottom });
        [from_b, from_a]
            .into_iter()
            .flatten()
            .find(|e| e.style != BorderStyle::None)
    }

    /// Whether a cell (its merge's first cell when merged) has a fill.
    fn filled(&self, at: CellRef) -> bool {
        let owner = self.merge(at).map_or(at, |m| m.first);
        let wb = self.ctx.wb;
        let xf = wb.styles.xf(self.ctx.style_at(self.sheet, owner));
        fill_paint(wb.styles.fill(xf.fill_id), wb).is_some()
    }

    /// Whether the gridline between `a` and `b` (either may be off the
    /// page) prints: not inside a merge, not under a border, not next to
    /// a filled cell and not under overflowing text (probe-print-gridlines).
    fn gridline(&self, a: Option<CellRef>, b: Option<CellRef>, vertical: bool) -> bool {
        if let (Some(a), Some(b)) = (a, b)
            && let (Some(ma), Some(mb)) = (self.merge(a), self.merge(b))
            && ma == mb
        {
            return false;
        }
        if vertical
            && let Some(b) = b
            && self.hidden_edges.borrow().contains(&(b.row, b.col))
        {
            return false;
        }
        self.edge(a, b, vertical).is_none() && ![a, b].into_iter().flatten().any(|c| self.filled(c))
    }

    /// Printed gridlines: one printer pixel wide at any scale, black, the
    /// pixel right of or below each cell edge, drawn after the text and
    /// under the borders (probe-print-gridlines).
    fn draw_gridlines(&self, content: &mut Content) {
        let r = self.block.range;
        let px = PX / self.scale;
        let cols: Vec<u32> = (r.first.col..=r.last.col)
            .filter(|&c| self.col_w(c) > 0.0)
            .collect();
        let rows: Vec<u32> = (r.first.row..=r.last.row)
            .filter(|&w| self.row_h(w) > 0.0)
            .collect();
        if cols.is_empty() || rows.is_empty() {
            return;
        }
        // Each edge with the visible cells on its two sides.
        let edges = |v: &[u32]| -> Vec<(Option<u32>, Option<u32>)> {
            let mut out = vec![(None, Some(v[0]))];
            out.extend(v.windows(2).map(|w| (Some(w[0]), Some(w[1]))));
            out.push((v.last().copied(), None));
            out
        };
        set_fill(content, [0, 0, 0]);
        let segment =
            |content: &mut Content, run: &mut Option<(f32, f32)>, at: f32, vertical: bool| {
                if let Some((from, to)) = run.take() {
                    if vertical {
                        content.rect(at, from, px, to - from);
                    } else {
                        content.rect(from, at, to - from + px, px);
                    }
                }
            };
        for (a, b) in edges(&cols) {
            let x = b.map_or_else(|| self.x(r.last.col + 1), |c| self.x(c));
            let mut run: Option<(f32, f32)> = None;
            for &row in &rows {
                let (y, h) = (self.y(row), self.row_h(row));
                let on = self.gridline(
                    a.map(|c| CellRef::new(row, c)),
                    b.map(|c| CellRef::new(row, c)),
                    true,
                );
                match (&mut run, on) {
                    (Some((_, to)), true) if (*to - y).abs() < 0.01 => *to = y + h,
                    (_, true) => {
                        segment(content, &mut run, x, true);
                        run = Some((y, y + h));
                    }
                    (_, false) => segment(content, &mut run, x, true),
                }
            }
            segment(content, &mut run, x, true);
        }
        for (a, b) in edges(&rows) {
            let y = b.map_or_else(|| self.y(r.last.row + 1), |w| self.y(w));
            let mut run: Option<(f32, f32)> = None;
            for &col in &cols {
                let (x, w) = (self.x(col), self.col_w(col));
                let on = self.gridline(
                    a.map(|w| CellRef::new(w, col)),
                    b.map(|w| CellRef::new(w, col)),
                    false,
                );
                match (&mut run, on) {
                    (Some((_, to)), true) if (*to - x).abs() < 0.01 => *to = x + w,
                    (_, true) => {
                        segment(content, &mut run, y, false);
                        run = Some((x, x + w));
                    }
                    (_, false) => segment(content, &mut run, y, false),
                }
            }
            segment(content, &mut run, y, false);
        }
        content.fill_nonzero();
    }

    /// Borders, each run of equal edges along a grid line as one line (so
    /// dashes keep their phase and joints do not overlap). Vertical edges
    /// that overflowing text crosses are not drawn, as in Excel.
    fn draw_borders(&self, content: &mut Content) {
        let r = self.block.range;
        let prev = |v: u32| v.checked_sub(1);
        let hidden = self.hidden_edges.borrow();
        for col in r.first.col..=r.last.col + 1 {
            let x = self.x(col);
            let mut run: Option<(Edge, f32, f32)> = None;
            for row in r.first.row..=r.last.row {
                let h = self.row_h(row);
                if h <= 0.0 {
                    continue;
                }
                let y = self.y(row);
                // A cell on the next or previous page across leaves its
                // edge there: Excel draws the edges of the cells it prints
                // (`xlsx/probe-fit-fill`, page 2).
                let a = prev(col)
                    .filter(|&c| c >= r.first.col)
                    .map(|c| CellRef::new(row, c));
                let b = (col <= r.last.col).then(|| CellRef::new(row, col));
                // A slanted cell draws its sides itself.
                let straight = |at: &CellRef| self.slant(*at).is_none();
                let edge = if hidden.contains(&(row, col)) {
                    None
                } else {
                    self.edge(a.filter(straight), b.filter(straight), true)
                };
                run = self.extend_run(content, run, edge, y, y + h, |c, e, from, to| {
                    self.stroke_edge(c, e, (x, from), (x, to))
                });
            }
            if let Some((e, from, to)) = run {
                self.stroke_edge(content, e, (x, from), (x, to));
            }
        }
        for row in r.first.row..=r.last.row + 1 {
            let y = self.y(row);
            let mut run: Option<(Edge, f32, f32)> = None;
            for col in r.first.col..=r.last.col {
                let w = self.col_w(col);
                if w <= 0.0 {
                    continue;
                }
                let x = self.x(col);
                let a = prev(row).map(|rw| CellRef::new(rw, col));
                // A slanted cell draws its top itself.
                let b = Some(CellRef::new(row, col)).filter(|&at| self.slant(at).is_none());
                let edge = self.edge(a, b, false);
                run = self.extend_run(content, run, edge, x, x + w, |c, e, from, to| {
                    self.stroke_edge(c, e, (from, y), (to, y))
                });
            }
            if let Some((e, from, to)) = run {
                self.stroke_edge(content, e, (from, y), (to, y));
            }
        }
        // Slanted cells: the top moved over, the sides from the bottom
        // corners to the top ones.
        for at in self.cells() {
            let Some(dx) = self.slant(at) else {
                continue;
            };
            let xf = self.ctx.wb.styles.xf(self.ctx.style_at(self.sheet, at));
            let Some(border) = self.ctx.wb.styles.border(xf.border_id).cloned() else {
                continue;
            };
            let (x, y, w, h) = self.rect(at);
            let shift = SLANT_SHIFT_PX * PX / self.scale;
            // The top starts where the left side ends.
            self.stroke_edge(content, border.top, (x + dx, y), (x + w + dx - shift, y));
            let x = x - shift;
            self.stroke_edge(content, border.left, (x, y + h), (x + dx, y));
            self.stroke_edge(content, border.right, (x + w, y + h), (x + w + dx, y));
        }
    }

    /// How far a cell's top moves right when it is drawn as a
    /// parallelogram: oblique text in a bordered cell, its sides at the
    /// text's angle (`xlsx/probe-text-rotation`, sheet "Bordas").
    fn slant(&self, at: CellRef) -> Option<f32> {
        if self.merge(at).is_some() {
            return None;
        }
        let cell = self.sheet.cell(at)?;
        let xf = self.ctx.wb.styles.xf(cell.style);
        let degrees = match xf.alignment.text_rotation {
            d @ 1..=89 => d as f32,
            d @ 91..=179 => 90.0 - d as f32,
            _ => return None,
        };
        let border = self.ctx.wb.styles.border(xf.border_id)?;
        [border.left, border.right, border.top, border.bottom]
            .iter()
            .any(|e| e.style != BorderStyle::None)
            .then(|| self.row_h(at.row) / degrees.to_radians().tan())
    }

    /// Continue `run` with the edge from `from` to `to`, drawing the run
    /// when the edge differs or there is none.
    fn extend_run(
        &self,
        content: &mut Content,
        run: Option<(Edge, f32, f32)>,
        edge: Option<Edge>,
        from: f32,
        to: f32,
        draw: impl Fn(&mut Content, Edge, f32, f32),
    ) -> Option<(Edge, f32, f32)> {
        match (run, edge) {
            (Some((e, a, b)), Some(next)) if e == next && (b - from).abs() < 0.01 => {
                Some((e, a, to))
            }
            (run, edge) => {
                if let Some((e, a, b)) = run {
                    draw(content, e, a, b);
                }
                edge.map(|e| (e, from, to))
            }
        }
    }

    fn stroke_edge(&self, content: &mut Content, e: Edge, from: (f32, f32), to: (f32, f32)) {
        let wb = self.ctx.wb;
        let rgb = color::resolve(e.color.as_ref(), Role::Foreground, &wb.styles, &wb.theme);
        let [cr, cg, cb] = rgb.map(|v| f32::from(v) / 255.0);
        // Borders keep their printer widths at any scale (probe-pagination).
        let px = PX / self.scale;
        let thin = 8.0 * px;
        let (width, dash): (f32, &[f32]) = match e.style {
            BorderStyle::None => return,
            BorderStyle::Thin => (thin, &[]),
            BorderStyle::Medium => (2.0 * thin, &[]),
            BorderStyle::Thick => (3.0 * thin, &[]),
            BorderStyle::Hair => (px, &[]),
            BorderStyle::Double => (thin, &[]),
            BorderStyle::Dashed => (thin, &[2.88, 0.96]),
            BorderStyle::Dotted => (thin, &[0.96, 0.96]),
            BorderStyle::MediumDashed => (2.0 * thin, &[5.76, 1.92]),
            BorderStyle::DashDot => (thin, &[2.88, 0.96, 0.96, 0.96]),
            BorderStyle::MediumDashDot | BorderStyle::SlantDashDot => {
                (2.0 * thin, &[5.76, 1.92, 1.92, 1.92])
            }
            BorderStyle::DashDotDot => (thin, &[2.88, 0.96, 0.96, 0.96, 0.96, 0.96]),
            BorderStyle::MediumDashDotDot => (2.0 * thin, &[5.76, 1.92, 1.92, 1.92, 1.92, 1.92]),
        };
        let horizontal = from.1 == to.1;
        let slanted = !horizontal && from.0 != to.0;
        // Solid lines run half their width past each end to close corners
        // (a slanted side runs between the edges' centres).
        let ext = if dash.is_empty() && !slanted {
            width / 2.0
        } else {
            0.0
        };
        let line = |content: &mut Content, offset: f32| {
            let (a, b) = if slanted {
                ((from.0 + offset, from.1), (to.0 + offset, to.1))
            } else if horizontal {
                ((from.0 - ext, from.1 + offset), (to.0 + ext, to.1 + offset))
            } else {
                ((from.0 + offset, from.1 - ext), (to.0 + offset, to.1 + ext))
            };
            content.move_to(a.0, a.1);
            content.line_to(b.0, b.1);
        };
        content.save_state();
        content.set_stroke_rgb(cr, cg, cb);
        content.set_line_width(width);
        if !dash.is_empty() {
            content.set_dash_pattern(dash.iter().map(|d| d / self.scale), 0.0);
        }
        if e.style == BorderStyle::Double {
            line(content, -thin);
            line(content, thin);
        } else {
            line(content, 0.0);
        }
        content.stroke();
        content.restore_state();
    }
}

fn is_number(v: Option<&CellValue>) -> bool {
    matches!(v, Some(CellValue::Number(_) | CellValue::Date(_)))
}

pub(crate) fn set_fill(content: &mut Content, rgb: [u8; 3]) {
    let [r, g, b] = rgb.map(|v| f32::from(v) / 255.0);
    content.set_fill_rgb(r, g, b);
}

/// How a cell fill paints: one colour, a pattern in two or a gradient.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Paint<'a> {
    Solid([u8; 3]),
    Tile(Tile),
    Gradient(&'a xlsx::styles::Gradient),
}

/// What a page's gradient pattern is written from.
enum Shade {
    Axial(AxialGradient),
    /// An RGB image of `pixels`, `size` large in the space `matrix` takes to
    /// the page.
    Image {
        pixels: (u32, u32),
        rgb: Vec<u8>,
        size: (f32, f32),
        matrix: [f32; 6],
    },
}

impl Shade {
    /// A cell's gradient over the box `x`, `y`, `w`, `h` (y down) that
    /// `matrix` takes to the page: linear ramps in sRGB, the angle that of
    /// a square stretched to the cell; `path` ones go from their rectangle
    /// out to the sides (probe-cell-gradients).
    fn cell(
        g: &xlsx::styles::Gradient,
        wb: &Workbook,
        [x, y, w, h]: [f32; 4],
        matrix: [f32; 6],
    ) -> Self {
        let concat = pdf_out::canvas::concat;
        let stops = g.stops.iter().map(|(at, c)| {
            let rgb = color::resolve(Some(c), Role::Background, &wb.styles, &wb.theme);
            (*at as f32, rgb.map(|v| f32::from(v) / 255.0))
        });
        let function = GradientFunction::Stops(stops.collect());
        if !g.path {
            let (sin, cos) = (g.degree as f32).to_radians().sin_cos();
            let half = (cos.abs() + sin.abs()) / 2.0;
            let (dx, dy) = (half * cos, half * sin);
            return Shade::Axial(AxialGradient {
                coords: [0.5 - dx, 0.5 - dy, 0.5 + dx, 0.5 + dy],
                matrix: concat([w, 0.0, 0.0, h, x, y], matrix),
                function,
            });
        }
        // Pixels of 96 dpi.
        let pixels = |v: f32| (v * 96.0 / 72.0).round().clamp(1.0, 1024.0) as usize;
        let (columns, rows) = (pixels(w), pixels(h));
        let reach = |n: usize, low: f64, high: f64| -> Vec<f64> {
            let out = |i: usize| {
                let at = (i as f64 + 0.5) / n as f64;
                if at < low {
                    (low - at) / low
                } else if at > high {
                    (at - high) / (1.0 - high)
                } else {
                    0.0
                }
            };
            (0..n).map(out).collect()
        };
        let across = reach(columns, g.left, g.right.max(g.left));
        let along = reach(rows, g.top, g.bottom.max(g.top));
        let colors = function.samples(256);
        let color = |t: f64| colors[(t * 255.0).round() as usize];
        let row = |v: &f64| -> Vec<u8> { across.iter().flat_map(|u| color(u.max(*v))).collect() };
        Shade::Image {
            pixels: (columns as u32, rows as u32),
            rgb: along.iter().flat_map(row).collect(),
            size: (w, h),
            matrix: concat([1.0, 0.0, 0.0, -1.0, x, y + h], matrix),
        }
    }

    fn write(&self, pdf: &mut pdf_writer::Pdf, alloc: &mut dyn FnMut() -> Ref) -> Option<Ref> {
        match self {
            Shade::Axial(gradient) => write_axial_pattern(pdf, alloc, gradient),
            Shade::Image {
                pixels,
                rgb,
                size,
                matrix,
            } => {
                let image = write_rgb_image(pdf, alloc, *pixels, rgb, None);
                write_image_tiling(pdf, alloc, image, *size, *matrix)
            }
        }
    }
}

fn fill_paint<'a>(fill: &'a Fill, wb: &Workbook) -> Option<Paint<'a>> {
    let res = |c, role| color::resolve(c, role, &wb.styles, &wb.theme);
    match fill {
        Fill::None => None,
        Fill::Pattern { pattern, fg, bg } => {
            let fg = res(fg.as_ref(), Role::Foreground);
            Some(match pattern::bits(*pattern) {
                None => Paint::Solid(fg),
                Some(bits) => Paint::Tile(Tile {
                    bits,
                    fg,
                    bg: res(bg.as_ref(), Role::Background),
                }),
            })
        }
        Fill::Gradient(g) => (!g.stops.is_empty()).then_some(Paint::Gradient(g)),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_text_pad_follows_the_cell_fonts_digit_width() {
        // probe-text-inset, Arial: 14 px at 8 pt, 28 at 20, 74 at 60.
        let arial = FontMetrics::arial(1.0);
        for (size, px) in [(8.04, 14.0), (11.04, 17.0), (20.04, 28.0), (60.0, 74.0)] {
            let pad = text_pad(&arial, size, 1.0);
            assert!((pad - px * PX).abs() < 1e-4, "{size}: {pad}");
        }
        // At a print scale the pixels are the scaled font's, in grid units:
        // 20 pt at 50 % prints at 10.02 pt, MDW 46, 16 px.
        let pad = text_pad(&arial, 20.04, 0.5);
        assert!((pad - 16.0 * PX / 0.5).abs() < 1e-4, "{pad}");
    }

    #[test]
    fn vertical_placement_uses_the_external_leading_and_the_normal_descent() {
        // probe-text-vertical, Arial: external leading 3 px at 11 pt and
        // 16 at 60 (the hhea line gap, 67/2048 em).
        let arial = FontMetrics::arial(1.0);
        for (size, px) in [(11.04, 3.0), (60.0, 16.0)] {
            let leading = external_leading(&arial, size, 1.0);
            assert!((leading - px * PX).abs() < 1e-4, "{size}: {leading}");
        }
        // Bottom-aligned lines end no higher than the Normal font's descent
        // and the row padding less a pixel: 19 + 7 px for Arial 11 without
        // its VDMX (434/2048 of 92 ppem).
        let floor = row_baseline(
            Grid::new(FontMetrics::arial(11.04), &Default::default(), 120.0).least_descent(),
            0.0,
            1.0,
        );
        assert!((floor - 26.0 * PX).abs() < 1e-4, "{floor}");
    }

    #[test]
    fn only_a_page_with_nothing_on_it_is_left_out() {
        let range = |r0, c0, r1, c1| CellRange {
            first: CellRef::new(r0, c0),
            last: CellRef::new(r1, c1),
        };
        let mut sheet = SheetData::default();
        sheet.cells.insert(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Number(1.0),
                style: 0,
                formula: false,
            },
        );
        let picture = range(30, 2, 60, 6);
        // The cell's rows print, in any column; the picture prints where
        // it reaches.
        assert!(!blank_page(&sheet, range(0, 10, 49, 19), &[]));
        assert!(!blank_page(&sheet, range(50, 0, 99, 9), &[picture]));
        assert!(blank_page(&sheet, range(50, 10, 99, 19), &[picture]));
    }
}
