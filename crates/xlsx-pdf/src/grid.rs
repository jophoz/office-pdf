//! The printed grid (roadmap X3): column widths and row heights in points,
//! as Excel prints them.
//!
//! Excel lays a sheet out twice. On screen, a column of stored width `W`
//! (characters of the Normal font's maximum digit width, padding included)
//! is `trunc(((256·W + trunc(128/MDW))/256)·MDW)` pixels, MDW measured at
//! the screen's dpi. In print, at 600 dpi, it becomes
//! `round(screen px · MDW₆₀₀ / MDW_screen)` printer pixels: the same
//! characters in the printer's digit width. Row heights are stored in
//! points and print scaled by one factor per workbook: the Normal font's
//! default row at 600 dpi over its stored default row height.
//!
//! The digit width is `round(advance · ppem)` with `ppem = round(size · dpi
//! / 72)`; the default printed row is the font's GDI height (OS/2 win
//! ascent and descent, rounded at the ppem, plus external leading) plus 8
//! printer pixels. Measured with 15 Normal fonts in
//! `xlsx/probe-print-scale` and two in `xlsx/probe-grid(-arial)`
//! (docs/MEASUREMENTS.md, "Grade impressa").
//!
//! The screen dpi is the authoring machine's, which the file does not
//! record: [`DEFAULT_SCREEN_DPI`] is the one the references were made on.

use std::sync::Arc;

use office_fonts::{EmbeddedFonts, FontIndex};
use xlsx::sheet::{SheetData, SheetFormat};

/// The resolution Excel lays print out at.
pub const PRINT_DPI: f32 = 600.0;

/// The space a synthetic bold glyph (a font without the bold face asked of
/// it) takes beyond its advance: one printer pixel, 0.12 pt at every size
/// (Lucida Console at 20 pt: `Tc` 0.156 against 0.036; Century at 11, 20 and
/// 40 pt; docs/MEASUREMENTS.md, "Negrito e itálico sintéticos").
pub fn synthetic_bold_spacing(font: &office_fonts::FontEntry) -> f32 {
    if font.synthetic_bold {
        72.0 / PRINT_DPI
    } else {
        0.0
    }
}

/// The screen dpi of the machine that exported the references (125 %
/// display scaling); 96 on a machine without scaling.
pub const DEFAULT_SCREEN_DPI: f32 = 120.0;

/// Printer pixels Excel adds to the Normal font's height for a row.
const PRINT_ROW_PADDING: u32 = 8;

/// Screen pixels the same (approximately: 0–4 in the measurements, 2 most
/// often), for a sheet whose file has no `defaultRowHeight`.
const SCREEN_ROW_PADDING: u32 = 2;

/// What the grid needs of a font, per em.
#[derive(Clone, Debug, PartialEq)]
pub struct FontMetrics {
    /// Points.
    pub size: f32,
    /// The widest digit's advance.
    pub digit: f32,
    /// The space's advance.
    pub space: f32,
    /// OS/2 usWinAscent and usWinDescent.
    pub ascent: f32,
    pub descent: f32,
    /// GDI's external leading: the hhea line gap less what the win box
    /// already adds over the hhea box.
    pub ext_leading: f32,
    /// The VDMX table's (ppem, yMax, yMin) for square pixels: where a font
    /// has one, GDI takes its ascent and descent from it.
    pub vdmx: Option<Arc<Vec<(u16, i16, i16)>>>,
    /// The face's italic shear, x per y (the tangent of the post table's
    /// italicAngle; 0 for an upright face).
    pub slant: f32,
    /// The head table's yMax: the top of the font's bounding box.
    pub y_max: f32,
}

impl FontMetrics {
    /// Read the metrics from a font file's tables.
    pub fn from_font_data(data: &[u8], face_index: u32, size: f32) -> Option<Self> {
        let face = ttf_parser::Face::parse(data, face_index).ok()?;
        let units = f32::from(face.units_per_em());
        if units <= 0.0 {
            return None;
        }
        let digit = ('0'..='9')
            .filter_map(|c| face.glyph_index(c))
            .filter_map(|g| face.glyph_hor_advance(g))
            .max()?;
        let space = face
            .glyph_index(' ')
            .and_then(|g| face.glyph_hor_advance(g))
            .unwrap_or(0);
        let hhea = face.tables().hhea;
        let (win_ascent, win_descent) = match face.tables().os2 {
            Some(os2) => (
                f32::from(os2.windows_ascender()),
                -f32::from(os2.windows_descender()),
            ),
            None => (f32::from(hhea.ascender), -f32::from(hhea.descender)),
        };
        let win_box = win_ascent + win_descent;
        let hhea_box = f32::from(hhea.ascender) - f32::from(hhea.descender);
        let ext = (f32::from(hhea.line_gap) - (win_box - hhea_box)).max(0.0);
        Some(Self {
            size,
            digit: f32::from(digit) / units,
            space: f32::from(space) / units,
            ascent: win_ascent / units,
            descent: win_descent / units,
            ext_leading: ext / units,
            vdmx: face
                .raw_face()
                .table(ttf_parser::Tag::from_bytes(b"VDMX"))
                .and_then(parse_vdmx)
                .map(Arc::new),
            y_max: f32::from(face.global_bounding_box().y_max) / units,
            slant: {
                let angle = face.italic_angle();
                if angle.is_finite() && angle < 0.0 && angle > -45.0 {
                    -angle.to_radians().tan()
                } else {
                    0.0
                }
            },
        })
    }

    /// The same font at another size.
    pub fn with_size(&self, size: f32) -> Self {
        Self {
            size,
            ..self.clone()
        }
    }

    /// Arial's metrics, for a font without a file (the standard-14
    /// Helvetica that stands in for it is metric-compatible).
    pub fn arial(size: f32) -> Self {
        Self {
            size,
            digit: 1139.0 / 2048.0,
            space: 569.0 / 2048.0,
            ascent: 1854.0 / 2048.0,
            descent: 434.0 / 2048.0,
            ext_leading: 67.0 / 2048.0,
            vdmx: None,
            slant: 0.0,
            y_max: 2129.0 / 2048.0,
        }
    }

    /// The installed font `name` (bold, italic) at `size`, or Arial's
    /// metrics when it is not installed.
    pub fn find(name: &str, size: f32, index: &FontIndex) -> Self {
        office_fonts::font_file(name, &EmbeddedFonts::new(), index)
            .and_then(|(data, face)| Self::from_font_data(&data, face, size))
            .unwrap_or_else(|| Self::arial(size))
    }

    fn ppem(&self, dpi: f32) -> f32 {
        (self.size * dpi / 72.0).round().max(1.0)
    }

    /// The maximum digit width in pixels at `dpi`.
    pub fn max_digit_width(&self, dpi: f32) -> u32 {
        ((self.digit * self.ppem(dpi)).round() as u32).max(1)
    }

    /// The space's width in pixels at `dpi`.
    pub fn space_width(&self, dpi: f32) -> u32 {
        (self.space * self.ppem(dpi)).round() as u32
    }

    /// GDI's ascent and descent in pixels at `dpi`: the VDMX entry for
    /// the ppem, else the win metrics rounded at the ppem.
    pub fn ascent_descent(&self, dpi: f32) -> (u32, u32) {
        let ppem = self.ppem(dpi);
        if let Some(&(_, y_max, y_min)) = self
            .vdmx
            .as_ref()
            .and_then(|v| v.iter().find(|(p, ..)| f32::from(*p) == ppem))
        {
            return (y_max.max(0) as u32, (-y_min).max(0) as u32);
        }
        let px = |em: f32| (em * ppem).round() as u32;
        (px(self.ascent), px(self.descent))
    }

    /// GDI's text height in pixels at `dpi`: ascent, descent and external
    /// leading.
    pub fn text_height(&self, dpi: f32) -> u32 {
        let (a, d) = self.ascent_descent(dpi);
        a + d + (self.ext_leading * self.ppem(dpi)).round() as u32
    }
}

/// The VDMX group for a 1:1 aspect ratio (or the catch-all one): its
/// (ppem, yMax, yMin) records. `None` when the table is malformed.
fn parse_vdmx(t: &[u8]) -> Option<Vec<(u16, i16, i16)>> {
    let u16_at = |o: usize| Some(u16::from_be_bytes([*t.get(o)?, *t.get(o + 1)?]));
    let ratios = usize::from(u16_at(4)?);
    let group = (0..ratios).find_map(|i| {
        let r = 6 + 4 * i;
        let (x, y0, y1) = (*t.get(r + 1)?, *t.get(r + 2)?, *t.get(r + 3)?);
        let square = x == 0 || (y0 <= x && x <= y1);
        square.then(|| u16_at(6 + 4 * ratios + 2 * i)).flatten()
    })?;
    let off = usize::from(group);
    let recs = usize::from(u16_at(off)?);
    (0..recs)
        .map(|i| {
            let o = off + 4 + 6 * i;
            Some((u16_at(o)?, u16_at(o + 2)? as i16, u16_at(o + 4)? as i16))
        })
        .collect()
}

/// Column widths and row heights of one sheet as printed.
#[derive(Clone, Debug)]
pub struct Grid {
    screen_dpi: f32,
    mdw_screen: u32,
    mdw_print: u32,
    /// Screen pixels of a column without a width.
    default_col_px: u32,
    /// The stored (screen) height of a row without one, in points.
    default_row_pt: f32,
    /// Printed points per stored point of row height.
    row_scale: f32,
    /// The Normal font's padding over its text height on screen, which
    /// [`Grid::content_height`] adds to other fonts.
    screen_row_padding: f32,
    /// The workbook's Normal font.
    normal: FontMetrics,
}

impl Grid {
    /// The grid of a sheet whose workbook's Normal font is `normal`.
    pub fn new(normal: FontMetrics, format: &SheetFormat, screen_dpi: f32) -> Self {
        let mdw_screen = normal.max_digit_width(screen_dpi);
        let mdw_print = normal.max_digit_width(PRINT_DPI);
        let screen_text = normal.text_height(screen_dpi);
        let default_row_pt = format
            .default_row_height
            .filter(|h| *h > 0.0)
            .unwrap_or((screen_text + SCREEN_ROW_PADDING) as f32 * 72.0 / screen_dpi);
        let print_row_pt =
            (normal.text_height(PRINT_DPI) + PRINT_ROW_PADDING) as f32 * 72.0 / PRINT_DPI;
        let mut grid = Self {
            screen_dpi,
            mdw_screen,
            mdw_print,
            default_col_px: 0,
            default_row_pt,
            row_scale: print_row_pt / default_row_pt,
            screen_row_padding: default_row_pt * screen_dpi / 72.0 - screen_text as f32,
            normal,
        };
        grid.default_col_px = match format.default_col_width {
            Some(w) => grid.screen_px(w),
            None => {
                // `baseColWidth` digits plus padding, up to a multiple of 8.
                let px = format.base_col_width * mdw_screen + grid.padding();
                px.div_ceil(8) * 8
            }
        };
        grid
    }

    /// The padding a column adds to its characters on screen: 5 pixels at
    /// MDW 7, 7 at MDW 9 (the stored widths are `n + 199/256` at MDW 9).
    fn padding(&self) -> u32 {
        2 * self.mdw_screen.div_ceil(4) + 1
    }

    /// Screen pixels of a column `width` characters wide (Excel's formula).
    fn screen_px(&self, width: f32) -> u32 {
        let m = self.mdw_screen as f32;
        let w = (256.0 * width.max(0.0)).trunc() + (128 / self.mdw_screen) as f32;
        (w / 256.0 * m).trunc() as u32
    }

    fn print_pt(&self, screen_px: u32) -> f32 {
        let printer_px =
            (screen_px as f32 * self.mdw_print as f32 / self.mdw_screen as f32).round();
        printer_px * 72.0 / PRINT_DPI
    }

    /// The printed width of column `col` (0-based) in points; 0 when hidden.
    pub fn col_width(&self, sheet: &SheetData, col: u32) -> f32 {
        let px = match sheet.col(col) {
            Some(c) if c.hidden => return 0.0,
            Some(c) => c.width.map_or(self.default_col_px, |w| self.screen_px(w)),
            None => self.default_col_px,
        };
        self.print_pt(px)
    }

    /// The printed height of row `row` (0-based) in points; 0 when hidden.
    /// `content` is the stored-scale height its cells need
    /// ([`Grid::content_height`]), used when the file gives none.
    pub fn row_height(&self, sheet: &SheetData, row: u32, content: Option<f32>) -> f32 {
        let stored = match sheet.rows.get(&row) {
            Some(r) if r.hidden => return 0.0,
            Some(r) => match r.height {
                Some(h) => h,
                None if r.custom_height => self.default_row_pt,
                None => content.map_or(self.default_row_pt, |c| c.max(self.default_row_pt)),
            },
            None if sheet.format.zero_height => return 0.0,
            None => content.map_or(self.default_row_pt, |c| c.max(self.default_row_pt)),
        };
        // Whole printer pixels, the fraction dropped: 25.8 pt under
        // Calibri 11 (×121/120) is 216.79 px and prints 216; 76.8 pt,
        // 645.33 and 645 (`xlsx/probe-text-inset`, docs/MEASUREMENTS.md
        // "Grade impressa"). The epsilon keeps the default row whole.
        let px = stored * self.row_scale * PRINT_DPI / 72.0;
        (px + 1e-3).floor() * 72.0 / PRINT_DPI
    }

    /// The stored height a row needs for `lines` lines in `font`, the way
    /// Excel autofits: the font's text height plus the Normal font's row
    /// padding, per line. Excel writes the result into the file (`ht`);
    /// this is for files that leave it out.
    pub fn content_height(&self, font: &FontMetrics, lines: u32) -> f32 {
        let line = font.text_height(self.screen_dpi) as f32 + self.screen_row_padding;
        (line * lines.max(1) as f32).round() * 72.0 / self.screen_dpi
    }

    /// How far over the row's bottom edge `font` (at its size) puts a
    /// bottom-aligned baseline, in printer pixels at 100 %. The Normal
    /// font's is its GDI descent and the row padding less a pixel (Calibri
    /// 11 and Times New Roman 14: 25 + 7 and 28 + 7). Other fonts' is in
    /// proportion to their descent on screen: Excel keeps it there, as
    /// `dyDescent`, 0.05 for each screen pixel of the descent and one more.
    /// Calibri 14 to 60 under Calibri 11: 37, 54, 76, 103 and 153
    /// (docs/MEASUREMENTS.md, "Desenho das células").
    pub fn baseline_descent(&self, font: &FontMetrics) -> f32 {
        let on_screen = |f: &FontMetrics| (f.ascent_descent(self.screen_dpi).1 + 1) as f32;
        let normal = (self.normal.ascent_descent(PRINT_DPI).1 + PRINT_ROW_PADDING) as f32;
        // To the nearest pixel, a half down (Calibri 40: 103.5 prints 103).
        (normal * on_screen(font) / on_screen(&self.normal) - 1.5).ceil()
    }

    /// The workbook's Normal font, at its size.
    pub fn normal(&self) -> &FontMetrics {
        &self.normal
    }

    /// Printed points per stored point of row height, for anything placed
    /// by row (pictures anchored to cells scale the same way).
    pub fn row_scale(&self) -> f32 {
        self.row_scale
    }

    /// Printed points per screen point of column width.
    pub fn col_scale(&self) -> f32 {
        self.mdw_print as f32 / self.mdw_screen as f32 * self.screen_dpi / PRINT_DPI
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn synthetic_bold_takes_a_printer_pixel_more() {
        let mut f = office_fonts::FontEntry::stub();
        assert_eq!(synthetic_bold_spacing(&f), 0.0);
        f.synthetic_bold = true;
        assert!((synthetic_bold_spacing(&f) - 0.12).abs() < 1e-6);
        // Italic alone keeps the advances.
        f.synthetic_bold = false;
        f.synthetic_italic = true;
        assert_eq!(synthetic_bold_spacing(&f), 0.0);
    }

    #[test]
    fn digit_widths_at_screen_and_printer_dpi() {
        // Aptos Narrow's digits are 1038/2048 em: 9 px at 120 dpi (18 ppem)
        // and 47 at 600 dpi (92 ppem).
        let m = FontMetrics {
            digit: 1038.0 / 2048.0,
            ..FontMetrics::arial(11.0)
        };
        assert_eq!(
            (m.max_digit_width(120.0), m.max_digit_width(600.0)),
            (9, 47)
        );
        let arial = FontMetrics::arial(10.0);
        assert_eq!(
            (arial.max_digit_width(120.0), arial.max_digit_width(600.0)),
            (9, 46)
        );
    }

    #[test]
    fn baselines_follow_the_screen_descent() {
        // Win descents 0.2686 (Calibri) and Arial's 0.2119, at 120 dpi.
        let calibri = FontMetrics {
            ascent: 0.952,
            descent: 0.2686,
            ext_leading: 0.0,
            ..FontMetrics::arial(11.0)
        };
        let grid = Grid::new(calibri.clone(), &SheetFormat::default(), 120.0);
        let at = |f: &FontMetrics, size| grid.baseline_descent(&f.with_size(size));
        let sizes = [11.0, 14.0, 20.0, 28.0, 40.0, 60.0];
        assert_eq!(
            sizes.map(|s| at(&calibri, s)),
            [32.0, 37.0, 54.0, 76.0, 103.0, 153.0]
        );
        let arial = FontMetrics::arial(11.0);
        assert_eq!([14.0, 20.0].map(|s| at(&arial, s)), [32.0, 43.0]);
    }

    #[test]
    fn space_width_at_printer_dpi() {
        // Arial's space is 569/2048 em: 26 px at 92 ppem (11 pt, 600 dpi).
        assert_eq!(FontMetrics::arial(11.0).space_width(600.0), 26);
    }

    #[test]
    fn screen_widths_follow_excels_formula() {
        let grid = Grid::new(FontMetrics::arial(10.0), &SheetFormat::default(), 120.0);
        assert_eq!(grid.screen_px(10.0 + 199.0 / 256.0), 97);
        assert_eq!(grid.screen_px(1.0 + 199.0 / 256.0), 16);
        assert_eq!(grid.screen_px(227.0 / 256.0), 8);
        assert_eq!(grid.screen_px(0.0), 0);
        assert_eq!(grid.default_col_px, 80);
    }
}
