//! `xl/styles.xml`: number formats, fonts, fills, borders, cell formats
//! (`cellXfs`), cell style formats (`cellStyleXfs`), named cell styles and the
//! custom indexed palette.
//!
//! Colours stay as written (theme slot, palette index, ARGB, plus tint):
//! resolving them against the theme is the drawing stage's job (X4).

use std::collections::HashMap;

use crate::xml::{
    El, attr, bool_attr, child, child_val, children, f32_attr, f64_attr, flag, u32_attr,
};

/// A colour as SpreadsheetML writes it (`CT_Color`).
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Color {
    pub kind: ColorKind,
    /// −1 (black) … 1 (white); 0 when absent.
    pub tint: f64,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum ColorKind {
    /// `auto="1"`: the system colour (black text, no fill).
    Auto,
    /// `rgb="FFRRGGBB"` (alpha first, which Excel ignores when drawing).
    Argb([u8; 4]),
    /// `theme="n"`: an index into the theme's colour scheme, in Excel's
    /// order (0 lt1, 1 dk1, 2 lt2, 3 dk2, 4–9 accent1–6, 10 hlink, 11 folHlink).
    Theme(u32),
    /// `indexed="n"`: the legacy 64-colour palette (64 = system foreground,
    /// 65 = system background), or the workbook's `indexedColors`.
    Indexed(u32),
}

impl Color {
    pub(crate) fn parse(node: El) -> Option<Self> {
        let kind = if bool_attr(node, "auto") == Some(true) {
            ColorKind::Auto
        } else if let Some(argb) = attr(node, "rgb").and_then(parse_argb) {
            ColorKind::Argb(argb)
        } else if let Some(t) = u32_attr(node, "theme") {
            ColorKind::Theme(t)
        } else {
            ColorKind::Indexed(u32_attr(node, "indexed")?)
        };
        Some(Self {
            kind,
            tint: f64_attr(node, "tint").unwrap_or(0.0).clamp(-1.0, 1.0),
        })
    }
}

/// `AARRGGBB`, or `RRGGBB` taken as opaque.
fn parse_argb(s: &str) -> Option<[u8; 4]> {
    let s = s.trim();
    let byte = |i: usize| u8::from_str_radix(s.get(i..i + 2)?, 16).ok();
    match s.len() {
        8 => Some([byte(0)?, byte(2)?, byte(4)?, byte(6)?]),
        6 => Some([0xFF, byte(0)?, byte(2)?, byte(4)?]),
        _ => None,
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Underline {
    #[default]
    None,
    Single,
    Double,
    SingleAccounting,
    DoubleAccounting,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum VertAlign {
    #[default]
    Baseline,
    Superscript,
    Subscript,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum FontScheme {
    /// The theme's heading font.
    Major,
    /// The theme's body font.
    Minor,
}

/// A `font` of `styles.xml`, or the `rPr` of a rich-text run (whose name is
/// `rFont`). In a run, unset fields inherit from the cell's font.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Font {
    pub name: Option<String>,
    /// Points.
    pub size: Option<f32>,
    pub bold: bool,
    pub italic: bool,
    pub underline: Underline,
    pub strike: bool,
    pub color: Option<Color>,
    pub vert_align: VertAlign,
    pub scheme: Option<FontScheme>,
    /// `family`: 1 roman, 2 swiss, 3 modern, 4 script, 5 decorative.
    pub family: Option<u32>,
    pub charset: Option<u32>,
    pub outline: bool,
    pub shadow: bool,
}

impl Font {
    pub(crate) fn parse(node: El) -> Self {
        let underline = match child(node, "u") {
            None => Underline::None,
            Some(u) => match attr(u, "val").unwrap_or("single") {
                "double" => Underline::Double,
                "singleAccounting" => Underline::SingleAccounting,
                "doubleAccounting" => Underline::DoubleAccounting,
                "none" => Underline::None,
                _ => Underline::Single,
            },
        };
        Self {
            name: child_val(node, "name")
                .or_else(|| child_val(node, "rFont"))
                .map(str::to_string),
            size: child(node, "sz")
                .and_then(|n| f32_attr(n, "val"))
                .filter(|s| *s > 0.0 && *s <= 409.0),
            bold: flag(node, "b"),
            italic: flag(node, "i"),
            underline,
            strike: flag(node, "strike"),
            color: child(node, "color").and_then(Color::parse),
            vert_align: match child_val(node, "vertAlign") {
                Some("superscript") => VertAlign::Superscript,
                Some("subscript") => VertAlign::Subscript,
                _ => VertAlign::Baseline,
            },
            scheme: match child_val(node, "scheme") {
                Some("major") => Some(FontScheme::Major),
                Some("minor") => Some(FontScheme::Minor),
                _ => None,
            },
            family: child(node, "family").and_then(|n| u32_attr(n, "val")),
            charset: child(node, "charset").and_then(|n| u32_attr(n, "val")),
            outline: flag(node, "outline"),
            shadow: flag(node, "shadow"),
        }
    }
}

/// `ST_PatternType`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Pattern {
    #[default]
    None,
    Solid,
    MediumGray,
    DarkGray,
    LightGray,
    DarkHorizontal,
    DarkVertical,
    DarkDown,
    DarkUp,
    DarkGrid,
    DarkTrellis,
    LightHorizontal,
    LightVertical,
    LightDown,
    LightUp,
    LightGrid,
    LightTrellis,
    Gray125,
    Gray0625,
}

impl Pattern {
    pub(crate) fn parse(s: &str) -> Self {
        match s {
            "solid" => Self::Solid,
            "mediumGray" => Self::MediumGray,
            "darkGray" => Self::DarkGray,
            "lightGray" => Self::LightGray,
            "darkHorizontal" => Self::DarkHorizontal,
            "darkVertical" => Self::DarkVertical,
            "darkDown" => Self::DarkDown,
            "darkUp" => Self::DarkUp,
            "darkGrid" => Self::DarkGrid,
            "darkTrellis" => Self::DarkTrellis,
            "lightHorizontal" => Self::LightHorizontal,
            "lightVertical" => Self::LightVertical,
            "lightDown" => Self::LightDown,
            "lightUp" => Self::LightUp,
            "lightGrid" => Self::LightGrid,
            "lightTrellis" => Self::LightTrellis,
            "gray125" => Self::Gray125,
            "gray0625" => Self::Gray0625,
            _ => Self::None,
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq)]
pub enum Fill {
    #[default]
    None,
    /// `fg` is the pattern's colour (a solid fill's only one), `bg` the
    /// colour behind it.
    Pattern {
        pattern: Pattern,
        fg: Option<Color>,
        bg: Option<Color>,
    },
    Gradient(Gradient),
}

#[derive(Clone, Debug, PartialEq)]
pub struct Gradient {
    /// `type="path"`: from the rectangle `left/right/top/bottom` outward;
    /// otherwise linear at `degree`.
    pub path: bool,
    pub degree: f64,
    /// Fractions 0–1 of the cell.
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    /// (position 0–1, colour).
    pub stops: Vec<(f64, Color)>,
}

impl Fill {
    fn parse(node: El) -> Self {
        if let Some(p) = child(node, "patternFill") {
            let pattern = attr(p, "patternType").map_or(Pattern::None, Pattern::parse);
            if pattern == Pattern::None {
                return Fill::None;
            }
            return Fill::Pattern {
                pattern,
                fg: child(p, "fgColor").and_then(Color::parse),
                bg: child(p, "bgColor").and_then(Color::parse),
            };
        }
        if let Some(g) = child(node, "gradientFill") {
            let frac = |name| f64_attr(g, name).unwrap_or(0.0).clamp(0.0, 1.0);
            return Fill::Gradient(Gradient {
                path: attr(g, "type") == Some("path"),
                degree: f64_attr(g, "degree").unwrap_or(0.0),
                left: frac("left"),
                right: frac("right"),
                top: frac("top"),
                bottom: frac("bottom"),
                stops: children(g, "stop")
                    .filter_map(|s| {
                        let pos = f64_attr(s, "position")?.clamp(0.0, 1.0);
                        Some((pos, child(s, "color").and_then(Color::parse)?))
                    })
                    .collect(),
            });
        }
        Fill::None
    }
}

/// `ST_BorderStyle`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum BorderStyle {
    #[default]
    None,
    Thin,
    Medium,
    Dashed,
    Dotted,
    Thick,
    Double,
    Hair,
    MediumDashed,
    DashDot,
    MediumDashDot,
    DashDotDot,
    MediumDashDotDot,
    SlantDashDot,
}

impl BorderStyle {
    pub(crate) fn parse(s: &str) -> Self {
        match s {
            "thin" => Self::Thin,
            "medium" => Self::Medium,
            "dashed" => Self::Dashed,
            "dotted" => Self::Dotted,
            "thick" => Self::Thick,
            "double" => Self::Double,
            "hair" => Self::Hair,
            "mediumDashed" => Self::MediumDashed,
            "dashDot" => Self::DashDot,
            "mediumDashDot" => Self::MediumDashDot,
            "dashDotDot" => Self::DashDotDot,
            "mediumDashDotDot" => Self::MediumDashDotDot,
            "slantDashDot" => Self::SlantDashDot,
            _ => Self::None,
        }
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct Edge {
    pub style: BorderStyle,
    /// `None`: automatic (black).
    pub color: Option<Color>,
}

impl Edge {
    fn parse(node: Option<El>) -> Self {
        let Some(node) = node else {
            return Self::default();
        };
        Self {
            style: attr(node, "style").map_or(BorderStyle::None, BorderStyle::parse),
            color: child(node, "color").and_then(Color::parse),
        }
    }
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Border {
    pub left: Edge,
    pub right: Edge,
    pub top: Edge,
    pub bottom: Edge,
    pub diagonal: Edge,
    /// The lines inside a range (differential formats of table styles).
    pub vertical: Edge,
    pub horizontal: Edge,
    /// The diagonal from bottom-left to top-right.
    pub diagonal_up: bool,
    /// The diagonal from top-left to bottom-right.
    pub diagonal_down: bool,
}

impl Border {
    pub(crate) fn parse(node: El) -> Self {
        // `start`/`end` are the newer names of left/right.
        let side = |a, b| Edge::parse(child(node, a).or_else(|| child(node, b)));
        Self {
            left: side("left", "start"),
            right: side("right", "end"),
            top: Edge::parse(child(node, "top")),
            bottom: Edge::parse(child(node, "bottom")),
            diagonal: Edge::parse(child(node, "diagonal")),
            vertical: Edge::parse(child(node, "vertical")),
            horizontal: Edge::parse(child(node, "horizontal")),
            diagonal_up: bool_attr(node, "diagonalUp").unwrap_or(false),
            diagonal_down: bool_attr(node, "diagonalDown").unwrap_or(false),
        }
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum HAlign {
    /// Text left, numbers right, booleans and errors centred.
    #[default]
    General,
    Left,
    Center,
    Right,
    /// Repeat the content to fill the cell.
    Fill,
    Justify,
    CenterContinuous,
    Distributed,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum VAlign {
    Top,
    Center,
    #[default]
    Bottom,
    Justify,
    Distributed,
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct Alignment {
    pub horizontal: HAlign,
    pub vertical: VAlign,
    pub wrap_text: bool,
    /// Indent steps (to measure against Excel in X4).
    pub indent: u32,
    /// Degrees: 0–90 counter-clockwise, 91–180 clockwise (90 − value),
    /// 255 stacked vertically.
    pub text_rotation: u32,
    pub shrink_to_fit: bool,
    /// 0 by context, 1 left-to-right, 2 right-to-left.
    pub reading_order: u32,
    pub justify_last_line: bool,
}

impl Alignment {
    fn parse(node: Option<El>) -> Self {
        let Some(node) = node else {
            return Self::default();
        };
        Self {
            horizontal: match attr(node, "horizontal") {
                Some("left") => HAlign::Left,
                Some("center") => HAlign::Center,
                Some("right") => HAlign::Right,
                Some("fill") => HAlign::Fill,
                Some("justify") => HAlign::Justify,
                Some("centerContinuous") => HAlign::CenterContinuous,
                Some("distributed") => HAlign::Distributed,
                _ => HAlign::General,
            },
            vertical: match attr(node, "vertical") {
                Some("top") => VAlign::Top,
                Some("center") => VAlign::Center,
                Some("justify") => VAlign::Justify,
                Some("distributed") => VAlign::Distributed,
                _ => VAlign::Bottom,
            },
            wrap_text: bool_attr(node, "wrapText").unwrap_or(false),
            indent: u32_attr(node, "indent").unwrap_or(0).min(250),
            text_rotation: u32_attr(node, "textRotation")
                .filter(|r| *r <= 180 || *r == 255)
                .unwrap_or(0),
            shrink_to_fit: bool_attr(node, "shrinkToFit").unwrap_or(false),
            reading_order: u32_attr(node, "readingOrder").unwrap_or(0).min(2),
            justify_last_line: bool_attr(node, "justifyLastLine").unwrap_or(false),
        }
    }
}

/// A cell format (`xf`). The indexes point into [`Styles`]; an index out of
/// range reads as the first entry (`Styles::font` and the rest).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Xf {
    pub num_fmt_id: u32,
    pub font_id: u32,
    pub fill_id: u32,
    pub border_id: u32,
    /// The `cellStyleXfs` entry of the cell's named style (only in `cellXfs`).
    pub xf_id: Option<u32>,
    pub alignment: Alignment,
    /// Text that looks like a number was typed with a leading `'`.
    pub quote_prefix: bool,
    /// `applyNumberFormat` and the rest as written. Excel writes the
    /// resolved values into each `cellXfs` entry, so drawing uses the entry.
    pub apply_number_format: Option<bool>,
    pub apply_font: Option<bool>,
    pub apply_fill: Option<bool>,
    pub apply_border: Option<bool>,
    pub apply_alignment: Option<bool>,
}

impl Xf {
    fn parse(node: El) -> Self {
        Self {
            num_fmt_id: u32_attr(node, "numFmtId").unwrap_or(0),
            font_id: u32_attr(node, "fontId").unwrap_or(0),
            fill_id: u32_attr(node, "fillId").unwrap_or(0),
            border_id: u32_attr(node, "borderId").unwrap_or(0),
            xf_id: u32_attr(node, "xfId"),
            alignment: Alignment::parse(child(node, "alignment")),
            quote_prefix: bool_attr(node, "quotePrefix").unwrap_or(false),
            apply_number_format: bool_attr(node, "applyNumberFormat"),
            apply_font: bool_attr(node, "applyFont"),
            apply_fill: bool_attr(node, "applyFill"),
            apply_border: bool_attr(node, "applyBorder"),
            apply_alignment: bool_attr(node, "applyAlignment"),
        }
    }
}

/// A named cell style (`cellStyle`): "Normal" is `builtin_id` 0.
#[derive(Clone, Debug, PartialEq)]
pub struct CellStyle {
    pub name: String,
    pub xf_id: u32,
    pub builtin_id: Option<u32>,
}

#[derive(Clone, Debug, Default)]
pub struct Styles {
    /// Custom number format codes by id (164 up, or overriding built-ins).
    pub num_fmts: HashMap<u32, String>,
    pub fonts: Vec<Font>,
    pub fills: Vec<Fill>,
    pub borders: Vec<Border>,
    pub cell_style_xfs: Vec<Xf>,
    pub cell_xfs: Vec<Xf>,
    pub cell_styles: Vec<CellStyle>,
    /// `colors/indexedColors`, replacing the legacy palette.
    pub indexed_colors: Option<Vec<[u8; 4]>>,
    /// Differential formats of conditional formatting and table styles.
    pub dxfs: Vec<crate::conditional::Dxf>,
    /// The workbook's own table styles, by name.
    pub table_styles: HashMap<String, crate::table::TableStyle>,
}

static DEFAULT_XF: Xf = Xf {
    num_fmt_id: 0,
    font_id: 0,
    fill_id: 0,
    border_id: 0,
    xf_id: None,
    alignment: Alignment {
        horizontal: HAlign::General,
        vertical: VAlign::Bottom,
        wrap_text: false,
        indent: 0,
        text_rotation: 0,
        shrink_to_fit: false,
        reading_order: 0,
        justify_last_line: false,
    },
    quote_prefix: false,
    apply_number_format: None,
    apply_font: None,
    apply_fill: None,
    apply_border: None,
    apply_alignment: None,
};

static NO_FILL: Fill = Fill::None;

impl Styles {
    pub(crate) fn parse(root: El) -> Self {
        let list = |name: &'static str, item: &'static str| {
            child(root, name)
                .into_iter()
                .flat_map(move |n| children(n, item))
        };
        let dxfs: Vec<crate::conditional::Dxf> = list("dxfs", "dxf")
            .map(crate::conditional::Dxf::parse)
            .collect();
        Self {
            table_styles: list("tableStyles", "tableStyle")
                .filter_map(|n| {
                    let style = crate::table::TableStyle::parse(n, &dxfs);
                    Some((attr(n, "name")?.to_string(), style))
                })
                .collect(),
            num_fmts: list("numFmts", "numFmt")
                .filter_map(|n| {
                    Some((u32_attr(n, "numFmtId")?, attr(n, "formatCode")?.to_string()))
                })
                .collect(),
            fonts: list("fonts", "font").map(Font::parse).collect(),
            fills: list("fills", "fill").map(Fill::parse).collect(),
            borders: list("borders", "border").map(Border::parse).collect(),
            cell_style_xfs: list("cellStyleXfs", "xf").map(Xf::parse).collect(),
            cell_xfs: list("cellXfs", "xf").map(Xf::parse).collect(),
            cell_styles: list("cellStyles", "cellStyle")
                .map(|n| CellStyle {
                    name: attr(n, "name").unwrap_or("").to_string(),
                    xf_id: u32_attr(n, "xfId").unwrap_or(0),
                    builtin_id: u32_attr(n, "builtinId"),
                })
                .collect(),
            dxfs,
            indexed_colors: child(root, "colors")
                .and_then(|c| child(c, "indexedColors"))
                .map(|ic| {
                    children(ic, "rgbColor")
                        .map(|n| {
                            attr(n, "rgb")
                                .and_then(parse_argb)
                                .unwrap_or([0xFF, 0, 0, 0])
                        })
                        .collect()
                }),
        }
    }

    /// The cell format a cell's `s` names; the first (or a default) when out
    /// of range.
    pub fn xf(&self, index: u32) -> &Xf {
        self.cell_xfs
            .get(index as usize)
            .or_else(|| self.cell_xfs.first())
            .unwrap_or(&DEFAULT_XF)
    }

    /// The font at `id`, else the first one; `None` only when there are no fonts.
    pub fn font(&self, id: u32) -> Option<&Font> {
        self.fonts.get(id as usize).or_else(|| self.fonts.first())
    }

    /// The fill at `id`; none when out of range.
    pub fn fill(&self, id: u32) -> &Fill {
        self.fills.get(id as usize).unwrap_or(&NO_FILL)
    }

    pub fn border(&self, id: u32) -> Option<&Border> {
        self.borders.get(id as usize)
    }

    /// A custom format code; built-in ids (0–49) without one are X2's.
    pub fn num_fmt_code(&self, id: u32) -> Option<&str> {
        self.num_fmts.get(&id).map(String::as_str)
    }

    /// The Normal style's font, which sizes the columns (maximum digit
    /// width): the `cellStyleXfs` entry of built-in style 0, else the
    /// first font.
    pub fn normal_font(&self) -> Option<&Font> {
        let xf_id = self
            .cell_styles
            .iter()
            .find(|s| s.builtin_id == Some(0))
            .map_or(0, |s| s.xf_id);
        let font_id = self
            .cell_style_xfs
            .get(xf_id as usize)
            .map_or(0, |xf| xf.font_id);
        self.font(font_id)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const STYLES: &str = r#"<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="0.0%"/></numFmts>
  <fonts>
    <font><sz val="11"/><color theme="1"/><name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></font>
    <font><b/><i val="0"/><u val="double"/><sz val="999"/><color rgb="FFFF0000"/><name val="Arial"/><vertAlign val="superscript"/></font>
  </fonts>
  <fills>
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor theme="4" tint="0.39997558519241921"/><bgColor indexed="64"/></patternFill></fill>
    <fill><gradientFill degree="90"><stop position="0"><color theme="0"/></stop><stop position="1"><color rgb="FF00FF00"/></stop></gradientFill></fill>
  </fills>
  <borders>
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border diagonalUp="1"><start style="thin"><color auto="1"/></start><end style="double"/><top style="bogus"/><bottom style="mediumDashDot"><color indexed="10"/></bottom><diagonal style="hair"/></border>
  </borders>
  <cellStyleXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf fontId="1"/></cellStyleXfs>
  <cellXfs>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="1" fillId="2" borderId="1" xfId="0" applyAlignment="1" quotePrefix="1">
      <alignment horizontal="centerContinuous" vertical="top" wrapText="1" indent="2" textRotation="255"/>
    </xf>
  </cellXfs>
  <cellStyles><cellStyle name="Bom" xfId="1" builtinId="26"/><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  <colors><indexedColors><rgbColor rgb="FF000000"/><rgbColor rgb="00112233"/></indexedColors></colors>
</styleSheet>"#;

    #[test]
    fn parses_every_list() {
        let doc = roxmltree::Document::parse(STYLES).unwrap();
        let s = Styles::parse(doc.root_element());
        assert_eq!(s.num_fmt_code(164), Some("0.0%"));
        assert_eq!(s.fonts.len(), 2);
        let f = &s.fonts[1];
        assert!(f.bold && !f.italic);
        assert_eq!(f.underline, Underline::Double);
        assert_eq!(f.size, None, "999 pt is past Excel's 409");
        assert_eq!(f.vert_align, VertAlign::Superscript);
        assert_eq!(f.color.unwrap().kind, ColorKind::Argb([0xFF, 0xFF, 0, 0]));
        assert_eq!(s.fonts[0].scheme, Some(FontScheme::Minor));
        assert_eq!(
            s.normal_font().unwrap().name.as_deref(),
            Some("Aptos Narrow")
        );

        assert_eq!(s.fills[0], Fill::None);
        let Fill::Pattern { pattern, fg, bg } = &s.fills[2] else {
            panic!("{:?}", s.fills[2]);
        };
        assert_eq!(*pattern, Pattern::Solid);
        assert_eq!(fg.unwrap().kind, ColorKind::Theme(4));
        assert!((fg.unwrap().tint - 0.4).abs() < 1e-4);
        assert_eq!(bg.unwrap().kind, ColorKind::Indexed(64));
        let Fill::Gradient(g) = &s.fills[3] else {
            panic!("{:?}", s.fills[3]);
        };
        assert_eq!((g.degree, g.stops.len(), g.path), (90.0, 2, false));

        let b = &s.borders[1];
        assert_eq!(b.left.style, BorderStyle::Thin);
        assert_eq!(b.left.color.unwrap().kind, ColorKind::Auto);
        assert_eq!(b.right.style, BorderStyle::Double);
        assert_eq!(b.top.style, BorderStyle::None);
        assert_eq!(b.bottom.style, BorderStyle::MediumDashDot);
        assert!(b.diagonal_up && !b.diagonal_down);

        let xf = s.xf(1);
        assert_eq!(
            (xf.num_fmt_id, xf.font_id, xf.fill_id, xf.border_id),
            (164, 1, 2, 1)
        );
        assert!(xf.quote_prefix);
        assert_eq!(xf.alignment.horizontal, HAlign::CenterContinuous);
        assert_eq!(xf.alignment.vertical, VAlign::Top);
        assert!(xf.alignment.wrap_text);
        assert_eq!((xf.alignment.indent, xf.alignment.text_rotation), (2, 255));
        assert_eq!(s.xf(99), s.xf(0), "out of range reads as the first");
        assert_eq!(s.indexed_colors.as_ref().unwrap()[1], [0, 0x11, 0x22, 0x33]);
    }

    #[test]
    fn empty_stylesheet_has_defaults() {
        let doc = roxmltree::Document::parse("<styleSheet/>").unwrap();
        let s = Styles::parse(doc.root_element());
        assert_eq!(s.xf(3).alignment.vertical, VAlign::Bottom);
        assert!(s.font(0).is_none() && s.normal_font().is_none());
        assert_eq!(*s.fill(7), Fill::None);
    }
}
