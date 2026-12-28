//! Text in a shape (roadmap P4), as PowerPoint's PDF export lays it out
//! (docs/MEASUREMENTS.md "Entrelinha no PowerPoint" and "Texto em caixa"):
//!
//! - the text sits in the geometry's text rectangle less the insets (7.2 pt
//!   left and right, 3.6 pt top and bottom unless `a:bodyPr` says), wraps
//!   at its width unless `wrap="none"`, and is anchored at the top, middle
//!   or bottom, overflowing from there;
//! - a single line is 1.2 × the size, split at the font's Windows
//!   ascent/descent; taller lines put the baseline at 0.75 of their
//!   height, shorter ones a natural descent above the bottom but no higher
//!   than 0.75; the first paragraph's space before is dropped;
//! - a bullet stands at `marL + indent` (everything moves right when that
//!   is negative), the first line's text at `marL` or right after the
//!   bullet when that is wider; bullets never change the line height;
//!   automatic numbers count up while the scheme and start repeat at a
//!   level, through deeper levels;
//! - `normAutofit` scales sizes by `fontScale` rounded to whole points and
//!   takes `lnSpcReduction` off the line spacing;
//! - superscript and subscript are 2/3 of the size, raised by `baseline` ×
//!   the size; small caps draw lower case as capitals at 0.8 of the size;
//!   underline and strikeout come from the font's `post` and `OS/2`;
//! - the text turns with its shape; a vertical flip turns it 180°, a
//!   horizontal flip leaves it;
//! - vertical text (`vert`), text turned in its shape (`rot`, `upright`),
//!   columns, tab stops, `anchorCtr`, highlights, hyperlinks and the
//!   underline styles follow `pptx/probe-text-layout`;
//! - with `vertOverflow="clip"`, a line that ends below the bottom inset
//!   is left out whole (measured in Excel).
//!
//! Excel lays a shape's text out by the same rules in its printer's
//! 600-dpi pixels ([`App::Excel`], `xlsx/probe-shapes`, docs/MEASUREMENTS.md
//! "Formas no Excel"): sizes round to whole pixels of ppem (11 pt draws at
//! 92 px, 11.04 pt), a single line is the font's line box (the one its
//! split comes from) at that ppem rounded to whole pixels (Calibri 2500/2048
//! × 92 = 112 px, not 1.2 × the size), and advances are the `hdmx` record's
//! or the outline's rounded to the pixel, as in Excel's cells.

use std::collections::{HashMap, HashSet};
use std::sync::Arc;

use drawingml::props::{Color, Fill};
use drawingml::text::{
    Align as TextAlign, Anchor, Autofit, Bullet, BulletColor, BulletFont, BulletSize, EmbeddedFont,
    ParaProps, ResolvedText, RunKind, RunProps, Spacing,
};
use drawingml::{ShapeGeometry, Theme};
use office_fonts::metrics::HintedAdvances;
use office_fonts::table::FontTable;
use office_fonts::{EmbeddedFonts, FontContext, FontEntry, FontIndex, register_font};
use pdf_out::canvas::{Content, concat};
use pdf_out::document::DocumentWriter;
use pdf_writer::types::TextRenderingMode;
use pdf_writer::{Name, Ref, Str};
use text_layout::{
    Align, BreakRules, LineBox, LineSpacing, POWERPOINT_ADVANCE_GRID,
    POWERPOINT_TALL_LINE_BASELINE, ParagraphStyle, Span, TabAlign, Tabs, draw_paragraph, layout,
    powerpoint_kerns,
};

use crate::App;
use crate::colors::Scheme;
use crate::effects::Effects;
use crate::paint::{Paint, Painter, Stroke};
use crate::place::Placement;

/// Excel's printer: its text is laid out in these pixels per inch.
const EXCEL_DPI: f32 = 600.0;

/// What a face's lines are: the share above the baseline and, per em, the
/// height of its line box (Excel's single line).
#[derive(Clone, Copy, Debug)]
struct FaceLine {
    split: f32,
    height: f32,
}

impl FaceLine {
    fn of(entry: &FontEntry) -> Self {
        let measured = match (&entry.font_path, &entry.embedded_data) {
            (Some(path), _) => office_fonts::metrics::file_line_box(path, entry.face_index),
            (None, Some(data)) => office_fonts::metrics::data_line_box(data, entry.face_index),
            (None, None) => None,
        };
        Self {
            split: text_layout::office_split(entry),
            height: measured.map_or(UNMEASURED_LINE, |(a, d)| a + d),
        }
    }
}

/// Arial's line box per em (usWin 1854 + 434 of 2048), for a face that
/// cannot be read.
const UNMEASURED_LINE: f32 = (1854.0 + 434.0) / 2048.0;

/// DrawingML's default insets: 0.1" left and right, 0.05" top and bottom.
const DEFAULT_INSETS: [f32; 4] = [7.2, 3.6, 7.2, 3.6];
/// The size of a run that inherits none (the default text style's).
const DEFAULT_SIZE: f32 = 18.0;
/// Superscript and subscript size, of the run's.
const SCRIPT_SCALE: f32 = 2.0 / 3.0;
/// Small capitals' size, of the run's.
const SMALL_CAPS_SCALE: f32 = 0.8;

#[derive(Clone, Debug, PartialEq, Eq, Hash, PartialOrd, Ord)]
pub struct FontKey {
    pub name: String,
    pub bold: bool,
    pub italic: bool,
}

/// `defTabSz` when nothing gives it: an inch.
const DEFAULT_TAB: f32 = 72.0;

/// Stacked letters (`wordArtVert`): the side of a letter's cell and its
/// baseline, per point of size (Arial at 18 pt: 23.52 and 19.7 pt).
const STACKED_CELL: f32 = 1.307;
const STACKED_BASELINE: f32 = 0.838;

/// Lines under and through text. Dashes are in thicknesses of the font's
/// underline, on and off in turn.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Rule {
    Single,
    Double,
    Heavy,
    Dashed {
        dash: &'static [f32],
        heavy: bool,
    },
    /// Zigzags, the half wave and its height in thicknesses.
    Wavy {
        half: f32,
        line: f32,
        twice: bool,
    },
}

/// How a run is painted, beyond a plain opaque colour.
#[derive(Clone, Debug, Default)]
struct Ink {
    /// None: not filled.
    fill: Option<Paint>,
    line: Option<Stroke>,
}

/// Which way a text body runs in its box (`vert`).
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
enum Direction {
    #[default]
    Horizontal,
    /// Turned a quarter clockwise: lines go from right to left.
    Clockwise,
    /// Turned a quarter back: lines go up, from left to right.
    Counter,
    /// Turned clockwise with the lines from left to right.
    Mongolian,
    /// Upright letters one under another, a line in a column.
    Stacked { from_right: bool },
}

impl Direction {
    fn of(vert: Option<&str>) -> Self {
        match vert {
            Some("vert" | "eaVert") => Self::Clockwise,
            Some("vert270") => Self::Counter,
            Some("mongolianVert") => Self::Mongolian,
            Some("wordArtVert") => Self::Stacked { from_right: false },
            Some("wordArtVertRtl") => Self::Stacked { from_right: true },
            _ => Self::Horizontal,
        }
    }

    fn turned(self) -> bool {
        matches!(self, Self::Clockwise | Self::Counter | Self::Mongolian)
    }
}

/// How one piece of text draws.
#[derive(Clone, Debug)]
struct Style {
    key: FontKey,
    /// The run's East Asian font, for its East Asian characters.
    east_asian: Option<FontKey>,
    /// The run's Latin font when the piece is drawn in its East Asian one:
    /// the line keeps the Latin font's box.
    line_key: Option<FontKey>,
    size: f32,
    color: [u8; 3],
    rise: f32,
    kern: bool,
    letter_spacing: f32,
    underline: Option<Rule>,
    underline_color: Option<[u8; 3]>,
    strike: Option<Rule>,
    highlight: Option<[u8; 3]>,
    ink: Option<Arc<Ink>>,
    effects: Option<Arc<Effects>>,
}

#[derive(Clone, Debug)]
struct Piece {
    text: String,
    style: Style,
}

#[derive(Clone, Debug)]
struct PreparedParagraph {
    pieces: Vec<Piece>,
    /// The paragraph mark: an empty paragraph's line.
    end: Style,
    bullet: Option<Piece>,
    margin_left: f32,
    margin_right: f32,
    indent: f32,
    align: Align,
    line_spacing: LineSpacing,
    /// Where the baseline of a tall line sits ([`ParagraphStyle`]).
    tall_line: f32,
    before: f32,
    after: f32,
    tabs: Vec<(f32, TabAlign)>,
    default_tab: f32,
}

/// A text body turned into styled pieces, ready to measure and draw.
#[derive(Clone, Debug)]
pub struct Prepared {
    paragraphs: Vec<PreparedParagraph>,
    insets: [f32; 4],
    anchor: Anchor,
    wrap: bool,
    /// `vertOverflow="clip"`: lines that end past the bottom inset are not
    /// drawn.
    clip: bool,
    direction: Direction,
    /// `rot`, in degrees.
    rotation: f64,
    /// Stays level in a turned shape.
    upright: bool,
    /// How many, and the space between them.
    columns: (u32, f32),
    /// `anchorCtr`: the block of lines is centred across the box.
    anchor_center: bool,
    /// `spcFirstLastPara`.
    outer_spacing: bool,
}

/// What preparing needs from the slide.
pub struct Env<'a> {
    pub theme: &'a Theme,
    /// The host's colours (a slide's colour map, a workbook's theme).
    pub scheme: &'a dyn Scheme,
    /// The slide's number, for `slidenum` fields.
    pub slide_number: usize,
    /// The machine's fonts: an East Asian font that is not there gives way.
    pub fonts: &'a FontIndex,
}

impl Env<'_> {
    fn color(&self, color: &Color) -> Option<[u8; 3]> {
        self.scheme.resolve(color, None).map(|(rgb, _)| rgb)
    }

    /// The run's paint when a plain colour does not do.
    fn ink(&self, props: &RunProps) -> Option<Ink> {
        let line = props
            .line
            .as_ref()
            .and_then(|l| self.scheme.line_stroke(l, None));
        let fill = match &props.fill {
            Some(f @ (Fill::Solid(_) | Fill::Gradient(_) | Fill::Pattern { .. })) => {
                self.scheme.paint(f, None, None)
            }
            Some(Fill::None) => None,
            _ => Some(Paint::Solid {
                rgb: [0, 0, 0],
                alpha: 1.0,
            }),
        };
        let plain = matches!(&fill, Some(Paint::Solid { alpha, .. }) if *alpha >= 1.0);
        (line.is_some() || !plain).then_some(Ink { fill, line })
    }

    fn fill_color(&self, fill: Option<&Fill>) -> [u8; 3] {
        match fill {
            Some(Fill::Solid(c)) => self.color(c),
            // What draws no ink (bullets, underlines) takes the first
            // colour. ponytail: a picture fill draws black.
            Some(Fill::Gradient(g)) => g.stops.first().and_then(|s| self.color(&s.color)),
            Some(Fill::Pattern { fg, .. }) => fg.as_ref().and_then(|c| self.color(c)),
            _ => None,
        }
        .unwrap_or([0, 0, 0])
    }

    fn font_name(&self, face: Option<&str>) -> String {
        face.filter(|f| !f.is_empty())
            .and_then(|f| self.theme.typeface(f))
            .or_else(|| Some(self.theme.minor.as_str()).filter(|f| !f.is_empty()))
            .unwrap_or("Calibri")
            .to_string()
    }

    /// The font a run draws its East Asian characters in, as PowerPoint
    /// picks it (`pptx/probe-east-asian-font`, docs/MEASUREMENTS.md "Fonte
    /// para o que falta"): the run's `ea` typeface, else the theme's font
    /// for the run's language (`ja-JP` 游ゴシック, `ko-KR` 맑은 고딕), else
    /// MS Gothic; each only when installed. None when none is.
    fn east_asian_name(&self, props: &RunProps) -> Option<String> {
        let installed = |name: &&str| self.fonts.has_family(name);
        props
            .east_asian
            .as_deref()
            .filter(|f| !f.is_empty() && !f.starts_with('+'))
            .filter(installed)
            .or_else(|| {
                self.theme
                    .east_asian_typeface("+mn-ea", props.lang.as_deref())
                    .filter(installed)
            })
            .or_else(|| Some(DEFAULT_EAST_ASIAN).filter(installed))
            .map(str::to_string)
    }
}

/// PowerPoint's East Asian font when neither the run nor the theme names
/// one that is installed (and Excel's for Han characters).
const DEFAULT_EAST_ASIAN: &str = "MS Gothic";

/// `fontScale` applied to a size: PowerPoint draws whole points.
fn scaled(size: f32, scale: f32) -> f32 {
    if scale < 1.0 {
        (size * scale).round().max(1.0)
    } else {
        size
    }
}

/// `u` (`pptx/probe-text-layout`, docs/MEASUREMENTS.md "Sublinhados").
fn underline(value: Option<&str>) -> Option<Rule> {
    const DOT: &[f32] = &[1.0, 1.0];
    const DASH: &[f32] = &[3.0, 2.0];
    const LONG: &[f32] = &[7.0, 4.0];
    const DOT_DASH: &[f32] = &[3.0, 2.0, 1.0, 2.0];
    const DOT_DOT_DASH: &[f32] = &[3.0, 2.0, 1.0, 2.0, 1.0, 2.0];
    let dashed = |dash, heavy| Some(Rule::Dashed { dash, heavy });
    let wavy = |half, line, twice| Some(Rule::Wavy { half, line, twice });
    match value? {
        "none" => None,
        "dbl" => Some(Rule::Double),
        "heavy" => Some(Rule::Heavy),
        "dotted" => dashed(DOT, false),
        "dottedHeavy" => dashed(DOT, true),
        "dash" => dashed(DASH, false),
        "dashHeavy" => dashed(DASH, true),
        "dashLong" => dashed(LONG, false),
        "dashLongHeavy" => dashed(LONG, true),
        "dotDash" => dashed(DOT_DASH, false),
        "dotDashHeavy" => dashed(DOT_DASH, true),
        "dotDotDash" => dashed(DOT_DOT_DASH, false),
        "dotDotDashHeavy" => dashed(DOT_DOT_DASH, true),
        "wavy" => wavy(1.91, 0.09, false),
        "wavyHeavy" => wavy(1.45, 0.55, false),
        "wavyDbl" => wavy(0.91, 0.09, true),
        _ => Some(Rule::Single),
    }
}

fn strike(value: Option<&str>) -> Option<Rule> {
    match value? {
        "sngStrike" => Some(Rule::Single),
        "dblStrike" => Some(Rule::Double),
        _ => None,
    }
}

fn style(props: &RunProps, env: &Env, scale: f32) -> Style {
    let size = scaled(props.size.unwrap_or(DEFAULT_SIZE), scale);
    let baseline = props.baseline.unwrap_or(0.0);
    let (draw_size, rise) = if baseline != 0.0 {
        (size * SCRIPT_SCALE, baseline * size)
    } else {
        (size, 0.0)
    };
    let (bold, italic) = (props.bold.unwrap_or(false), props.italic.unwrap_or(false));
    // A hyperlink takes the theme's colour over the run's own, and a line.
    let linked = props.hyperlink == Some(true);
    let link = (linked && props.hyperlink_own_color != Some(true))
        .then(|| env.scheme.scheme("hlink"))
        .flatten();
    let effects = props.effects.as_ref().map(|list| {
        env.scheme
            .shape_effects(Some(list), None, &Default::default())
            .of_run(f64::from(draw_size))
    });
    Style {
        key: FontKey {
            name: env.font_name(props.latin.as_deref()),
            bold,
            italic,
        },
        east_asian: env
            .east_asian_name(props)
            .map(|name| FontKey { name, bold, italic }),
        line_key: None,
        size: draw_size,
        color: link.unwrap_or_else(|| env.fill_color(props.fill.as_ref())),
        rise,
        kern: props.kern.is_some_and(|k| {
            powerpoint_kerns(
                (draw_size * 100.0).round() as u32,
                (k.max(0.0) * 100.0).round() as u32,
            )
        }),
        letter_spacing: props.spacing.unwrap_or(0.0),
        underline: underline(props.underline.as_deref()).or(linked.then_some(Rule::Single)),
        underline_color: props
            .underline_fill
            .as_ref()
            .map(|f| env.fill_color(Some(f))),
        strike: strike(props.strike.as_deref()),
        highlight: props.highlight.as_ref().and_then(|c| env.color(c)),
        ink: match link {
            Some(_) => None,
            None => env.ink(props).map(Arc::new),
        },
        effects: effects.filter(|e| !e.is_empty()).map(Arc::new),
    }
}

/// A run's text as drawn: capitals for `cap="all"`, and for `cap="small"`
/// lower case as smaller capitals.
fn cased(text: &str, props: &RunProps, base: &Style) -> Vec<Piece> {
    match props.caps.as_deref() {
        Some("all") => vec![Piece {
            text: text.to_uppercase(),
            style: base.clone(),
        }],
        Some("small") => {
            let mut out: Vec<Piece> = Vec::new();
            for ch in text.chars() {
                let lower = ch.is_lowercase();
                let up: String = ch.to_uppercase().collect();
                match out.last_mut() {
                    Some(p) if (p.style.size < base.size) == lower => p.text.push_str(&up),
                    _ => {
                        let mut style = base.clone();
                        if lower {
                            style.size *= SMALL_CAPS_SCALE;
                        }
                        out.push(Piece { text: up, style });
                    }
                }
            }
            out
        }
        _ => vec![Piece {
            text: text.to_string(),
            style: base.clone(),
        }],
    }
}

/// `piece` cut where its East Asian characters go to the run's East Asian
/// font; the line keeps the Latin font's box.
fn east_asian_pieces(piece: Piece) -> Vec<Piece> {
    let Some(ea) = piece
        .style
        .east_asian
        .clone()
        .filter(|ea| *ea != piece.style.key)
    else {
        return vec![piece];
    };
    let mut out: Vec<Piece> = Vec::new();
    for c in piece.text.chars() {
        let east = office_fonts::script::is_east_asian_char(c);
        match out.last_mut() {
            Some(p) if p.style.line_key.is_some() == east => p.text.push(c),
            _ => {
                let mut style = piece.style.clone();
                if east {
                    style.line_key = Some(std::mem::replace(&mut style.key, ea.clone()));
                }
                out.push(Piece {
                    text: c.to_string(),
                    style,
                });
            }
        }
    }
    out
}

/// An automatic number as PowerPoint writes it for `scheme`.
fn number(scheme: &str, n: u32) -> String {
    let n = n.max(1);
    let alpha = |upper: bool| {
        // a … z, then aa … zz, aaa …
        let letter = (b'a' + ((n - 1) % 26) as u8) as char;
        let letter = if upper {
            letter.to_ascii_uppercase()
        } else {
            letter
        };
        std::iter::repeat_n(letter, ((n - 1) / 26 + 1).min(32) as usize).collect::<String>()
    };
    let roman = |upper: bool| {
        let mut v = n.min(3999);
        let mut s = String::new();
        for (value, digits) in [
            (1000, "m"),
            (900, "cm"),
            (500, "d"),
            (400, "cd"),
            (100, "c"),
            (90, "xc"),
            (50, "l"),
            (40, "xl"),
            (10, "x"),
            (9, "ix"),
            (5, "v"),
            (4, "iv"),
            (1, "i"),
        ] {
            while v >= value {
                s.push_str(digits);
                v -= value;
            }
        }
        if upper { s.to_uppercase() } else { s }
    };
    let (body, form) = if let Some(f) = scheme.strip_prefix("alphaLc") {
        (alpha(false), f)
    } else if let Some(f) = scheme.strip_prefix("alphaUc") {
        (alpha(true), f)
    } else if let Some(f) = scheme.strip_prefix("romanLc") {
        (roman(false), f)
    } else if let Some(f) = scheme.strip_prefix("romanUc") {
        (roman(true), f)
    } else if let Some(f) = scheme.strip_prefix("arabic") {
        (n.to_string(), f)
    } else {
        // ponytail: the East Asian, Hebrew, Arabic and Thai schemes count
        // in Arabic digits.
        (n.to_string(), "Period")
    };
    match form {
        "ParenR" => format!("{body})"),
        "ParenBoth" => format!("({body})"),
        "Plain" => body,
        "Minus" => format!("- {body} -"),
        _ => format!("{body}."),
    }
}

fn spacing_points(spacing: Option<Spacing>, size: f32) -> f32 {
    match spacing {
        Some(Spacing::Points(p)) => p.max(0.0),
        Some(Spacing::Percent(p)) => (p * 1.2 * size).max(0.0),
        None => 0.0,
    }
}

/// Turn a resolved text body into styled pieces.
pub fn prepare(text: &ResolvedText, env: &Env) -> Prepared {
    let (scale, reduction) = match text.body.autofit {
        Some(Autofit::Normal {
            font_scale,
            line_reduction,
        }) => (font_scale, line_reduction),
        _ => (1.0, 0.0),
    };
    // Per level: the scheme, start and last number of a running list.
    let mut counters: [Option<(String, u32, u32)>; 9] = Default::default();
    let mut paragraphs = Vec::with_capacity(text.paragraphs.len());
    for p in &text.paragraphs {
        let props: &ParaProps = &p.props;
        let mut pieces = Vec::new();
        for r in &p.runs {
            let text = match &r.kind {
                RunKind::Text(t) => t.clone(),
                RunKind::Break => "\n".to_string(),
                RunKind::Field { kind, text } => match kind.as_deref() {
                    Some(k) if k.eq_ignore_ascii_case("slidenum") => env.slide_number.to_string(),
                    _ => text.clone(),
                },
            };
            if text.is_empty() {
                continue;
            }
            let base = style(&r.props, env, scale);
            pieces.extend(
                cased(&text, &r.props, &base)
                    .into_iter()
                    .flat_map(east_asian_pieces),
            );
        }
        let end = style(&p.end, env, scale);
        let first = pieces.first().map_or(&end, |piece| &piece.style).clone();
        let has_text = pieces.iter().any(|piece| piece.text.trim() != "");

        let level = p.level.min(8);
        for c in counters.iter_mut().skip(level + 1) {
            *c = None;
        }
        let bullet_text = match &props.bullet {
            Some(Bullet::Char(c)) if has_text => Some(c.clone()),
            Some(Bullet::AutoNumber { scheme, start_at }) if has_text => {
                let n = match &counters[level] {
                    Some((s, start, last)) if s == scheme && start == start_at => {
                        last.saturating_add(1)
                    }
                    _ => *start_at,
                };
                counters[level] = Some((scheme.clone(), *start_at, n));
                Some(number(scheme, n))
            }
            _ => {
                if has_text {
                    counters[level] = None;
                }
                None
            }
        };
        let bullet = bullet_text.filter(|t| !t.is_empty()).map(|text| {
            let mut s = first.clone();
            s.rise = 0.0;
            s.letter_spacing = 0.0;
            s.underline = None;
            s.strike = None;
            s.highlight = None;
            s.ink = None;
            s.effects = None;
            let text_size = first.size;
            s.size = match props.bullet_size {
                Some(BulletSize::Percent(pct)) => text_size * pct.clamp(0.25, 4.0),
                Some(BulletSize::Points(pt)) => scaled(pt, scale),
                _ => text_size,
            }
            .max(1.0);
            if let Some(BulletFont::Font(face)) = &props.bullet_font {
                s.key = FontKey {
                    name: env.font_name(Some(face)),
                    bold: false,
                    italic: false,
                };
            }
            if let Some(BulletColor::Color(c)) = &props.bullet_color {
                s.color = env.color(c).unwrap_or(s.color);
            }
            Piece { text, style: s }
        });

        let line_spacing = match props.line_spacing {
            Some(Spacing::Points(pt)) => LineSpacing::Exact(pt.max(0.0)),
            Some(Spacing::Percent(pct)) => LineSpacing::Multiple((pct - reduction).max(0.0)),
            None => LineSpacing::Multiple((1.0 - reduction).max(0.0)),
        };
        paragraphs.push(PreparedParagraph {
            before: spacing_points(props.space_before, first.size),
            after: spacing_points(props.space_after, first.size),
            pieces,
            end,
            bullet,
            margin_left: props.margin_left.unwrap_or(0.0),
            margin_right: props.margin_right.unwrap_or(0.0),
            indent: props.indent.unwrap_or(0.0),
            align: match props.align {
                Some(TextAlign::Center) => Align::Center,
                Some(TextAlign::Right) => Align::Right,
                Some(TextAlign::Justify | TextAlign::JustifyLow) => Align::Justify,
                Some(TextAlign::Distributed | TextAlign::ThaiDistributed) => Align::Distribute,
                _ => Align::Left,
            },
            line_spacing,
            tall_line: POWERPOINT_TALL_LINE_BASELINE,
            tabs: props
                .tabs
                .iter()
                .flatten()
                .map(|t| {
                    let align = match t.align.as_str() {
                        "ctr" => TabAlign::Center,
                        "r" => TabAlign::Right,
                        "dec" => TabAlign::Decimal,
                        _ => TabAlign::Left,
                    };
                    (t.position, align)
                })
                .collect(),
            default_tab: props
                .default_tab
                .filter(|t| *t >= 1.0)
                .unwrap_or(DEFAULT_TAB),
        });
    }
    let body = &text.body;
    let direction = Direction::of(body.vertical.as_deref());
    if let Direction::Stacked { .. } = direction {
        paragraphs.iter_mut().for_each(stack);
    }
    Prepared {
        paragraphs,
        insets: std::array::from_fn(|i| body.insets[i].unwrap_or(DEFAULT_INSETS[i]).max(0.0)),
        anchor: body.anchor.unwrap_or(Anchor::Top),
        wrap: body.wrap.unwrap_or(true),
        clip: body.vert_overflow.as_deref() == Some("clip"),
        direction,
        rotation: f64::from(body.rotation.unwrap_or(0.0)),
        upright: body.upright.unwrap_or(false),
        columns: (
            body.columns.unwrap_or(1).max(1),
            body.column_spacing.unwrap_or(0.0).max(0.0),
        ),
        anchor_center: body.anchor_center.unwrap_or(false),
        outer_spacing: body.outer_spacing.unwrap_or(false),
    }
}

/// A paragraph as a column of upright letters.
fn stack(p: &mut PreparedParagraph) {
    let mut size = p.end.size;
    for piece in &mut p.pieces {
        size = size.max(piece.style.size);
        let mut out = String::with_capacity(piece.text.len() * 2);
        for c in piece.text.chars().filter(|c| *c != '\n') {
            out.push(c);
            out.push('\n');
        }
        piece.text = out;
    }
    if let Some(last) = p.pieces.last_mut() {
        last.text.pop();
    }
    p.bullet = None;
    p.align = Align::Center;
    (p.margin_left, p.margin_right, p.indent) = (0.0, 0.0, 0.0);
    (p.before, p.after) = (0.0, 0.0);
    p.line_spacing = LineSpacing::Exact(size * STACKED_CELL);
    p.tall_line = STACKED_BASELINE;
}

impl Prepared {
    /// The fonts and characters it draws with.
    pub fn collect(&self, keys: &mut HashSet<FontKey>, chars: &mut HashSet<char>) {
        for p in &self.paragraphs {
            for piece in p.pieces.iter().chain(&p.bullet) {
                keys.insert(piece.style.key.clone());
                chars.extend(piece.text.chars());
            }
            keys.insert(p.end.key.clone());
        }
    }

    pub fn is_empty(&self) -> bool {
        self.paragraphs
            .iter()
            .all(|p| p.pieces.iter().all(|piece| piece.text.trim().is_empty()))
    }

    /// The text set in a table cell: the cell's insets (left, top, right,
    /// bottom), anchor and direction (`vert`), always wrapping.
    pub fn in_cell(mut self, insets: [f32; 4], anchor: Anchor, vertical: Option<&str>) -> Self {
        let direction = Direction::of(vertical);
        // ponytail: stacked letters in a cell stay horizontal.
        if direction.turned() {
            self.direction = direction;
        }
        self.insets = insets.map(|v| v.max(0.0));
        self.anchor = anchor;
        self.wrap = true;
        self
    }

    pub fn insets(&self) -> [f32; 4] {
        self.insets
    }
}

/// One line of text in one style, placed by its caller (a chart's labels).
#[derive(Clone, Debug)]
pub struct Label {
    text: String,
    style: Style,
}

impl Label {
    pub fn new(text: &str, props: &RunProps, env: &Env) -> Self {
        let style = style(props, env, 1.0);
        let text = match props.caps.as_deref() {
            Some("all") => text.to_uppercase(),
            _ => text.to_string(),
        };
        Self { text, style }
    }

    pub fn text(&self) -> &str {
        &self.text
    }

    pub fn size(&self) -> f32 {
        self.style.size
    }

    pub fn collect(&self, keys: &mut HashSet<FontKey>, chars: &mut HashSet<char>) {
        keys.insert(self.style.key.clone());
        chars.extend(self.text.chars());
    }

    /// The line laid out on its own (kerning as PowerPoint applies it).
    fn laid<'a>(&'a self, fonts: &'a Fonts) -> Option<(text_layout::Paragraph, Span<'a>)> {
        let span = span(&self.text, &self.style, fonts)?;
        let para = layout(
            std::slice::from_ref(&span),
            f32::MAX,
            false,
            &ParagraphStyle::default(),
        );
        Some((para, span))
    }

    /// The advance of the whole line.
    pub fn width(&self, fonts: &Fonts) -> f32 {
        self.laid(fonts)
            .and_then(|(p, _)| p.lines.first().map(|l| l.width))
            .unwrap_or(0.0)
    }

    /// Draw the line from `x` on the baseline `y`, in the current space.
    pub fn draw(&self, content: &mut Content, fonts: &Fonts, x: f32, y: f32) {
        if self.text.is_empty() || ![x, y].iter().all(|v| v.is_finite()) {
            return;
        }
        let Some((para, span)) = self.laid(fonts) else {
            return;
        };
        let Some(line) = para.lines.first() else {
            return;
        };
        draw_paragraph(
            content,
            &para,
            std::slice::from_ref(&span),
            x,
            y + line.baseline,
        );
    }
}

/// A chart's text laid out with the presentation's fonts.
pub struct ChartText<'a> {
    pub env: &'a Env<'a>,
    pub fonts: &'a Fonts,
}

impl crate::chart::TextHost for ChartText<'_> {
    fn width(&self, label: &crate::chart::Label) -> f32 {
        Label::new(&label.text, &label.props, self.env).width(self.fonts)
    }

    fn draw(&self, content: &mut Content, label: &crate::chart::Label, x: f32, y: f32) {
        Label::new(&label.text, &label.props, self.env).draw(content, self.fonts, x, y);
    }
}

/// The embedded faces of the families `keys` name, decoded from Embedded
/// OpenType, keyed as `office_fonts` looks them up. A face that does not
/// decode is left out (the text falls back as if it were not there).
fn embedded_fonts(keys: &[FontKey], carried: &[EmbeddedFont]) -> EmbeddedFonts {
    let mut out = EmbeddedFonts::new();
    for font in carried {
        let family = font.typeface.to_lowercase();
        if !keys.iter().any(|k| k.name.to_lowercase() == family) {
            continue;
        }
        for bold in [false, true] {
            for italic in [false, true] {
                let Some(eot) = &font.faces[EmbeddedFont::slot(bold, italic)] else {
                    continue;
                };
                match office_fonts::eot::decode_eot(eot) {
                    Some(ttf) => {
                        out.entry((family.clone(), bold, italic))
                            .or_insert_with(|| Arc::new(ttf));
                    }
                    None => log::warn!("embedded font {:?} does not decode", font.typeface),
                }
            }
        }
    }
    out
}

/// The `hdmx` records of a registered face for `chars`.
fn face_hdmx(entry: &FontEntry, chars: &HashSet<char>) -> HintedAdvances {
    match (&entry.font_path, &entry.embedded_data) {
        (Some(path), _) => office_fonts::metrics::file_hdmx(path, entry.face_index, chars),
        (None, Some(data)) => office_fonts::metrics::data_hdmx(data, entry.face_index, chars),
        (None, None) => Vec::new(),
    }
}

/// The fonts registered for the document, with their line split.
pub struct Fonts {
    entries: Vec<(FontEntry, FaceLine)>,
    by_key: HashMap<FontKey, usize>,
    /// Faces for characters the run fonts lack, each with the characters it
    /// draws (`office_fonts::rescue_fonts`: Arial, Cambria Math, Sans Serif
    /// Collection, Segoe UI Symbol …, as PowerPoint picks them).
    rescue: Vec<(FontEntry, HashSet<char>)>,
    /// The line split of each rescue face: it moves the baseline of the
    /// line it draws in ([`Span::face_box`]).
    rescue_split: Vec<FaceLine>,
    /// Whose metrics the text is laid out in.
    app: App,
    /// Excel: each face's `hdmx` records by PDF name.
    hdmx: HashMap<String, HintedAdvances>,
    /// Excel: a size the font's `hdmx` lacks.
    unhinted: HashMap<char, u8>,
    /// Font files read for glyph outlines ([`Self::with_face`]).
    files: std::cell::RefCell<HashMap<std::path::PathBuf, Option<std::rc::Rc<Vec<u8>>>>>,
}

impl Fonts {
    /// Register every font the text uses, named `{prefix}1`, `{prefix}2` …
    /// in the page resources, for text laid out as `app` lays it out. A
    /// family the machine lacks is drawn with the document's embedded copy
    /// (`p:embeddedFontLst`) when it has one.
    pub fn register(
        doc: &mut DocumentWriter,
        keys: HashSet<FontKey>,
        chars: &HashSet<char>,
        index: &FontIndex,
        carried: &[EmbeddedFont],
        prefix: &str,
        app: App,
    ) -> Self {
        let mut keys: Vec<FontKey> = keys.into_iter().collect();
        keys.sort();
        let embedded = embedded_fonts(&keys, carried);
        let table = FontTable::new();
        let files = Default::default();
        let ctx = FontContext {
            embedded_fonts: &embedded,
            font_table: &table,
            used_chars: chars,
            word_text: false,
            extra_glyphs: None,
            font_index: index,
            font_files: &files,
        };
        let mut faces = Vec::new();
        let mut hdmx = HashMap::new();
        for (i, key) in keys.into_iter().enumerate() {
            let entry = doc.with_parts(|pdf, alloc| {
                register_font(
                    pdf,
                    &key.name,
                    key.bold,
                    key.italic,
                    format!("{prefix}{}", i + 1),
                    &mut || alloc(),
                    &ctx,
                )
            });
            if app == App::Excel {
                hdmx.insert(entry.pdf_name.clone(), face_hdmx(&entry, chars));
            }
            faces.push((key, entry));
        }
        let missing: HashSet<char> = faces
            .iter()
            .flat_map(|(_, e)| e.missing_chars.iter().copied())
            .filter(|c| !c.is_whitespace() && !c.is_control())
            .collect();
        let mut rescue = Vec::new();
        for (name, chars) in office_fonts::rescue_fonts(&missing, index) {
            let pdf_name = format!("{prefix}{}", faces.len() + rescue.len() + 1);
            let ctx = FontContext {
                used_chars: &chars,
                ..ctx
            };
            let entry = doc.with_parts(|pdf, alloc| {
                register_font(pdf, &name, false, false, pdf_name, &mut || alloc(), &ctx)
            });
            if app == App::Excel {
                hdmx.insert(entry.pdf_name.clone(), face_hdmx(&entry, &chars));
            }
            rescue.push((entry, chars));
        }
        Self::from_registered(faces, rescue, hdmx, app)
    }

    /// Fonts already registered, as an Excel workbook registers its cells'
    /// and its shapes' together: each face by key, the rescue faces with
    /// the characters they draw and, for Excel, each face's `hdmx` records
    /// by PDF name.
    pub fn from_registered(
        faces: Vec<(FontKey, FontEntry)>,
        rescue: Vec<(FontEntry, HashSet<char>)>,
        hdmx: HashMap<String, HintedAdvances>,
        app: App,
    ) -> Self {
        let mut fonts = Fonts {
            entries: Vec::with_capacity(faces.len()),
            by_key: HashMap::new(),
            rescue_split: rescue.iter().map(|(e, _)| FaceLine::of(e)).collect(),
            rescue,
            app,
            hdmx,
            unhinted: HashMap::new(),
            files: Default::default(),
        };
        for (key, entry) in faces {
            let line = FaceLine::of(&entry);
            fonts.by_key.insert(key, fonts.entries.len());
            fonts.entries.push((entry, line));
        }
        fonts
    }

    /// `text` cut where `key`'s font lacks a character a rescue face draws.
    fn pieces<'t>(&self, text: &'t str, key: &FontKey) -> Vec<(&'t str, Option<usize>)> {
        match self.get(key) {
            Some((primary, _)) => text_layout::rescue_pieces(text, primary, &self.rescue),
            None => vec![(text, None)],
        }
    }

    /// Runs `f` on the font of resource name `name` and its face; not at
    /// all for a font without a file (embedded in the document, or missing).
    pub(crate) fn with_face(&self, name: &str, f: impl FnOnce(&FontEntry, &ttf_parser::Face)) {
        let mut entries =
            (self.entries.iter().map(|(e, _)| e)).chain(self.rescue.iter().map(|(e, _)| e));
        let Some(entry) = entries.find(|e| e.pdf_name == name) else {
            return;
        };
        let Some(path) = &entry.font_path else {
            return;
        };
        let data = self
            .files
            .borrow_mut()
            .entry(path.clone())
            .or_insert_with(|| std::fs::read(path).ok().map(std::rc::Rc::new))
            .clone();
        if let Some(face) = data
            .as_ref()
            .and_then(|d| ttf_parser::Face::parse(d, entry.face_index).ok())
        {
            f(entry, &face);
        }
    }

    /// The fonts for a page's resources.
    pub fn resources(&self) -> Vec<(String, Ref)> {
        self.entries
            .iter()
            .map(|(e, _)| e)
            .chain(self.rescue.iter().map(|(e, _)| e))
            .map(|e| (e.pdf_name.clone(), e.font_ref))
            .collect()
    }

    /// The size text of `size` points draws at: Excel's, a whole number of
    /// printer pixels.
    fn draw_size(&self, size: f32) -> f32 {
        match self.app {
            App::PowerPoint => size,
            App::Excel => (size * EXCEL_DPI / 72.0).round().max(1.0) * 72.0 / EXCEL_DPI,
        }
    }

    /// A single line at `size` (already [`Fonts::draw_size`]) in a face.
    fn line_box(&self, size: f32, line: FaceLine) -> LineBox {
        match self.app {
            App::PowerPoint => LineBox::office(size, line.split),
            App::Excel => {
                let px = (size * EXCEL_DPI / 72.0 * line.height).round();
                let height = px * 72.0 / EXCEL_DPI;
                LineBox {
                    ascent: height * line.split,
                    descent: height * (1.0 - line.split),
                }
            }
        }
    }

    /// Excel: `font`'s hinted advances at `size` points, the `hdmx` record
    /// for its 600-dpi ppem (empty without one).
    fn device_widths(&self, font: &FontEntry, size: f32) -> Option<&HashMap<char, u8>> {
        if self.app != App::Excel {
            return None;
        }
        let ppem = (size * EXCEL_DPI / 72.0).round();
        let record = self
            .hdmx
            .get(&font.pdf_name)
            .and_then(|records| records.iter().find(|(p, _)| f32::from(*p) == ppem));
        Some(record.map_or(&self.unhinted, |(_, w)| w))
    }

    fn get(&self, key: &FontKey) -> Option<&(FontEntry, FaceLine)> {
        self.by_key
            .get(key)
            .and_then(|&i| self.entries.get(i))
            .or_else(|| self.entries.first())
    }
}

fn span<'a>(text: &'a str, style: &Style, fonts: &'a Fonts) -> Option<Span<'a>> {
    span_in(text, style, fonts, None)
}

/// A span of `text` in `style`, drawn by the rescue face `rescue` when
/// given: the line box stays the run font's, and the face's moves the
/// line's baseline (docs/MEASUREMENTS.md "Fonte para o que falta").
fn span_in<'a>(
    text: &'a str,
    style: &Style,
    fonts: &'a Fonts,
    rescue: Option<usize>,
) -> Option<Span<'a>> {
    let (own, own_line) = fonts.get(&style.key)?;
    let font = match rescue {
        Some(i) => fonts.rescue.get(i).map_or(own, |(e, _)| e),
        None => own,
    };
    let size = fonts.draw_size(style.size);
    // Drawn in the East Asian font: the line is the Latin font's, and the
    // East Asian font moves its baseline unless a rescue face draws instead.
    let (line, east_line) = match style.line_key.as_ref().and_then(|k| fonts.get(k)) {
        Some((_, line)) => (line, rescue.is_none().then_some(*own_line)),
        None => (own_line, None),
    };
    let raised = |b: LineBox| LineBox {
        ascent: b.ascent + style.rise,
        descent: (b.descent - style.rise).max(0.0),
    };
    // The faces the line does not come from: they move its baseline.
    let face_box = rescue
        .and_then(|i| fonts.rescue_split.get(i))
        .into_iter()
        .chain(east_line.as_ref())
        .map(|&l| raised(fonts.line_box(size, l)))
        .reduce(|a, b| LineBox {
            ascent: a.ascent.max(b.ascent),
            descent: a.descent.max(b.descent),
        });
    Some(Span {
        color: style.color,
        line_box: raised(fonts.line_box(size, *line)),
        face_box,
        kern: style.kern,
        letter_spacing: style.letter_spacing,
        rise: style.rise,
        advance_grid: Some(match fonts.app {
            App::PowerPoint => POWERPOINT_ADVANCE_GRID,
            App::Excel => EXCEL_DPI / 72.0,
        }),
        device_widths: fonts.device_widths(font, size),
        inked: style.ink.is_some(),
        ..Span::new(text, font, size)
    })
}

/// Runs of the line's drawn fragments of one span: the span, and their
/// left and right ends, the last with the spaces that trail it.
fn runs(line: &text_layout::Line, spans: &[Span]) -> Vec<(usize, f32, f32, f32)> {
    let mut out: Vec<(usize, f32, f32, f32)> = Vec::new();
    for f in &line.fragments {
        let span = &spans[f.span];
        let shown = f.x + f.width;
        let after = &span.text[f.range.end..];
        let spaces = after.chars().take_while(|c| *c == ' ').count();
        let trailing = spaces as f32 * (span.font.space_width(span.size) + span.letter_spacing);
        match out.last_mut() {
            Some(r) if r.0 == f.span => {
                if !f.range.is_empty() {
                    r.2 = shown;
                }
                r.3 = shown + trailing;
            }
            _ => out.push((f.span, f.x, shown, shown + trailing)),
        }
    }
    out
}

/// The highlights behind one laid-out paragraph: as tall as the font boxes
/// of the line's text.
fn highlights(
    content: &mut Content,
    fonts: &Fonts,
    para: &text_layout::Paragraph,
    spans: &[Span],
    styles: &[&Style],
    x: f32,
    top: f32,
) {
    if styles.iter().all(|s| s.highlight.is_none()) {
        return;
    }
    for line in &para.lines {
        let runs = runs(line, spans);
        let (mut ascent, mut descent) = (0.0f32, 0.0f32);
        for &(i, ..) in &runs {
            if let Some((_, face)) = fonts.get(&styles[i].key) {
                let height = face.height * spans[i].size;
                ascent = ascent.max(height * face.split + spans[i].rise);
                descent = descent.max(height * (1.0 - face.split) - spans[i].rise);
            }
        }
        let baseline = top - line.baseline;
        for (k, &(i, x0, _, end)) in runs.iter().enumerate() {
            let Some(color) = styles[i].highlight else {
                continue;
            };
            let x1 = runs.get(k + 1).map_or(end, |next| next.1);
            let [r, g, b] = color.map(|c| f32::from(c) / 255.0);
            content.set_fill_rgb(r, g, b);
            content.rect(x + x0, baseline - descent, x1 - x0, ascent + descent);
            content.fill_nonzero();
        }
    }
}

/// Underlines and strikeouts of one laid-out paragraph.
fn decorations(
    content: &mut Content,
    para: &text_layout::Paragraph,
    spans: &[Span],
    styles: &[&Style],
    x: f32,
    top: f32,
) {
    for line in &para.lines {
        for (i, x0, x1, _) in runs(line, spans) {
            let style = styles[i];
            if x1 <= x0 || (style.underline.is_none() && style.strike.is_none()) {
                continue;
            }
            let span = &spans[i];
            let (x0, w) = (x + x0, x1 - x0);
            let baseline = top - line.baseline + span.rise;
            let paint = |content: &mut Content, color: [u8; 3]| {
                let [r, g, b] = color.map(|c| f32::from(c) / 255.0);
                content.set_fill_rgb(r, g, b);
            };
            let size = span.size;
            if let Some(kind) = style.underline {
                let (position, thickness, _) = span.font.underline.unwrap_or((0.11, 0.06, 0.2));
                let t = thickness * size;
                paint(content, style.underline_color.unwrap_or(style.color));
                underline_path(content, kind, x0, baseline - position * size, w, t);
                content.fill_nonzero();
            }
            if let Some(kind) = style.strike {
                let (position, thickness) = span.font.strikeout.unwrap_or((0.25, 0.06));
                let t = thickness * size;
                let bottom = baseline + position * size - t;
                paint(content, style.color);
                match kind {
                    Rule::Double => content
                        .rect(x0, bottom - t, w, t)
                        .rect(x0, bottom + t, w, t),
                    _ => content.rect(x0, bottom, w, t),
                };
                content.fill_nonzero();
            }
        }
    }
}

/// The path of an underline from `x0`, `w` long, whose plain line is `t`
/// thick under `top`.
fn underline_path(content: &mut Content, kind: Rule, x0: f32, top: f32, w: f32, t: f32) {
    // Heavy lines start a thickness higher and are half as thick again.
    let (heavy_bottom, heavy) = (top - 0.5 * t, 1.5 * t);
    match kind {
        Rule::Single => {
            content.rect(x0, top - t, w, t);
        }
        Rule::Double => {
            content
                .rect(x0, top - t, w, t / 2.0)
                .rect(x0, top + 0.5 * t, w, t / 2.0);
        }
        Rule::Heavy => {
            content.rect(x0, heavy_bottom, w, heavy);
        }
        Rule::Dashed { dash, heavy: thick } => {
            let (bottom, height) = if thick {
                (heavy_bottom, heavy)
            } else {
                (top - t, t)
            };
            if t <= 0.0 || w / t > 100_000.0 {
                content.rect(x0, bottom, w, height);
                return;
            }
            let mut at = 0.0;
            for (i, len) in dash.iter().cycle().enumerate() {
                if at >= w {
                    break;
                }
                let len = len * t;
                if i % 2 == 0 {
                    content.rect(x0 + at, bottom, len.min(w - at), height);
                }
                at += len;
            }
        }
        Rule::Wavy { half, line, twice } => {
            let (half, line) = (half * t, line * t);
            if half <= 0.0 || w / half > 100_000.0 {
                content.rect(x0, top - t, w, t);
                return;
            }
            let steps = (w / half).ceil() as usize;
            let mut zigzag = |high: f32| {
                let y = |i: usize| {
                    if i.is_multiple_of(2) {
                        high - half
                    } else {
                        high
                    }
                };
                let x = |i: usize| x0 + (i as f32 * half).min(w);
                content.move_to(x(0), y(0));
                (1..=steps).for_each(|i| {
                    content.line_to(x(i), y(i));
                });
                (0..=steps).rev().for_each(|i| {
                    content.line_to(x(i), y(i) - line);
                });
                content.close_path();
            };
            zigzag(top + 0.6 * t);
            if twice {
                zigzag(top - 0.4 * t);
            }
        }
    }
}

fn width_of(text: &str, font: &FontEntry, size: f32) -> f32 {
    text.chars().map(|c| font.pen_width_1000(c)).sum::<f32>() * size / 1000.0
}

/// The placement text is drawn in: the shape's, without its flips; a
/// vertical flip turns the text half a turn instead.
pub fn text_placement(place: &Placement) -> Placement {
    Placement {
        rotation: if place.flip_v {
            (place.rotation + 180.0).rem_euclid(360.0)
        } else {
            place.rotation
        },
        flip_h: false,
        flip_v: false,
        ..*place
    }
}

/// One laid-out paragraph with what draws it.
struct Laid<'a> {
    para: text_layout::Paragraph,
    spans: Vec<Span<'a>>,
    styles: Vec<&'a Style>,
    bullet: Option<(Span<'a>, f32)>,
    /// Its indents: of the first line, of the others and on the right.
    indents: [f32; 3],
}

/// Every paragraph laid out at `width`, and their total height: the first
/// paragraph's space before and the last one's space after are left out
/// (probe-smartart: centred text with `a:spcAft` sits where it would
/// without it).
fn lay_out<'a>(text: &'a Prepared, fonts: &'a Fonts, width: f32) -> (Vec<Laid<'a>>, f32) {
    let mut laid = Vec::with_capacity(text.paragraphs.len());
    let mut total = 0.0;
    for (i, p) in text.paragraphs.iter().enumerate() {
        let mut spans = Vec::new();
        let mut styles = Vec::new();
        for piece in &p.pieces {
            for (text, rescue) in fonts.pieces(&piece.text, &piece.style.key) {
                if let Some(s) = span_in(text, &piece.style, fonts, rescue) {
                    spans.push(s);
                    styles.push(&piece.style);
                }
            }
        }
        if spans.is_empty()
            && let Some(s) = span("", &p.end, fonts)
        {
            spans.push(s);
            styles.push(&p.end);
        }
        let shift = (-(p.margin_left + p.indent)).max(0.0);
        let margin = p.margin_left + shift;
        let bullet_x = p.margin_left + p.indent + shift;
        let bullet = p
            .bullet
            .as_ref()
            .and_then(|piece| Some((span(&piece.text, &piece.style, fonts)?, bullet_x)));
        let first_start = match &bullet {
            Some((s, bx)) => margin.max(bx + width_of(s.text, s.font, s.size)),
            None => bullet_x,
        };
        let style = ParagraphStyle {
            align: p.align,
            count_trailing_spaces: false,
            indent_left: margin,
            indent_right: p.margin_right,
            first_line: first_start - margin,
            space_before: if i == 0 && !text.outer_spacing {
                0.0
            } else {
                p.before
            },
            space_after: if i + 1 == text.paragraphs.len() && !text.outer_spacing {
                0.0
            } else {
                p.after
            },
            line_spacing: p.line_spacing,
            tall_line_baseline: Some(p.tall_line),
            breaks: BreakRules::PowerPoint,
            tabs: Some(Tabs {
                stops: &p.tabs,
                default: p.default_tab,
            }),
        };
        let para = layout(&spans, width, text.wrap, &style);
        total += para.height;
        laid.push(Laid {
            para,
            spans,
            styles,
            bullet,
            indents: [first_start, margin, p.margin_right],
        });
    }
    (laid, total)
}

/// The height of `text`'s paragraphs laid out at `width` (insets left
/// out); an empty paragraph counts its line.
/// Turned text takes the height it is given.
pub fn height(fonts: &Fonts, text: &Prepared, width: f32) -> f32 {
    if fonts.entries.is_empty() || text.direction.turned() {
        return 0.0;
    }
    lay_out(text, fonts, width).1
}

/// Part of a paragraph drawn at one place: whole, or its lines in one
/// column.
struct Block {
    laid: usize,
    para: text_layout::Paragraph,
    x: f32,
    /// The paragraph's top, down from the top of the text.
    top: f32,
    /// Holds the paragraph's first line, where its bullet goes.
    first: bool,
}

/// The laid-out paragraphs one under another; in `columns` (how many, the
/// step between them) lines go on to the next one at `height`, the last
/// overflowing. With the height of the tallest column.
fn blocks(
    laid: &[Laid],
    total: f32,
    columns: (u32, f32),
    height: f32,
    outer: bool,
) -> (Vec<Block>, f32) {
    let (count, step) = columns;
    let mut out: Vec<Block> = Vec::new();
    let mut top = 0.0;
    if count < 2 {
        for (i, l) in laid.iter().enumerate() {
            out.push(Block {
                laid: i,
                para: l.para.clone(),
                x: 0.0,
                top,
                first: true,
            });
            top += l.para.height;
        }
        return (out, total);
    }
    let (mut column, mut empty, mut tallest) = (0, true, 0.0f32);
    for (i, l) in laid.iter().enumerate() {
        let mut open = false;
        for (k, line) in l.para.lines.iter().enumerate() {
            let bottom = top + line.top + line.height;
            if !empty && bottom > height + 0.01 && column + 1 < count {
                column += 1;
                // The space before a paragraph is dropped at the top, unless
                // the outer spaces count.
                top = if outer && k == 0 { 0.0 } else { -line.top };
                open = false;
            }
            if !open {
                out.push(Block {
                    laid: i,
                    para: text_layout::Paragraph::default(),
                    x: column as f32 * step,
                    top,
                    first: k == 0,
                });
                open = true;
            }
            if let Some(b) = out.last_mut() {
                b.para.lines.push(line.clone());
            }
            empty = false;
            tallest = tallest.max(top + line.top + line.height);
        }
        top += l.para.height;
    }
    (out, tallest)
}

/// Draw `text` in a shape placed at `place` with `geometry`.
pub fn draw(
    painter: &mut Painter,
    fonts: &Fonts,
    text: &Prepared,
    place: &Placement,
    geometry: &ShapeGeometry,
) {
    if text.is_empty() || fonts.entries.is_empty() {
        return;
    }
    let mut place = text_placement(place);
    if text.upright {
        // Level, in the box the turned shape covers best.
        if (45.0..135.0).contains(&place.rotation.rem_euclid(180.0)) {
            let (cx, cy) = (place.x + place.w / 2.0, place.y + place.h / 2.0);
            (place.w, place.h) = (place.h, place.w);
            (place.x, place.y) = (cx - place.w / 2.0, cy - place.h / 2.0);
        }
        place.rotation = 0.0;
    }
    place.rotation = (place.rotation + text.rotation).rem_euclid(360.0);
    let (w, h) = (place.w as f32, place.h as f32);
    let (l, b, rw, rh) = drawingml::shape_path::shape_text_rect(geometry, w, h)
        .filter(|r| [r.0, r.1, r.2, r.3].iter().all(|v| v.is_finite()))
        .unwrap_or((0.0, 0.0, w, h));
    let [li, ti, ri, bi] = text.insets;
    let (x0, y0) = (l + li, b + bi);
    let (iw, ih) = (rw - li - ri, rh - ti - bi);
    // Lines run along `width` from the left of the text's own space; its
    // top is at `height`.
    let (width, height, to_box) = match text.direction {
        Direction::Clockwise | Direction::Mongolian => (ih, iw, [0.0, -1.0, 1.0, 0.0, x0, y0 + ih]),
        Direction::Counter => (ih, iw, [0.0, 1.0, -1.0, 0.0, x0 + iw, y0]),
        _ => (iw, ih, [1.0, 0.0, 0.0, 1.0, x0, y0]),
    };
    let width = width.max(0.0);
    let matrix = concat(to_box, place.matrix(painter.page_height));

    if let Direction::Stacked { from_right } = text.direction {
        let mut at = 0.0;
        for p in &text.paragraphs {
            let LineSpacing::Exact(cell) = p.line_spacing else {
                continue;
            };
            let one = Prepared {
                paragraphs: vec![p.clone()],
                ..text.clone()
            };
            let (laid, _) = lay_out(&one, fonts, cell);
            let x = if from_right { width - at - cell } else { at };
            for l in &laid {
                draw_block(painter, fonts, l, &l.para, (x, height), matrix, false);
            }
            at += cell;
        }
        return;
    }

    let (count, gap) = text.columns;
    let column = ((width - gap * (count - 1) as f32) / count as f32).max(0.0);
    let (mut laid, mut total) = lay_out(text, fonts, column);
    let mut left = 0.0;
    if text.anchor_center {
        // As wide as its widest line, in the middle.
        let widest = laid
            .iter()
            .flat_map(|l| {
                l.para.lines.iter().enumerate().map(move |(i, line)| {
                    let [first, others, right] = l.indents;
                    line.width + right + if i == 0 { first } else { others }
                })
            })
            .fold(0.0, f32::max);
        (laid, total) = lay_out(text, fonts, widest);
        left = (width - widest) / 2.0;
    }
    let (mut placed, total) = blocks(
        &laid,
        total,
        (count, column + gap),
        height,
        text.outer_spacing,
    );
    let mut anchor = text.anchor;
    if text.direction == Direction::Mongolian {
        // The lines from left to right: from the bottom of this space up.
        anchor = match anchor {
            Anchor::Center => Anchor::Center,
            Anchor::Bottom => Anchor::Top,
            _ => Anchor::Bottom,
        };
        placed = placed
            .into_iter()
            .flat_map(|b| {
                let Block {
                    laid,
                    para,
                    x,
                    top,
                    first,
                } = b;
                para.lines
                    .into_iter()
                    .enumerate()
                    .map(move |(i, line)| Block {
                        laid,
                        x,
                        top: total - top - 2.0 * line.top - line.height,
                        first: first && i == 0,
                        para: text_layout::Paragraph {
                            height: line.height,
                            lines: vec![line],
                        },
                    })
            })
            .collect();
    }
    let top = match anchor {
        Anchor::Center => height - (height - total) / 2.0,
        Anchor::Bottom => total,
        _ => height,
    };
    if text.clip {
        // Excel draws the lines that end above the bottom inset, whole
        // (`xlsx/probe-shapes`, sheet "Ordem": boxes 30, 32 and 40 pt tall).
        for b in &mut placed {
            let start = top - b.top;
            b.para
                .lines
                .retain(|line| start - line.top - line.height >= -0.01);
        }
    }
    for b in &placed {
        let at = (left + b.x, top - b.top);
        draw_block(painter, fonts, &laid[b.laid], &b.para, at, matrix, b.first);
    }
}

/// Draw the lines `para` of a laid-out paragraph with its top-left corner
/// at `at`, in the text's space (`matrix` maps it to the page).
fn draw_block(
    painter: &mut Painter,
    fonts: &Fonts,
    laid: &Laid,
    para: &text_layout::Paragraph,
    at: (f32, f32),
    matrix: [f32; 6],
    bullet: bool,
) {
    let (left, top) = at;
    let Laid { spans, styles, .. } = laid;
    let content = &mut painter.content;
    content.save_state();
    content.transform(matrix);
    highlights(content, fonts, para, spans, styles, left, top);
    let special = |s: &Style| s.ink.is_some() || s.effects.is_some();
    if styles.iter().any(|s| special(s)) {
        painter.content.restore_state();
        let plain: Vec<Span> = spans
            .iter()
            .zip(styles)
            .map(|(s, style)| Span {
                hidden: s.hidden || special(style),
                ..s.clone()
            })
            .collect();
        for line in &para.lines {
            for run in runs(line, spans) {
                if special(styles[run.0]) {
                    let area = RunArea {
                        line,
                        run,
                        at,
                        matrix,
                    };
                    draw_special(painter, fonts, laid, &area);
                }
            }
        }
        painter.content.save_state();
        painter.content.transform(matrix);
        draw_paragraph(&mut painter.content, para, &plain, left, top);
    } else {
        draw_paragraph(content, para, spans, left, top);
    }
    let content = &mut painter.content;
    decorations(content, para, spans, styles, left, top);
    if bullet && let (Some((s, bx)), Some(line)) = (&laid.bullet, para.lines.first()) {
        let [r, g, b] = s.color.map(|c| f32::from(c) / 255.0);
        content.begin_text();
        content.set_fill_rgb(r, g, b);
        content.set_font(Name(s.font.pdf_name.as_bytes()), s.size);
        content.set_text_matrix([1.0, 0.0, 0.0, 1.0, left + bx, top - line.baseline]);
        content.show(Str(&s.font.encode(s.text)));
        content.end_text();
    }
    content.restore_state();
}

/// One run's stretch of a line ([`runs`]) and where its paragraph is drawn.
struct RunArea<'a> {
    line: &'a text_layout::Line,
    run: (usize, f32, f32, f32),
    at: (f32, f32),
    matrix: [f32; 6],
}

/// Draw a run with an ink or effects of its own. Its gradient spans the
/// run's width and the line's height.
fn draw_special(painter: &mut Painter, fonts: &Fonts, laid: &Laid, area: &RunArea) {
    let (index, x0, x1, _) = area.run;
    let line = area.line;
    let (left, top) = area.at;
    let (w, h) = (x1 - x0, line.height);
    if !(w > 0.0 && h > 0.0 && w.is_finite() && h.is_finite()) {
        return;
    }
    let one = text_layout::Paragraph {
        lines: vec![text_layout::Line {
            fragments: line
                .fragments
                .iter()
                .filter(|f| f.span == index)
                .cloned()
                .collect(),
            ..line.clone()
        }],
        height: line.height,
    };
    let style = laid.styles[index];
    let bottom = top - line.top - line.height;
    // The run's box in the text's space.
    let area_matrix = concat([1.0, 0.0, 0.0, 1.0, left + x0, bottom], area.matrix);
    let [a, b, c, d, e, f] = area_matrix;
    let (cx, cy) = (a * w / 2.0 + c * h / 2.0 + e, b * w / 2.0 + d * h / 2.0 + f);
    let place = Placement {
        x: f64::from(cx - w / 2.0),
        y: painter.page_height - f64::from(cy + h / 2.0),
        w: f64::from(w),
        h: f64::from(h),
        rotation: -f64::from(b.atan2(a)).to_degrees(),
        flip_h: false,
        flip_v: false,
    };
    let draw = |painter: &mut Painter| {
        painter.content.save_state();
        let fills = match &style.ink {
            Some(ink) => painter.set_ink(ink.fill.as_ref(), &place, area_matrix),
            None => true,
        };
        painter.content.transform(area.matrix);
        if let Some(ink) = &style.ink {
            if let Some(line) = &ink.line {
                painter.set_line(line);
            }
            let mode = match (fills, ink.line.is_some()) {
                (true, true) => TextRenderingMode::FillStroke,
                (true, false) => TextRenderingMode::Fill,
                (false, true) => TextRenderingMode::Stroke,
                (false, false) => TextRenderingMode::Invisible,
            };
            painter.content.set_text_rendering_mode(mode);
        }
        draw_paragraph(&mut painter.content, &one, &laid.spans, left, top);
        painter.content.restore_state();
    };
    match &style.effects {
        Some(effects) => painter.with_effects(effects, &place, fonts, &draw, None),
        None => draw(painter),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn automatic_numbers() {
        assert_eq!(number("arabicPeriod", 3), "3.");
        assert_eq!(number("alphaLcParenR", 1), "a)");
        assert_eq!(number("alphaUcPeriod", 28), "BB.");
        assert_eq!(number("romanUcPeriod", 14), "XIV.");
        assert_eq!(number("romanLcParenBoth", 4), "(iv)");
        assert_eq!(number("arabicParenBoth", 1), "(1)");
        assert_eq!(number("arabicPlain", 7), "7");
        assert_eq!(number("ea1JpnChsDbPeriod", 2), "2.");
    }

    #[test]
    fn autofit_sizes_round_to_points() {
        // probe-text-box: 18 pt at 90, 62.5 and 40 %, corpus-features at 70 %.
        assert_eq!(scaled(18.0, 0.9), 16.0);
        assert_eq!(scaled(18.0, 0.625), 11.0);
        assert_eq!(scaled(18.0, 0.4), 7.0);
        assert_eq!(scaled(18.0, 0.7), 13.0);
        assert_eq!(scaled(18.0, 1.0), 18.0);
        assert_eq!(scaled(1.0, 0.01), 1.0);
    }

    #[test]
    fn flips_and_text() {
        let p = Placement {
            x: 0.0,
            y: 0.0,
            w: 10.0,
            h: 10.0,
            rotation: 30.0,
            flip_h: true,
            flip_v: true,
        };
        let t = text_placement(&p);
        assert_eq!((t.rotation, t.flip_h, t.flip_v), (210.0, false, false));
    }
}
