//! DrawingML text as written (`a:txBody`, `a:lstStyle`, `p:txStyles`,
//! `p:defaultTextStyle`): body properties, list styles of nine levels,
//! paragraphs and runs. Every property is optional, so a value can be
//! looked up through the documents that inherit it: `over` lays one set of
//! properties over another, keeping the first that is given.
//!
//! Colours and theme fonts (`+mj-lt`) stay unresolved here, as in
//! [`crate::props`]. Written here.

use std::sync::Arc;

use crate::Theme;
use crate::props::{Color, EffectList, Fill, Line, ShapeStyle};
use crate::xml::{DML_NS, EMU_PER_PT, dml};

fn dml_children<'a, 'i: 'a>(
    node: roxmltree::Node<'a, 'i>,
    name: &'static str,
) -> impl Iterator<Item = roxmltree::Node<'a, 'i>> {
    node.children()
        .filter(move |n| n.has_tag_name((DML_NS, name)))
}

fn num(node: roxmltree::Node, name: &str) -> Option<f32> {
    node.attribute(name)?
        .trim()
        .parse::<f32>()
        .ok()
        .filter(|v| v.is_finite())
}

/// An EMU coordinate in points.
fn emu(node: roxmltree::Node, name: &str) -> Option<f32> {
    num(node, name).map(|v| v / EMU_PER_PT)
}

fn flag(node: roxmltree::Node, name: &str) -> Option<bool> {
    match node.attribute(name)?.trim() {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

fn string(node: roxmltree::Node, name: &str) -> Option<String> {
    node.attribute(name).map(|v| v.trim().to_string())
}

/// Lay `self`'s fields over `base`'s: each field keeps `self`'s value when
/// it has one.
macro_rules! over_fields {
    ($self:ident, $base:ident; $($field:ident),* $(,)? $(; $($other:ident: $value:expr),*)?) => {
        Self {
            $($field: $self.$field.clone().or_else(|| $base.$field.clone()),)*
            $($($other: $value,)*)?
        }
    };
}

// ---------------------------------------------------------------- runs

/// `a:rPr`, `a:defRPr`, `a:endParaRPr`.
#[derive(Clone, Debug, Default)]
pub struct RunProps {
    /// `sz`, in points.
    pub size: Option<f32>,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    /// `u`: `none`, `sng`, `dbl`, `heavy`, `dotted` …
    pub underline: Option<String>,
    /// `strike`: `noStrike`, `sngStrike`, `dblStrike`.
    pub strike: Option<String>,
    /// `cap`: `none`, `small`, `all`.
    pub caps: Option<String>,
    /// `baseline`: the shift as a fraction of the size (0.3 superscript).
    pub baseline: Option<f32>,
    /// `spc`: extra space between characters, in points.
    pub spacing: Option<f32>,
    /// `kern`: the smallest size that is kerned, in points (0 kerns all).
    pub kern: Option<f32>,
    /// The text's fill (`a:solidFill`, `a:gradFill`, `a:noFill` …).
    pub fill: Option<Fill>,
    /// `a:ln`: the glyphs' outline.
    pub line: Option<Line>,
    pub highlight: Option<Color>,
    /// `a:uFill`: the underline's own fill.
    pub underline_fill: Option<Fill>,
    pub effects: Option<EffectList>,
    /// `a:latin`, `a:ea`, `a:cs`, `a:sym` typefaces, theme references
    /// (`+mn-lt`) included.
    pub latin: Option<String>,
    pub east_asian: Option<String>,
    pub complex: Option<String>,
    pub symbol: Option<String>,
    pub lang: Option<String>,
    /// Whether the run is a hyperlink (`a:hlinkClick` with a target).
    pub hyperlink: Option<bool>,
    /// A hyperlink that keeps the run's colour (`ahyp:hlinkClr val="tx"`).
    pub hyperlink_own_color: Option<bool>,
}

impl RunProps {
    pub fn parse(node: roxmltree::Node) -> Self {
        let typeface = |name| {
            dml(node, name)
                .and_then(|n| n.attribute("typeface"))
                .map(str::to_string)
        };
        Self {
            size: num(node, "sz").map(|v| v / 100.0).filter(|v| *v > 0.0),
            bold: flag(node, "b"),
            italic: flag(node, "i"),
            underline: string(node, "u"),
            strike: string(node, "strike"),
            caps: string(node, "cap"),
            baseline: num(node, "baseline").map(|v| v / 100_000.0),
            spacing: num(node, "spc").map(|v| v / 100.0),
            kern: num(node, "kern").map(|v| v / 100.0),
            fill: Fill::parse_in(node, &mut |_| None),
            line: dml(node, "ln").map(|ln| Line::parse(ln, &mut |_| None)),
            highlight: dml(node, "highlight").and_then(Color::parse_in),
            underline_fill: dml(node, "uFill").and_then(|u| Fill::parse_in(u, &mut |_| None)),
            effects: EffectList::parse_in(node),
            latin: typeface("latin"),
            east_asian: typeface("ea"),
            complex: typeface("cs"),
            symbol: typeface("sym"),
            lang: string(node, "lang"),
            hyperlink: dml(node, "hlinkClick").map(|h| {
                h.attributes()
                    .any(|a| a.name() == "id" && !a.value().is_empty())
            }),
            hyperlink_own_color: dml(node, "hlinkClick").map(|h| {
                h.descendants()
                    .any(|n| n.tag_name().name() == "hlinkClr" && n.attribute("val") == Some("tx"))
            }),
        }
    }

    pub fn over(&self, base: &Self) -> Self {
        over_fields!(self, base; size, bold, italic, underline, strike, caps,
            baseline, spacing, kern, fill, line, highlight, underline_fill,
            effects, latin, east_asian, complex, symbol, lang, hyperlink,
            hyperlink_own_color)
    }
}

// ---------------------------------------------------------------- paragraphs

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Align {
    Left,
    Center,
    Right,
    Justify,
    JustifyLow,
    Distributed,
    ThaiDistributed,
}

impl Align {
    fn parse(v: &str) -> Option<Self> {
        Some(match v.trim() {
            "l" => Self::Left,
            "ctr" => Self::Center,
            "r" => Self::Right,
            "just" => Self::Justify,
            "justLow" => Self::JustifyLow,
            "dist" => Self::Distributed,
            "thaiDist" => Self::ThaiDistributed,
            _ => return None,
        })
    }
}

/// `a:lnSpc`, `a:spcBef`, `a:spcAft`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Spacing {
    /// `a:spcPct`: a fraction of the line (1.0 single).
    Percent(f32),
    /// `a:spcPts`: points.
    Points(f32),
}

impl Spacing {
    fn parse(node: roxmltree::Node) -> Option<Self> {
        if let Some(p) = dml(node, "spcPct") {
            return Some(Self::Percent(num(p, "val")? / 100_000.0));
        }
        let p = dml(node, "spcPts")?;
        Some(Self::Points(num(p, "val")? / 100.0))
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum Bullet {
    /// `a:buNone`.
    None,
    /// `a:buChar`.
    Char(String),
    /// `a:buAutoNum`: the numbering scheme (`arabicPeriod` …) and its start.
    AutoNumber { scheme: String, start_at: u32 },
    /// `a:buBlip`.
    Picture,
}

/// `a:buFontTx` / `a:buFont`.
#[derive(Clone, Debug, PartialEq)]
pub enum BulletFont {
    FollowText,
    Font(String),
}

/// `a:buClrTx` / `a:buClr`.
#[derive(Clone, Debug, PartialEq)]
pub enum BulletColor {
    FollowText,
    Color(Color),
}

/// `a:buSzTx` / `a:buSzPct` / `a:buSzPts`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum BulletSize {
    FollowText,
    /// A fraction of the text size.
    Percent(f32),
    Points(f32),
}

/// `a:tab`.
#[derive(Clone, Debug, PartialEq)]
pub struct TabStop {
    /// In points from the box's left inset.
    pub position: f32,
    /// `algn`: `l`, `ctr`, `r`, `dec`.
    pub align: String,
}

/// `a:pPr` and the `a:lvlNpPr`/`a:defPPr` of a list style.
#[derive(Clone, Debug, Default)]
pub struct ParaProps {
    /// `marL`, in points.
    pub margin_left: Option<f32>,
    pub margin_right: Option<f32>,
    /// `indent` of the first line, in points (negative hangs).
    pub indent: Option<f32>,
    pub align: Option<Align>,
    /// `defTabSz`, in points.
    pub default_tab: Option<f32>,
    pub rtl: Option<bool>,
    /// `fontAlgn`: `auto`, `t`, `ctr`, `base`, `b`.
    pub font_align: Option<String>,
    pub line_spacing: Option<Spacing>,
    pub space_before: Option<Spacing>,
    pub space_after: Option<Spacing>,
    pub bullet: Option<Bullet>,
    pub bullet_font: Option<BulletFont>,
    pub bullet_color: Option<BulletColor>,
    pub bullet_size: Option<BulletSize>,
    pub tabs: Option<Vec<TabStop>>,
    /// `eaLnBrk`, `latinLnBrk`, `hangingPunct`.
    pub east_asian_break: Option<bool>,
    pub latin_break: Option<bool>,
    pub hanging_punctuation: Option<bool>,
    /// `a:defRPr`: what runs of the paragraph take by default.
    pub run: RunProps,
}

impl ParaProps {
    pub fn parse(node: roxmltree::Node) -> Self {
        let mut p = Self {
            margin_left: emu(node, "marL"),
            margin_right: emu(node, "marR"),
            indent: emu(node, "indent"),
            align: node.attribute("algn").and_then(Align::parse),
            default_tab: emu(node, "defTabSz"),
            rtl: flag(node, "rtl"),
            font_align: string(node, "fontAlgn"),
            east_asian_break: flag(node, "eaLnBrk"),
            latin_break: flag(node, "latinLnBrk"),
            hanging_punctuation: flag(node, "hangingPunct"),
            ..Self::default()
        };
        for c in node
            .children()
            .filter(|n| n.tag_name().namespace() == Some(DML_NS))
        {
            match c.tag_name().name() {
                "lnSpc" => p.line_spacing = Spacing::parse(c),
                "spcBef" => p.space_before = Spacing::parse(c),
                "spcAft" => p.space_after = Spacing::parse(c),
                "buClrTx" => p.bullet_color = Some(BulletColor::FollowText),
                "buClr" => p.bullet_color = Color::parse_in(c).map(BulletColor::Color),
                "buSzTx" => p.bullet_size = Some(BulletSize::FollowText),
                "buSzPct" => {
                    p.bullet_size = num(c, "val").map(|v| BulletSize::Percent(v / 100_000.0));
                }
                "buSzPts" => p.bullet_size = num(c, "val").map(|v| BulletSize::Points(v / 100.0)),
                "buFontTx" => p.bullet_font = Some(BulletFont::FollowText),
                "buFont" => {
                    p.bullet_font = c
                        .attribute("typeface")
                        .map(|t| BulletFont::Font(t.to_string()));
                }
                "buNone" => p.bullet = Some(Bullet::None),
                "buChar" => {
                    p.bullet = c.attribute("char").map(|ch| Bullet::Char(ch.to_string()));
                }
                "buAutoNum" => {
                    p.bullet = Some(Bullet::AutoNumber {
                        scheme: c.attribute("type").unwrap_or("arabicPeriod").to_string(),
                        start_at: c
                            .attribute("startAt")
                            .and_then(|v| v.trim().parse().ok())
                            // ST_TextBulletStartAtNum.
                            .filter(|v| (1..=32767).contains(v))
                            .unwrap_or(1),
                    });
                }
                "buBlip" => p.bullet = Some(Bullet::Picture),
                "tabLst" => {
                    p.tabs = Some(
                        dml_children(c, "tab")
                            .filter_map(|t| {
                                Some(TabStop {
                                    position: emu(t, "pos")?,
                                    align: t.attribute("algn").unwrap_or("l").to_string(),
                                })
                            })
                            .collect(),
                    );
                }
                "defRPr" => p.run = RunProps::parse(c),
                _ => {}
            }
        }
        p
    }

    pub fn over(&self, base: &Self) -> Self {
        over_fields!(self, base; margin_left, margin_right, indent,
            align, default_tab, rtl, font_align, line_spacing, space_before,
            space_after, bullet, bullet_font, bullet_color, bullet_size, tabs,
            east_asian_break, latin_break, hanging_punctuation;
            run: self.run.over(&base.run))
    }
}

/// The nine levels of a list style (`a:lstStyle`, `p:titleStyle`,
/// `p:defaultTextStyle` …) and its `a:defPPr`.
#[derive(Clone, Debug, Default)]
pub struct ListStyle {
    pub default: Option<ParaProps>,
    pub levels: [Option<ParaProps>; 9],
}

impl ListStyle {
    pub fn parse(node: roxmltree::Node) -> Self {
        let mut list = Self {
            default: dml(node, "defPPr").map(ParaProps::parse),
            ..Self::default()
        };
        for (i, level) in list.levels.iter_mut().enumerate() {
            const NAMES: [&str; 9] = [
                "lvl1pPr", "lvl2pPr", "lvl3pPr", "lvl4pPr", "lvl5pPr", "lvl6pPr", "lvl7pPr",
                "lvl8pPr", "lvl9pPr",
            ];
            *level = dml(node, NAMES[i]).map(ParaProps::parse);
        }
        list
    }

    /// The properties of a level (0 to 8), over the style's `a:defPPr`.
    pub fn level(&self, level: usize) -> ParaProps {
        let own = self.levels.get(level).cloned().flatten();
        match (own, &self.default) {
            (Some(own), Some(default)) => own.over(default),
            (Some(own), None) => own,
            (None, Some(default)) => default.clone(),
            (None, None) => ParaProps::default(),
        }
    }

    pub fn is_empty(&self) -> bool {
        self.default.is_none() && self.levels.iter().all(Option::is_none)
    }
}

// ---------------------------------------------------------------- body

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Anchor {
    Top,
    Center,
    Bottom,
    Justified,
    Distributed,
}

/// `a:noAutofit` / `a:normAutofit` / `a:spAutoFit`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Autofit {
    None,
    /// Shrink text on overflow: the scales PowerPoint saved.
    Normal {
        font_scale: f32,
        line_reduction: f32,
    },
    /// Resize the shape to fit the text.
    Shape,
}

/// `a:bodyPr`.
#[derive(Clone, Debug, Default)]
pub struct BodyProps {
    /// `lIns`, `tIns`, `rIns`, `bIns`, in points.
    pub insets: [Option<f32>; 4],
    pub anchor: Option<Anchor>,
    pub anchor_center: Option<bool>,
    /// `wrap`: true for `square`, false for `none`.
    pub wrap: Option<bool>,
    pub autofit: Option<Autofit>,
    /// `vert`: `horz`, `vert`, `vert270`, `eaVert`, `wordArtVert` …
    pub vertical: Option<String>,
    /// `rot`, in degrees.
    pub rotation: Option<f32>,
    pub upright: Option<bool>,
    pub columns: Option<u32>,
    /// `spcCol`, in points.
    pub column_spacing: Option<f32>,
    pub rtl_columns: Option<bool>,
    /// `spcFirstLastPara`: the space before the first paragraph and after
    /// the last count.
    pub outer_spacing: Option<bool>,
    /// `vertOverflow`: `overflow`, `ellipsis` or `clip`.
    pub vert_overflow: Option<String>,
}

impl BodyProps {
    pub fn parse(node: roxmltree::Node) -> Self {
        let autofit = node
            .children()
            .filter(|n| n.tag_name().namespace() == Some(DML_NS))
            .find_map(|c| match c.tag_name().name() {
                "noAutofit" => Some(Autofit::None),
                "spAutoFit" => Some(Autofit::Shape),
                "normAutofit" => Some(Autofit::Normal {
                    font_scale: num(c, "fontScale")
                        .map_or(1.0, |v| (v / 100_000.0).clamp(0.01, 1.0)),
                    line_reduction: num(c, "lnSpcReduction")
                        .map_or(0.0, |v| (v / 100_000.0).clamp(0.0, 1.0)),
                }),
                _ => None,
            });
        Self {
            insets: ["lIns", "tIns", "rIns", "bIns"].map(|n| emu(node, n)),
            anchor: node.attribute("anchor").and_then(|v| {
                Some(match v.trim() {
                    "t" => Anchor::Top,
                    "ctr" => Anchor::Center,
                    "b" => Anchor::Bottom,
                    "just" => Anchor::Justified,
                    "dist" => Anchor::Distributed,
                    _ => return None,
                })
            }),
            anchor_center: flag(node, "anchorCtr"),
            wrap: node.attribute("wrap").and_then(|v| match v.trim() {
                "square" => Some(true),
                "none" => Some(false),
                _ => None,
            }),
            autofit,
            vertical: string(node, "vert"),
            rotation: num(node, "rot").map(|v| v / 60_000.0),
            upright: flag(node, "upright"),
            columns: node
                .attribute("numCol")
                .and_then(|v| v.trim().parse().ok())
                .filter(|v| (1..=16).contains(v)),
            column_spacing: emu(node, "spcCol"),
            rtl_columns: flag(node, "rtlCol"),
            outer_spacing: flag(node, "spcFirstLastPara"),
            vert_overflow: string(node, "vertOverflow"),
        }
    }

    pub fn over(&self, base: &Self) -> Self {
        over_fields!(self, base; anchor, anchor_center, wrap,
            autofit, vertical, rotation, upright, columns, column_spacing,
            rtl_columns, outer_spacing, vert_overflow;
            insets: std::array::from_fn(|i| self.insets[i].or(base.insets[i])))
    }
}

// ---------------------------------------------------------------- content

#[derive(Clone, Debug, PartialEq)]
pub enum RunKind {
    /// `a:r`.
    Text(String),
    /// `a:br`: a line break inside the paragraph.
    Break,
    /// `a:fld`: a field (`slidenum`, `datetime1` …) and its saved text.
    Field { kind: Option<String>, text: String },
}

#[derive(Clone, Debug)]
pub struct Run {
    pub kind: RunKind,
    pub props: RunProps,
}

/// `a:p`.
#[derive(Clone, Debug, Default)]
pub struct Paragraph {
    /// `lvl`, 0 to 8.
    pub level: usize,
    pub props: ParaProps,
    pub runs: Vec<Run>,
    /// `a:endParaRPr`: the properties of the paragraph mark (an empty
    /// paragraph's height).
    pub end: RunProps,
}

/// `a:txBody` / `p:txBody`.
#[derive(Clone, Debug, Default)]
pub struct TextBody {
    pub body: BodyProps,
    pub list: ListStyle,
    pub paragraphs: Vec<Paragraph>,
}

fn text_of(node: roxmltree::Node) -> String {
    dml(node, "t")
        .map(|t| t.text().unwrap_or("").to_string())
        .unwrap_or_default()
}

impl Paragraph {
    pub fn parse(node: roxmltree::Node) -> Self {
        let props = dml(node, "pPr").map(ParaProps::parse).unwrap_or_default();
        let level = dml(node, "pPr")
            .and_then(|p| p.attribute("lvl"))
            .and_then(|v| v.trim().parse::<usize>().ok())
            .unwrap_or(0)
            .min(8);
        let mut runs = Vec::new();
        for c in node
            .children()
            .filter(|n| n.tag_name().namespace() == Some(DML_NS))
        {
            let props = || dml(c, "rPr").map(RunProps::parse).unwrap_or_default();
            let kind = match c.tag_name().name() {
                "r" => RunKind::Text(text_of(c)),
                "br" => RunKind::Break,
                "fld" => RunKind::Field {
                    kind: string(c, "type"),
                    text: text_of(c),
                },
                _ => continue,
            };
            runs.push(Run {
                kind,
                props: props(),
            });
        }
        Self {
            level,
            props,
            runs,
            end: dml(node, "endParaRPr")
                .map(RunProps::parse)
                .unwrap_or_default(),
        }
    }

    /// The paragraph's text, a break as `\n`.
    pub fn text(&self) -> String {
        self.runs
            .iter()
            .map(|r| match &r.kind {
                RunKind::Text(t) | RunKind::Field { text: t, .. } => t.as_str(),
                RunKind::Break => "\n",
            })
            .collect()
    }
}

impl TextBody {
    pub fn parse(node: roxmltree::Node) -> Self {
        Self {
            body: dml(node, "bodyPr")
                .map(BodyProps::parse)
                .unwrap_or_default(),
            list: dml(node, "lstStyle")
                .map(ListStyle::parse)
                .unwrap_or_default(),
            paragraphs: dml_children(node, "p").map(Paragraph::parse).collect(),
        }
    }
}

// Resolved text: a body with what it inherits folded in (the chain is
// the host's: slide placeholders, a sheet shape's style).

/// A paragraph with every property it inherits.
#[derive(Clone, Debug)]
pub struct ResolvedParagraph {
    pub level: usize,
    /// The paragraph's properties; `run` is what its runs start from.
    pub props: ParaProps,
    /// The runs, each with its full properties.
    pub runs: Vec<Run>,
    /// The paragraph mark's properties.
    pub end: RunProps,
}

/// A text body with every property it inherits.
#[derive(Clone, Debug)]
pub struct ResolvedText {
    pub body: BodyProps,
    pub paragraphs: Vec<ResolvedParagraph>,
}

/// The list styles a shape's text inherits, nearest first.
#[derive(Clone, Debug)]
pub struct TextChain<'a> {
    pub lists: Vec<&'a ListStyle>,
    pub bodies: Vec<&'a BodyProps>,
}

impl TextChain<'_> {
    /// The properties of a level, through the chain.
    pub fn level(&self, level: usize) -> ParaProps {
        self.lists
            .iter()
            .rev()
            .fold(ParaProps::default(), |base, list| {
                list.level(level).over(&base)
            })
    }

    pub fn body(&self) -> BodyProps {
        self.bodies
            .iter()
            .rev()
            .fold(BodyProps::default(), |base, b| b.over(&base))
    }

    /// `text` with every paragraph and run resolved; theme fonts named.
    pub fn resolve(&self, text: &TextBody, theme: &Theme) -> ResolvedText {
        let mut levels: [Option<ParaProps>; 9] = Default::default();
        let paragraphs = text
            .paragraphs
            .iter()
            .map(|p| {
                let level = p.level.min(8);
                let inherited = levels[level].get_or_insert_with(|| self.level(level));
                let props = p.props.over(inherited);
                let runs = p
                    .runs
                    .iter()
                    .map(|r| Run {
                        kind: r.kind.clone(),
                        props: theme_fonts(r.props.over(&props.run), theme),
                    })
                    .collect();
                let end = theme_fonts(p.end.over(&props.run), theme);
                ResolvedParagraph {
                    level,
                    props: ParaProps {
                        run: theme_fonts(props.run.clone(), theme),
                        ..props
                    },
                    runs,
                    end,
                }
            })
            .collect();
        ResolvedText {
            body: self.body(),
            paragraphs,
        }
    }
}

/// `+mj-lt`, `+mn-ea` … as the theme's typefaces (None when the theme has
/// none for that slot); an empty `ea` slot names the theme's font for the
/// run's language.
fn theme_fonts(mut run: RunProps, theme: &Theme) -> RunProps {
    if let Some(f) = run.east_asian.as_deref()
        && f.starts_with('+')
    {
        run.east_asian = theme
            .east_asian_typeface(f, run.lang.as_deref())
            .map(str::to_string);
    }
    for face in [&mut run.latin, &mut run.complex, &mut run.symbol] {
        if let Some(f) = face.as_deref()
            && f.starts_with('+')
        {
            *face = theme.typeface(f).map(str::to_string);
        }
    }
    run
}

/// A shape's `p:style/a:fontRef` (`major`, `minor` or `none`, and a colour)
/// as a list style whose default paragraph gives them.
pub fn font_ref_list(style: Option<&ShapeStyle>) -> ListStyle {
    let Some((index, color)) = style.and_then(|s| s.font.as_ref()) else {
        return ListStyle::default();
    };
    let fonts: Option<[&str; 3]> = match index.as_str() {
        "major" => Some(["+mj-lt", "+mj-ea", "+mj-cs"]),
        "minor" => Some(["+mn-lt", "+mn-ea", "+mn-cs"]),
        _ => None,
    };
    let face = |i: usize| fonts.map(|f| f[i].to_string());
    ListStyle {
        default: Some(ParaProps {
            run: RunProps {
                latin: face(0),
                east_asian: face(1),
                complex: face(2),
                fill: color.clone().map(Fill::Solid),
                ..RunProps::default()
            },
            ..ParaProps::default()
        }),
        levels: Default::default(),
    }
}

/// `p:embeddedFont` (PPTX): a family the file carries, as the `.fntdata` part
/// (Embedded OpenType, undone by `office_fonts::eot`) of each style it has.
#[derive(Clone, Debug)]
pub struct EmbeddedFont {
    /// `p:font @typeface`, the name the text asks for.
    pub typeface: String,
    /// Regular, bold, italic and bold italic, as written.
    pub faces: [Option<Arc<Vec<u8>>>; 4],
}

impl EmbeddedFont {
    /// The style's slot in [`EmbeddedFont::faces`].
    pub fn slot(bold: bool, italic: bool) -> usize {
        usize::from(bold) + 2 * usize::from(italic)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::props::BaseColor;

    const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="urn:p" xmlns:r="urn:r""#;

    fn body(inner: &str) -> TextBody {
        let xml = format!("<p:txBody {NS}>{inner}</p:txBody>");
        let doc = roxmltree::Document::parse(&xml).unwrap();
        TextBody::parse(doc.root_element())
    }

    #[test]
    fn body_list_and_runs() {
        let t = body(
            r#"<a:bodyPr lIns="91440" anchor="ctr" wrap="none" numCol="99"><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr>
            <a:lstStyle><a:defPPr><a:defRPr lang="pt-BR"/></a:defPPr><a:lvl2pPr marL="457200" indent="-228600" algn="ctr"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="1000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="2400" b="1"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl2pPr></a:lstStyle>
            <a:p><a:pPr lvl="1"/><a:r><a:rPr lang="pt-BR" sz="3000" i="1"/><a:t>Olá</a:t></a:r><a:br/><a:fld type="slidenum"><a:t>3</a:t></a:fld><a:endParaRPr sz="1000"/></a:p>
            <a:p><a:pPr lvl="42"><a:buAutoNum type="romanUcPeriod" startAt="0"/><a:tabLst><a:tab pos="127000" algn="r"/></a:tabLst></a:pPr></a:p>"#,
        );
        assert_eq!(t.body.insets[0], Some(7.2));
        assert_eq!(t.body.insets[1], None);
        assert_eq!(t.body.anchor, Some(Anchor::Center));
        assert_eq!(t.body.wrap, Some(false));
        assert_eq!(t.body.columns, None);
        assert_eq!(
            t.body.autofit,
            Some(Autofit::Normal {
                font_scale: 0.625,
                line_reduction: 0.2
            })
        );
        let l2 = t.list.level(1);
        assert_eq!(l2.margin_left, Some(36.0));
        assert_eq!(l2.indent, Some(-18.0));
        assert_eq!(l2.align, Some(Align::Center));
        assert_eq!(l2.line_spacing, Some(Spacing::Percent(0.9)));
        assert_eq!(l2.space_before, Some(Spacing::Points(10.0)));
        assert_eq!(l2.bullet, Some(Bullet::Char("•".into())));
        assert_eq!(l2.bullet_font, Some(BulletFont::Font("Arial".into())));
        assert_eq!(l2.run.size, Some(24.0));
        assert_eq!(l2.run.bold, Some(true));
        assert_eq!(l2.run.latin.as_deref(), Some("+mn-lt"));
        // defPPr shows through the levels.
        assert_eq!(l2.run.lang.as_deref(), Some("pt-BR"));
        assert_eq!(t.list.level(0).run.lang.as_deref(), Some("pt-BR"));
        assert!(
            matches!(&l2.run.fill, Some(Fill::Solid(c)) if c.base == BaseColor::Scheme("tx1".into()))
        );

        let p = &t.paragraphs[0];
        assert_eq!(p.level, 1);
        assert_eq!(p.text(), "Olá\n3");
        assert_eq!(p.runs[0].props.size, Some(30.0));
        assert_eq!(p.runs[0].props.italic, Some(true));
        assert_eq!(
            p.runs[2].kind,
            RunKind::Field {
                kind: Some("slidenum".into()),
                text: "3".into()
            }
        );
        assert_eq!(p.end.size, Some(10.0));
        let q = &t.paragraphs[1];
        assert_eq!(q.level, 8);
        assert_eq!(
            q.props.bullet,
            Some(Bullet::AutoNumber {
                scheme: "romanUcPeriod".into(),
                start_at: 1
            })
        );
        assert_eq!(
            q.props.tabs,
            Some(vec![TabStop {
                position: 10.0,
                align: "r".into()
            }])
        );
    }

    #[test]
    fn over_keeps_the_nearest_value() {
        let t = body(
            r#"<a:bodyPr tIns="12700"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr><a:lvl2pPr><a:defRPr b="0"/></a:lvl2pPr></a:lstStyle>"#,
        );
        let base = body(
            r#"<a:bodyPr lIns="0" tIns="0" anchor="b"/><a:lstStyle><a:lvl1pPr algn="l" marL="12700"><a:defRPr sz="4400" b="1" i="1"/></a:lvl1pPr></a:lstStyle>"#,
        );
        let p = t.list.level(0).over(&base.list.level(0));
        assert_eq!(p.align, Some(Align::Right));
        assert_eq!(p.margin_left, Some(1.0));
        assert_eq!(p.run.size, Some(12.0));
        assert_eq!(p.run.bold, Some(true));
        let q = t.list.level(1).over(&base.list.level(0));
        assert_eq!(q.run.bold, Some(false));
        assert_eq!(q.run.italic, Some(true));
        let b = t.body.over(&base.body);
        assert_eq!(b.insets, [Some(0.0), Some(1.0), None, None]);
        assert_eq!(b.anchor, Some(Anchor::Bottom));
    }

    #[test]
    fn bad_values_are_left_out() {
        let t = body(
            r#"<a:bodyPr lIns="x" rot="NaN"/><a:p><a:pPr lvl="-1" marL="inf"><a:buChar/><a:buSzPct/></a:pPr><a:r><a:rPr sz="-5"/></a:r></a:p>"#,
        );
        assert_eq!(t.body.insets[0], None);
        assert_eq!(t.body.rotation, None);
        let p = &t.paragraphs[0];
        assert_eq!(p.level, 0);
        assert_eq!(p.props.margin_left, None);
        assert_eq!(p.props.bullet, None);
        assert_eq!(p.props.bullet_size, None);
        assert_eq!(p.runs[0].props.size, None);
        assert_eq!(p.text(), "");
    }
}
