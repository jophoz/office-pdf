//! Shape properties as DrawingML writes them: the transform (`a:xfrm`),
//! fills, outlines (`a:ln`), the style references of `p:style` and the
//! theme's style matrix (`a:fmtScheme`) those references pick from.
//!
//! Colours stay unresolved ([`Color`]): a scheme slot (`accent1`, `tx1`,
//! `phClr`) only means something once the caller knows the colour map and,
//! for `phClr`, the colour of the style reference. [`Color::resolve`] takes
//! that knowledge as a function from slot name to RGB.
//!
//! Written here, over the colour transforms of [`crate::color`].

use crate::Picture;
use crate::color::{
    ColorTransforms, apply_color_transforms, parse_color_transforms, preset_color_rgb,
};
use crate::xml::{DML_NS, EMU_PER_PT, dml, parse_hex_color};

/// A picture for an `a:blipFill`: the caller reads the part its `a:blip`
/// embeds and applies the fill's adjustments ([`Picture::with_blip_props`]).
pub type PictureSource<'s> = dyn FnMut(roxmltree::Node) -> Option<Picture> + 's;

fn dml_children<'a, 'i: 'a>(
    node: roxmltree::Node<'a, 'i>,
    name: &'static str,
) -> impl Iterator<Item = roxmltree::Node<'a, 'i>> {
    node.children()
        .filter(move |n| n.has_tag_name((DML_NS, name)))
}

fn dml_elements<'a, 'i: 'a>(
    node: roxmltree::Node<'a, 'i>,
) -> impl Iterator<Item = roxmltree::Node<'a, 'i>> {
    node.children()
        .filter(|n| n.tag_name().namespace() == Some(DML_NS))
}

fn num(node: roxmltree::Node, name: &str) -> Option<f64> {
    node.attribute(name)?
        .trim()
        .parse::<f64>()
        .ok()
        .filter(|v| v.is_finite())
}

/// An `ST_Percentage`-style attribute (1/1000 of a percent) as a fraction.
fn frac(node: roxmltree::Node, name: &str) -> Option<f32> {
    num(node, name).map(|v| (v / 100_000.0) as f32)
}

/// An `xsd:boolean` attribute.
fn flag(node: roxmltree::Node, name: &str) -> Option<bool> {
    match node.attribute(name)?.trim() {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

// ---------------------------------------------------------------- colours

#[derive(Clone, Debug, PartialEq)]
pub enum BaseColor {
    Rgb([u8; 3]),
    /// A colour-scheme slot or alias (`accent1`, `tx1`, `bg2`, `phClr`).
    Scheme(String),
}

/// A DrawingML colour element with its transforms and opacity.
#[derive(Clone, Debug, PartialEq)]
pub struct Color {
    pub base: BaseColor,
    pub transforms: ColorTransforms,
    /// `a:alpha`, then `a:alphaMod` and `a:alphaOff`, from 0 to 1.
    pub alpha: f32,
}

/// A resolved colour.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Rgba {
    pub rgb: [u8; 3],
    pub alpha: f32,
}

impl Color {
    pub fn rgb(rgb: [u8; 3]) -> Self {
        Self {
            base: BaseColor::Rgb(rgb),
            transforms: ColorTransforms::default(),
            alpha: 1.0,
        }
    }

    /// The first colour element under `parent` (`a:solidFill`, `a:gs`,
    /// `a:fillRef` …).
    pub fn parse_in(parent: roxmltree::Node) -> Option<Self> {
        dml_elements(parent).find_map(Self::parse)
    }

    /// A colour element: `srgbClr`, `schemeClr`, `prstClr`, `sysClr`,
    /// `scrgbClr` or `hslClr`; None for anything else or a bad value.
    pub fn parse(node: roxmltree::Node) -> Option<Self> {
        let base = match node.tag_name().name() {
            "srgbClr" => BaseColor::Rgb(parse_hex_color(node.attribute("val")?)?),
            "schemeClr" => BaseColor::Scheme(node.attribute("val")?.trim().to_string()),
            "prstClr" => BaseColor::Rgb(preset_color_rgb(node.attribute("val")?)?),
            "sysClr" => BaseColor::Rgb(
                node.attribute("lastClr")
                    .and_then(parse_hex_color)
                    .or_else(|| system_color(node.attribute("val")?))?,
            ),
            "scrgbClr" => {
                let channel = |name| Some(linear_to_srgb(frac(node, name)?));
                BaseColor::Rgb([channel("r")?, channel("g")?, channel("b")?])
            }
            "hslClr" => {
                let hue = num(node, "hue")? / 60_000.0 / 360.0;
                let sat = f64::from(frac(node, "sat")?);
                let lum = f64::from(frac(node, "lum")?);
                BaseColor::Rgb(hsl_to_rgb(hue.rem_euclid(1.0), sat, lum))
            }
            _ => return None,
        };
        let mut alpha = 1.0f32;
        for t in dml_elements(node) {
            match t.tag_name().name() {
                "alpha" => alpha = frac(t, "val").unwrap_or(1.0),
                "alphaMod" => alpha *= frac(t, "val").unwrap_or(1.0),
                "alphaOff" => alpha += frac(t, "val").unwrap_or(0.0),
                _ => {}
            }
        }
        Some(Self {
            base,
            transforms: parse_color_transforms(node),
            alpha: alpha.clamp(0.0, 1.0),
        })
    }

    /// The colour, with `scheme` giving the RGB of a slot name; None when
    /// the slot is unknown.
    pub fn resolve(&self, scheme: &dyn Fn(&str) -> Option<[u8; 3]>) -> Option<Rgba> {
        let base = match &self.base {
            BaseColor::Rgb(rgb) => *rgb,
            BaseColor::Scheme(name) => scheme(name)?,
        };
        Some(Rgba {
            rgb: apply_color_transforms(base, &self.transforms),
            alpha: self.alpha,
        })
    }
}

fn system_color(name: &str) -> Option<[u8; 3]> {
    Some(match name {
        "windowText" | "btnText" | "menuText" | "captionText" | "infoText" => [0, 0, 0],
        "window" | "btnHighlight" | "menu" | "highlightText" => [255, 255, 255],
        "btnFace" | "menuBar" | "3dLight" => [0xF0, 0xF0, 0xF0],
        "grayText" | "btnShadow" => [0x6D, 0x6D, 0x6D],
        "highlight" | "hotLight" => [0x00, 0x78, 0xD7],
        _ => return None,
    })
}

fn linear_to_srgb(l: f32) -> u8 {
    let l = l.clamp(0.0, 1.0);
    let s = if l <= 0.003_130_8 {
        l * 12.92
    } else {
        1.055 * l.powf(1.0 / 2.4) - 0.055
    };
    (s * 255.0).round().clamp(0.0, 255.0) as u8
}

fn hsl_to_rgb(h: f64, s: f64, l: f64) -> [u8; 3] {
    let byte = |v: f64| (v * 255.0).round().clamp(0.0, 255.0) as u8;
    let (s, l) = (s.clamp(0.0, 1.0), l.clamp(0.0, 1.0));
    if s == 0.0 {
        return [byte(l); 3];
    }
    let q = if l < 0.5 {
        l * (1.0 + s)
    } else {
        l + s - l * s
    };
    let p = 2.0 * l - q;
    let channel = |t: f64| {
        let t = t.rem_euclid(1.0);
        if t < 1.0 / 6.0 {
            p + (q - p) * 6.0 * t
        } else if t < 0.5 {
            q
        } else if t < 2.0 / 3.0 {
            p + (q - p) * (2.0 / 3.0 - t) * 6.0
        } else {
            p
        }
    };
    [
        byte(channel(h + 1.0 / 3.0)),
        byte(channel(h)),
        byte(channel(h - 1.0 / 3.0)),
    ]
}

// ---------------------------------------------------------------- fills

#[derive(Clone, Debug, PartialEq)]
pub struct GradientStop {
    /// From 0 to 1 along the gradient.
    pub position: f32,
    pub color: Color,
}

#[derive(Clone, Debug, PartialEq)]
pub enum GradientShape {
    /// `a:lin`: `angle` in degrees clockwise from the x axis; `scaled`
    /// stretches it with the shape (the angle holds in a square).
    Linear { angle: f32, scaled: bool },
    /// `a:path` (`circle`, `rect` or `shape`), radiating from the
    /// `fillToRect` (left, top, right, bottom insets as fractions).
    Path { kind: String, fill_to: [f32; 4] },
}

#[derive(Clone, Debug, PartialEq)]
pub struct Gradient {
    /// In document order; not necessarily sorted.
    pub stops: Vec<GradientStop>,
    pub shape: GradientShape,
    /// `a:tileRect`: left, top, right and bottom insets as fractions of
    /// the shape's box; a negative one reaches past it.
    pub tile: [f32; 4],
    pub rot_with_shape: bool,
}

#[derive(Clone, Debug)]
pub enum Fill {
    /// `a:noFill`.
    None,
    Solid(Color),
    Gradient(Gradient),
    Picture(Box<Picture>),
    /// `a:pattFill`: a preset pattern (`pct50`, `dkHorz` …) in two colours.
    Pattern {
        preset: String,
        fg: Option<Color>,
        bg: Option<Color>,
    },
    /// `a:grpFill`: the fill of the enclosing group.
    Group,
}

impl Fill {
    /// The fill element among `parent`'s children (`spPr`, `a:ln`,
    /// `a:bgPr` …); None when there is none.
    pub fn parse_in(parent: roxmltree::Node, pictures: &mut PictureSource) -> Option<Self> {
        dml_elements(parent).find_map(|n| Self::parse(n, pictures))
    }

    /// A fill element (`a:noFill`, `a:solidFill`, …); None for anything
    /// else. A solid fill without a readable colour is no fill.
    pub fn parse(node: roxmltree::Node, pictures: &mut PictureSource) -> Option<Self> {
        Some(match node.tag_name().name() {
            "noFill" => Fill::None,
            "solidFill" => Color::parse_in(node).map_or(Fill::None, Fill::Solid),
            "gradFill" => Fill::Gradient(parse_gradient(node)),
            "blipFill" => pictures(node).map_or(Fill::None, |p| Fill::Picture(Box::new(p))),
            "pattFill" => Fill::Pattern {
                preset: node.attribute("prst").unwrap_or("pct5").to_string(),
                fg: dml(node, "fgClr").and_then(Color::parse_in),
                bg: dml(node, "bgClr").and_then(Color::parse_in),
            },
            "grpFill" => Fill::Group,
            _ => return None,
        })
    }
}

/// A relative rectangle's left, top, right and bottom insets.
fn insets(rect: Option<roxmltree::Node>) -> [f32; 4] {
    ["l", "t", "r", "b"].map(|name| rect.and_then(|r| frac(r, name)).unwrap_or(0.0))
}

fn parse_gradient(node: roxmltree::Node) -> Gradient {
    let stops = dml(node, "gsLst")
        .into_iter()
        .flat_map(|l| dml_children(l, "gs"))
        .filter_map(|gs| {
            Some(GradientStop {
                position: frac(gs, "pos").unwrap_or(0.0).clamp(0.0, 1.0),
                color: Color::parse_in(gs)?,
            })
        })
        .collect();
    let shape = if let Some(path) = dml(node, "path") {
        GradientShape::Path {
            kind: path.attribute("path").unwrap_or("circle").to_string(),
            fill_to: insets(dml(path, "fillToRect")),
        }
    } else {
        let lin = dml(node, "lin");
        GradientShape::Linear {
            angle: lin
                .and_then(|l| num(l, "ang"))
                .map_or(0.0, |a| (a / 60_000.0) as f32),
            scaled: lin.and_then(|l| flag(l, "scaled")).unwrap_or(false),
        }
    };
    Gradient {
        stops,
        shape,
        tile: insets(dml(node, "tileRect")),
        rot_with_shape: flag(node, "rotWithShape").unwrap_or(true),
    }
}

// ---------------------------------------------------------------- outlines

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum LineCap {
    Flat,
    Round,
    Square,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum LineJoin {
    Round,
    Bevel,
    /// With the miter limit as a ratio (`a:miter @lim` / 100 000).
    Miter(Option<f32>),
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum EndKind {
    None,
    Triangle,
    Stealth,
    Diamond,
    Oval,
    /// The open arrow (`arrow`).
    Arrow,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum EndSize {
    Small,
    Medium,
    Large,
}

/// `a:ln @cmpd`: the parallel lines an outline is made of.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Compound {
    Single,
    Double,
    ThickThin,
    ThinThick,
    Triple,
}

/// `a:headEnd` / `a:tailEnd`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct LineEnd {
    pub kind: EndKind,
    pub width: EndSize,
    pub length: EndSize,
}

impl LineEnd {
    fn parse(node: roxmltree::Node) -> Self {
        let size = |name| match node.attribute(name) {
            Some("sm") => EndSize::Small,
            Some("lg") => EndSize::Large,
            _ => EndSize::Medium,
        };
        Self {
            kind: match node.attribute("type") {
                Some("triangle") => EndKind::Triangle,
                Some("stealth") => EndKind::Stealth,
                Some("diamond") => EndKind::Diamond,
                Some("oval") => EndKind::Oval,
                Some("arrow") => EndKind::Arrow,
                _ => EndKind::None,
            },
            width: size("w"),
            length: size("len"),
        }
    }
}

/// An outline (`a:ln`). Every field is optional: a shape's own outline
/// overrides the theme line its style picks field by field
/// ([`Line::over`]).
#[derive(Clone, Debug, Default)]
pub struct Line {
    /// In points.
    pub width: Option<f32>,
    pub fill: Option<Fill>,
    /// Dash and gap lengths in line widths, alternating, from `a:prstDash`
    /// or `a:custDash`; empty for a solid line.
    pub dash: Option<Vec<f32>>,
    pub cap: Option<LineCap>,
    pub join: Option<LineJoin>,
    pub compound: Option<Compound>,
    pub head: Option<LineEnd>,
    pub tail: Option<LineEnd>,
}

impl Line {
    pub fn parse(ln: roxmltree::Node, pictures: &mut PictureSource) -> Self {
        let dash = if let Some(p) = dml(ln, "prstDash") {
            Some(preset_dash(p.attribute("val").unwrap_or("solid")).to_vec())
        } else {
            dml(ln, "custDash").map(|c| {
                dml_children(c, "ds")
                    .flat_map(|ds| {
                        let len = |name| frac(ds, name).unwrap_or(0.0).max(0.0);
                        [len("d"), len("sp")]
                    })
                    .collect()
            })
        };
        let join = dml_elements(ln).find_map(|n| match n.tag_name().name() {
            "round" => Some(LineJoin::Round),
            "bevel" => Some(LineJoin::Bevel),
            "miter" => Some(LineJoin::Miter(frac(n, "lim"))),
            _ => None,
        });
        Self {
            width: num(ln, "w")
                .map(|w| (w.clamp(0.0, 20_116_800.0) / f64::from(EMU_PER_PT)) as f32),
            fill: Fill::parse_in(ln, pictures),
            dash,
            cap: match ln.attribute("cap") {
                Some("rnd") => Some(LineCap::Round),
                Some("sq") => Some(LineCap::Square),
                Some("flat") => Some(LineCap::Flat),
                _ => None,
            },
            join,
            compound: match ln.attribute("cmpd") {
                Some("sng") => Some(Compound::Single),
                Some("dbl") => Some(Compound::Double),
                Some("thickThin") => Some(Compound::ThickThin),
                Some("thinThick") => Some(Compound::ThinThick),
                Some("tri") => Some(Compound::Triple),
                _ => None,
            },
            head: dml(ln, "headEnd").map(LineEnd::parse),
            tail: dml(ln, "tailEnd").map(LineEnd::parse),
        }
    }

    /// This outline over `base`: each field this one leaves out comes from
    /// `base`.
    pub fn over(&self, base: &Line) -> Line {
        Line {
            width: self.width.or(base.width),
            fill: self.fill.clone().or_else(|| base.fill.clone()),
            dash: self.dash.clone().or_else(|| base.dash.clone()),
            cap: self.cap.or(base.cap),
            join: self.join.or(base.join),
            compound: self.compound.or(base.compound),
            head: self.head.or(base.head),
            tail: self.tail.or(base.tail),
        }
    }
}

/// `ST_PresetLineDashVal` as dash and gap lengths in line widths.
pub fn preset_dash(name: &str) -> &'static [f32] {
    match name {
        "dot" => &[1.0, 3.0],
        "dash" => &[4.0, 3.0],
        "lgDash" => &[8.0, 3.0],
        "dashDot" => &[4.0, 3.0, 1.0, 3.0],
        "lgDashDot" => &[8.0, 3.0, 1.0, 3.0],
        "lgDashDotDot" => &[8.0, 3.0, 1.0, 3.0, 1.0, 3.0],
        "sysDash" => &[3.0, 1.0],
        "sysDot" => &[1.0, 1.0],
        "sysDashDot" => &[3.0, 1.0, 1.0, 1.0],
        "sysDashDotDot" => &[3.0, 1.0, 1.0, 1.0, 1.0, 1.0],
        _ => &[],
    }
}

// ---------------------------------------------------------------- transform

/// `a:xfrm` (or `p:xfrm` of a graphic frame), in points.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Xfrm {
    pub x: f64,
    pub y: f64,
    pub w: f64,
    pub h: f64,
    /// Clockwise, in degrees.
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// A group's child space: `a:chOff` and `a:chExt` as (x, y, w, h).
    pub child: Option<[f64; 4]>,
}

impl Xfrm {
    pub fn parse(xfrm: roxmltree::Node) -> Self {
        // ST_Coordinate is bounded by ±27 273 042 316 900 EMU; the sizes are
        // non-negative.
        let emu =
            |v: f64| v.clamp(-27_273_042_316_900.0, 27_273_042_316_900.0) / f64::from(EMU_PER_PT);
        let pair = |name: &'static str, a: &str, b: &str| {
            dml(xfrm, name).map(|n| (emu(num(n, a).unwrap_or(0.0)), emu(num(n, b).unwrap_or(0.0))))
        };
        let (x, y) = pair("off", "x", "y").unwrap_or((0.0, 0.0));
        let (w, h) = pair("ext", "cx", "cy").unwrap_or((0.0, 0.0));
        let child = match (pair("chOff", "x", "y"), pair("chExt", "cx", "cy")) {
            (Some((cx, cy)), Some((cw, ch))) => Some([cx, cy, cw.max(0.0), ch.max(0.0)]),
            _ => None,
        };
        Self {
            x,
            y,
            w: w.max(0.0),
            h: h.max(0.0),
            rotation: num(xfrm, "rot").map_or(0.0, |r| (r / 60_000.0).rem_euclid(360.0)),
            flip_h: flag(xfrm, "flipH").unwrap_or(false),
            flip_v: flag(xfrm, "flipV").unwrap_or(false),
            child,
        }
    }
}

// -------------------------------------------------------------- effects

/// Where an outer shadow or a reflection lands: lengths in points, angles
/// in degrees.
#[derive(Clone, Debug, PartialEq)]
pub struct Cast {
    pub distance: f64,
    /// Clockwise from the right.
    pub direction: f64,
    /// `sx`, `sy`.
    pub scale: (f64, f64),
    /// `kx`, `ky`.
    pub skew: (f64, f64),
    /// `algn`: the point of the box the scale and skew keep, as fractions
    /// of its width and height from the top left.
    pub align: (f64, f64),
    /// `rotWithShape`: the offset and transform turn and flip with it.
    pub with_shape: bool,
}

impl Cast {
    fn parse(n: roxmltree::Node) -> Self {
        let ratio = |name| num(n, name).map_or(1.0, |v| v / 100_000.0);
        let align = match n.attribute("algn").unwrap_or("b") {
            "tl" => (0.0, 0.0),
            "t" => (0.5, 0.0),
            "tr" => (1.0, 0.0),
            "l" => (0.0, 0.5),
            "ctr" => (0.5, 0.5),
            "r" => (1.0, 0.5),
            "bl" => (0.0, 1.0),
            "br" => (1.0, 1.0),
            _ => (0.5, 1.0),
        };
        Self {
            distance: points(n, "dist"),
            direction: degrees(n, "dir"),
            scale: (ratio("sx"), ratio("sy")),
            skew: (degrees(n, "kx"), degrees(n, "ky")),
            align,
            with_shape: flag(n, "rotWithShape").unwrap_or(true),
        }
    }
}

/// A length of an effect, never negative, in points.
fn points(n: roxmltree::Node, name: &str) -> f64 {
    num(n, name).unwrap_or(0.0).max(0.0) / f64::from(EMU_PER_PT)
}

fn degrees(n: roxmltree::Node, name: &str) -> f64 {
    num(n, name).unwrap_or(0.0) / 60_000.0
}

/// `a:outerShdw`.
#[derive(Clone, Debug, PartialEq)]
pub struct OuterShadow {
    pub color: Color,
    pub blur: f64,
    pub cast: Cast,
}

/// `a:innerShdw`.
#[derive(Clone, Debug, PartialEq)]
pub struct InnerShadow {
    pub color: Color,
    pub blur: f64,
    pub distance: f64,
    /// Clockwise from the right.
    pub direction: f64,
}

/// `a:glow`.
#[derive(Clone, Debug, PartialEq)]
pub struct Glow {
    pub color: Color,
    pub radius: f64,
}

/// `a:reflection`: opaque by `start.1` up to `start.0` of the height from
/// the bottom, then fading to `end.1` at `end.0`.
#[derive(Clone, Debug, PartialEq)]
pub struct Reflection {
    pub blur: f64,
    /// Position and opacity, from 0 to 1.
    pub start: (f64, f64),
    pub end: (f64, f64),
    pub cast: Cast,
}

/// What of an `a:effectLst` is drawn. An empty list is a statement too: it
/// takes away the theme's effects.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct EffectList {
    pub shadow: Option<OuterShadow>,
    pub glow: Option<Glow>,
    pub inner: Option<InnerShadow>,
    /// `a:softEdge`: its radius.
    pub soft_edge: Option<f64>,
    pub reflection: Option<Reflection>,
}

impl EffectList {
    /// The `a:effectLst` under `parent` (`spPr`, `grpSpPr`, `a:effectStyle`).
    pub fn parse_in(parent: roxmltree::Node) -> Option<Self> {
        let list = dml(parent, "effectLst")?;
        Some(Self {
            shadow: dml(list, "outerShdw").and_then(|n| {
                Some(OuterShadow {
                    color: Color::parse_in(n)?,
                    blur: points(n, "blurRad"),
                    cast: Cast::parse(n),
                })
            }),
            glow: dml(list, "glow").and_then(|n| {
                Some(Glow {
                    color: Color::parse_in(n)?,
                    radius: points(n, "rad"),
                })
            }),
            inner: dml(list, "innerShdw").and_then(|n| {
                Some(InnerShadow {
                    color: Color::parse_in(n)?,
                    blur: points(n, "blurRad"),
                    distance: points(n, "dist"),
                    direction: degrees(n, "dir"),
                })
            }),
            soft_edge: dml(list, "softEdge")
                .map(|n| points(n, "rad"))
                .filter(|r| *r > 0.0),
            reflection: dml(list, "reflection").map(|n| {
                let part =
                    |name, default| frac(n, name).map_or(default, |v| f64::from(v).clamp(0.0, 1.0));
                Reflection {
                    blur: points(n, "blurRad"),
                    start: (part("stPos", 0.0), part("stA", 1.0)),
                    end: (part("endPos", 1.0), part("endA", 0.0)),
                    cast: Cast::parse(n),
                }
            }),
        })
    }
}

// ---------------------------------------------------------------- style

/// A style matrix reference (`a:lnRef`, `a:fillRef`, `a:effectRef`): an
/// index into the theme's lists and the colour that stands for `phClr`.
#[derive(Clone, Debug, PartialEq)]
pub struct StyleRef {
    pub index: u32,
    pub color: Option<Color>,
}

/// `p:style`: what a shape takes from the theme when its own properties
/// leave it out.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct ShapeStyle {
    pub line: Option<StyleRef>,
    pub fill: Option<StyleRef>,
    pub effect: Option<StyleRef>,
    /// `a:fontRef`: `major`, `minor` or `none`, and the text colour.
    pub font: Option<(String, Option<Color>)>,
}

impl ShapeStyle {
    pub fn parse(style: roxmltree::Node) -> Self {
        let reference = |name| {
            dml(style, name).map(|r| StyleRef {
                index: r
                    .attribute("idx")
                    .and_then(|v| v.trim().parse().ok())
                    .unwrap_or(0),
                color: Color::parse_in(r),
            })
        };
        Self {
            line: reference("lnRef"),
            fill: reference("fillRef"),
            effect: reference("effectRef"),
            font: dml(style, "fontRef").map(|f| {
                (
                    f.attribute("idx").unwrap_or("none").to_string(),
                    Color::parse_in(f),
                )
            }),
        }
    }
}

/// A theme's `a:fmtScheme`: the fills, outlines and background fills that
/// style references pick by index.
#[derive(Clone, Debug, Default)]
pub struct StyleMatrix {
    pub fills: Vec<Fill>,
    pub lines: Vec<Line>,
    pub background_fills: Vec<Fill>,
    /// One per `a:effectStyle`, empty for those without an `a:effectLst`.
    pub effects: Vec<EffectList>,
}

impl StyleMatrix {
    /// Read the `a:fmtScheme` of a theme part; empty when the XML is
    /// malformed or has none. Picture fills in the theme are left out.
    pub fn parse(theme_xml: &str) -> Self {
        let Ok(doc) = roxmltree::Document::parse(theme_xml) else {
            return Self::default();
        };
        let Some(scheme) = doc
            .descendants()
            .find(|n| n.has_tag_name((DML_NS, "fmtScheme")))
        else {
            return Self::default();
        };
        let mut no_pictures = |_: roxmltree::Node| None;
        let fills = |name, pictures: &mut PictureSource| -> Vec<Fill> {
            dml(scheme, name)
                .into_iter()
                .flat_map(dml_elements)
                .filter_map(|n| Fill::parse(n, pictures))
                .collect()
        };
        Self {
            fills: fills("fillStyleLst", &mut no_pictures),
            lines: dml(scheme, "lnStyleLst")
                .into_iter()
                .flat_map(|l| dml_children(l, "ln"))
                .map(|ln| Line::parse(ln, &mut no_pictures))
                .collect(),
            background_fills: fills("bgFillStyleLst", &mut no_pictures),
            effects: dml(scheme, "effectStyleLst")
                .into_iter()
                .flat_map(|l| dml_children(l, "effectStyle"))
                .map(|s| EffectList::parse_in(s).unwrap_or_default())
                .collect(),
        }
    }

    /// The fill a `fillRef` (or `bgRef`) index picks: 1 to 999 from the
    /// fill styles, 1001 and up from the background fills; 0 is no fill.
    pub fn fill(&self, index: u32) -> Option<&Fill> {
        match index {
            0 => None,
            1..=999 => self.fills.get(index as usize - 1),
            _ => self.background_fills.get(index as usize - 1001),
        }
    }

    /// The effects an `effectRef` index picks (from 1); 0 is none.
    pub fn effect(&self, index: u32) -> Option<&EffectList> {
        (index as usize)
            .checked_sub(1)
            .and_then(|i| self.effects.get(i))
    }

    /// The outline an `lnRef` index picks (from 1); 0 is none.
    pub fn line(&self, index: u32) -> Option<&Line> {
        (index as usize)
            .checked_sub(1)
            .and_then(|i| self.lines.get(i))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const A: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    fn with<T>(xml: &str, f: impl FnOnce(roxmltree::Node) -> T) -> T {
        let doc = roxmltree::Document::parse(xml).unwrap();
        f(doc.root_element())
    }

    fn scheme(name: &str) -> Option<[u8; 3]> {
        match name {
            "accent1" => Some([0x15, 0x60, 0x82]),
            "phClr" => Some([0xFF, 0, 0]),
            _ => None,
        }
    }

    #[test]
    fn colours_with_alpha_and_transforms() {
        let c = with(
            &format!(
                r#"<a:solidFill {A}><a:schemeClr val="accent1"><a:shade val="15000"/><a:alpha val="50000"/></a:schemeClr></a:solidFill>"#
            ),
            |n| Color::parse_in(n).unwrap(),
        );
        assert_eq!(c.base, BaseColor::Scheme("accent1".into()));
        let rgba = c.resolve(&scheme).unwrap();
        // PowerPoint exports 042433 for accent1 156082 at shade 15 %.
        assert_eq!(rgba.rgb, [0x04, 0x24, 0x33]);
        assert_eq!(rgba.alpha, 0.5);
        let sys = with(&format!(r#"<a:sysClr {A} val="windowText"/>"#), |n| {
            Color::parse(n).unwrap()
        });
        assert_eq!(sys.base, BaseColor::Rgb([0, 0, 0]));
        let hsl = with(
            &format!(r#"<a:hslClr {A} hue="0" sat="100000" lum="50000"/>"#),
            |n| Color::parse(n).unwrap(),
        );
        assert_eq!(hsl.base, BaseColor::Rgb([255, 0, 0]));
        let scrgb = with(
            &format!(r#"<a:scrgbClr {A} r="100000" g="0" b="100000"/>"#),
            |n| Color::parse(n).unwrap(),
        );
        assert_eq!(scrgb.base, BaseColor::Rgb([255, 0, 255]));
        assert!(with(&format!(r#"<a:srgbClr {A} val="xyz"/>"#), Color::parse).is_none());
        let unknown = Color {
            base: BaseColor::Scheme("accent9".into()),
            ..Color::rgb([0; 3])
        };
        assert_eq!(unknown.resolve(&scheme), None);
    }

    #[test]
    fn gradient_fill() {
        let fill = with(
            &format!(
                r#"<a:gradFill {A} rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs><a:gs pos="50000"><a:srgbClr val="FFFF00"/></a:gs></a:gsLst><a:lin ang="2700000" scaled="1"/></a:gradFill>"#
            ),
            |n| Fill::parse(n, &mut |_| None).unwrap(),
        );
        let Fill::Gradient(g) = fill else {
            panic!("not a gradient")
        };
        assert_eq!(g.stops.len(), 3);
        assert_eq!(g.stops[2].position, 0.5);
        assert_eq!(
            g.shape,
            GradientShape::Linear {
                angle: 45.0,
                scaled: true
            }
        );
    }

    #[test]
    fn outline_over_theme_line() {
        let theme_line = with(
            &format!(
                r#"<a:ln {A} w="19050" cap="flat"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>"#
            ),
            |n| Line::parse(n, &mut |_| None),
        );
        let own = with(
            &format!(
                r#"<a:ln {A} w="38100" cap="sq"><a:prstDash val="dot"/><a:tailEnd type="stealth" w="lg"/></a:ln>"#
            ),
            |n| Line::parse(n, &mut |_| None),
        );
        let line = own.over(&theme_line);
        assert_eq!(line.width, Some(3.0));
        assert_eq!(line.cap, Some(LineCap::Square));
        assert_eq!(line.dash.as_deref(), Some(&[1.0, 3.0][..]));
        assert_eq!(line.join, Some(LineJoin::Miter(Some(8.0))));
        assert!(matches!(line.fill, Some(Fill::Solid(_))));
        assert_eq!(
            line.tail,
            Some(LineEnd {
                kind: EndKind::Stealth,
                width: EndSize::Large,
                length: EndSize::Medium
            })
        );
        assert_eq!(line.head, None);
    }

    #[test]
    fn transform() {
        let x = with(
            &format!(
                r#"<a:xfrm {A} rot="-1200000" flipV="1"><a:off x="12700" y="25400"/><a:ext cx="127000" cy="-5"/><a:chOff x="0" y="0"/><a:chExt cx="63500" cy="63500"/></a:xfrm>"#
            ),
            Xfrm::parse,
        );
        assert_eq!((x.x, x.y, x.w, x.h), (1.0, 2.0, 10.0, 0.0));
        assert_eq!(x.rotation, 340.0);
        assert!(x.flip_v && !x.flip_h);
        assert_eq!(x.child, Some([0.0, 0.0, 5.0, 5.0]));
    }

    #[test]
    fn effects() {
        let list = with(
            &format!(
                r#"<p {A}><a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow><a:outerShdw blurRad="127000" dist="12700" dir="5400000" sy="50000" kx="1200000" algn="bl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst></p>"#
            ),
            |n| EffectList::parse_in(n).unwrap(),
        );
        assert_eq!(list.glow.as_ref().map(|g| g.radius), Some(5.0));
        let s = list.shadow.unwrap();
        let c = s.cast;
        assert_eq!((s.blur, c.distance, c.direction), (10.0, 1.0, 90.0));
        assert_eq!((c.scale, c.skew), ((1.0, 0.5), (20.0, 0.0)));
        assert_eq!((c.align, c.with_shape), ((0.0, 1.0), false));
        let list = with(
            &format!(
                r#"<p {A}><a:effectLst><a:innerShdw blurRad="25400" dir="5400000"><a:srgbClr val="000000"/></a:innerShdw><a:reflection stA="50000" endPos="55000" dist="12700" sy="-100000" algn="bl" rotWithShape="0"/><a:softEdge rad="12700"/></a:effectLst></p>"#
            ),
            |n| EffectList::parse_in(n).unwrap(),
        );
        assert_eq!(list.soft_edge, Some(1.0));
        let i = list.inner.unwrap();
        assert_eq!((i.blur, i.distance, i.direction), (2.0, 0.0, 90.0));
        let r = list.reflection.unwrap();
        assert_eq!((r.start, r.end.1, r.cast.scale.1), ((0.0, 0.5), 0.0, -1.0));
        let empty = with(&format!("<p {A}><a:effectLst/></p>"), |n| {
            EffectList::parse_in(n)
        });
        assert_eq!(empty, Some(EffectList::default()));
        assert!(with(&format!("<p {A}/>"), EffectList::parse_in).is_none());
    }

    #[test]
    fn style_matrix_and_references() {
        let theme = format!(
            r#"<a:theme {A}><a:themeElements><a:fmtScheme><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"/></a:gs></a:gsLst></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w="12700"/><a:ln w="19050"/></a:lnStyleLst><a:bgFillStyleLst><a:noFill/></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#
        );
        let m = StyleMatrix::parse(&theme);
        assert!(matches!(m.fill(1), Some(Fill::Solid(_))));
        assert!(matches!(m.fill(2), Some(Fill::Gradient(_))));
        assert!(m.fill(0).is_none() && m.fill(3).is_none());
        assert!(matches!(m.fill(1001), Some(Fill::None)));
        assert_eq!(m.line(2).and_then(|l| l.width), Some(1.5));
        assert!(m.line(0).is_none());
        assert!(StyleMatrix::parse("<oops").fills.is_empty());

        let style = with(
            &format!(
                r#"<p:style xmlns:p="urn:p" {A}><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="x"/><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>"#
            ),
            ShapeStyle::parse,
        );
        assert_eq!(style.line.as_ref().map(|r| r.index), Some(2));
        assert_eq!(style.fill.as_ref().map(|r| r.index), Some(0));
        assert_eq!(style.font.as_ref().map(|f| f.0.as_str()), Some("minor"));
    }
}
