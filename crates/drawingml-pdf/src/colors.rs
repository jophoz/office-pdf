//! Colours through a scheme: a fill or an outline resolved to what is
//! painted, with the host's scheme colours (a slide's colour map over its
//! theme, a workbook's theme).

use drawingml::pattern;
use drawingml::props::{
    Color, EffectList, EndKind, Fill, Line, LineCap, LineJoin, ShapeStyle, StyleMatrix,
};

use crate::effects::{Effects, Glow, InnerShadow, Shadow};
use crate::paint::{Paint, Stroke};

/// The width PowerPoint gives an outline that names none.
pub const DEFAULT_LINE_WIDTH: f32 = 0.75;

/// Scheme colours by name (`accent1`, `tx1` …), and what fills and
/// outlines paint through them.
pub trait Scheme {
    fn scheme(&self, name: &str) -> Option<[u8; 3]>;

    /// `color`, with `placeholder` standing for `phClr`.
    fn resolve(&self, color: &Color, placeholder: Option<[u8; 3]>) -> Option<([u8; 3], f32)> {
        let rgba = color.resolve(&|name| {
            if name == "phClr" {
                placeholder
            } else {
                self.scheme(name)
            }
        })?;
        Some((rgba.rgb, rgba.alpha))
    }

    /// A style reference's colour, which stands for `phClr` in the theme
    /// fill or line it picks.
    fn reference_color(&self, color: Option<&Color>) -> Option<[u8; 3]> {
        color
            .and_then(|c| self.resolve(c, None))
            .map(|(rgb, _)| rgb)
    }

    /// A shape's fill: its own, else the theme fill its style's `fillRef`
    /// picks. `group` is what `a:grpFill` takes.
    fn shape_fill(
        &self,
        own: Option<&Fill>,
        style: Option<&ShapeStyle>,
        matrix: &StyleMatrix,
        group: Option<&Fill>,
    ) -> Option<Paint> {
        let reference = style.and_then(|s| s.fill.as_ref());
        let placeholder = self.reference_color(reference.and_then(|r| r.color.as_ref()));
        match own {
            Some(fill) => self.paint(fill, placeholder, group),
            None => {
                let r = reference?;
                self.paint(matrix.fill(r.index)?, placeholder, group)
            }
        }
    }

    /// A shape's outline: its own `a:ln` over the theme line its style's
    /// `lnRef` picks.
    fn shape_stroke(
        &self,
        own: Option<&Line>,
        style: Option<&ShapeStyle>,
        matrix: &StyleMatrix,
    ) -> Option<Stroke> {
        let reference = style.and_then(|s| s.line.as_ref());
        let placeholder = self.reference_color(reference.and_then(|r| r.color.as_ref()));
        let base = reference.and_then(|r| matrix.line(r.index));
        let line: Line = match (own, base) {
            (Some(own), Some(base)) => own.over(base),
            (Some(own), None) => own.clone(),
            (None, Some(base)) => base.clone(),
            (None, None) => return None,
        };
        self.line_stroke(&line, placeholder)
    }

    /// A shape's effects: its own `a:effectLst`, else the theme
    /// effects its style's `effectRef` picks.
    fn shape_effects(
        &self,
        own: Option<&EffectList>,
        style: Option<&ShapeStyle>,
        matrix: &StyleMatrix,
    ) -> Effects {
        let reference = style.and_then(|s| s.effect.as_ref());
        let placeholder = self.reference_color(reference.and_then(|r| r.color.as_ref()));
        let Some(list) = own.or_else(|| matrix.effect(reference?.index)) else {
            return Effects::default();
        };
        Effects {
            shadow: list.shadow.as_ref().and_then(|s| {
                let (rgb, alpha) = self.resolve(&s.color, placeholder)?;
                Some(Shadow {
                    rgb,
                    alpha,
                    blur: s.blur,
                    cast: s.cast.clone(),
                })
            }),
            glow: list.glow.as_ref().and_then(|g| {
                let (rgb, alpha) = self.resolve(&g.color, placeholder)?;
                Some(Glow {
                    rgb,
                    alpha,
                    radius: g.radius,
                })
            }),
            inner: list.inner.as_ref().and_then(|i| {
                let (rgb, alpha) = self.resolve(&i.color, placeholder)?;
                Some(InnerShadow {
                    rgb,
                    alpha,
                    blur: i.blur,
                    distance: i.distance,
                    direction: i.direction,
                })
            }),
            soft_edge: list.soft_edge,
            reflection: list.reflection.clone(),
            of_ink: false,
        }
    }

    fn paint(
        &self,
        fill: &Fill,
        placeholder: Option<[u8; 3]>,
        group: Option<&Fill>,
    ) -> Option<Paint> {
        match fill {
            Fill::None => None,
            Fill::Solid(c) => {
                let (rgb, alpha) = self.resolve(c, placeholder)?;
                Some(Paint::Solid { rgb, alpha })
            }
            Fill::Gradient(g) => {
                let mut stops: Vec<(f32, [u8; 3])> = g
                    .stops
                    .iter()
                    .filter_map(|s| Some((s.position, self.resolve(&s.color, placeholder)?.0)))
                    .collect();
                stops.sort_by(|a, b| a.0.total_cmp(&b.0));
                if stops.is_empty() {
                    return None;
                }
                Some(Paint::Gradient {
                    stops,
                    shape: g.shape.clone(),
                })
            }
            Fill::Picture(p) => Some(Paint::Picture(p.clone())),
            // ponytail: the colours' transparency is left out; an unknown
            // preset fills with the background colour.
            Fill::Pattern { preset, fg, bg } => {
                let color = |c: &Option<Color>, default| {
                    c.as_ref()
                        .and_then(|c| self.resolve(c, placeholder))
                        .map_or(default, |c| c.0)
                };
                let (fg, bg) = (color(fg, [0, 0, 0]), color(bg, [255, 255, 255]));
                Some(match pattern::preset_pixels(preset, fg, bg) {
                    Some(cells) => Paint::Pattern(cells),
                    None => Paint::Solid {
                        rgb: bg,
                        alpha: 1.0,
                    },
                })
            }
            Fill::Group => group.and_then(|g| self.paint(g, placeholder, None)),
        }
    }

    /// An outline as drawn, with `placeholder` standing for `phClr`.
    fn line_stroke(&self, line: &Line, placeholder: Option<[u8; 3]>) -> Option<Stroke> {
        let (rgb, alpha) = match self.paint(line.fill.as_ref()?, placeholder, None)? {
            Paint::Solid { rgb, alpha } => (rgb, alpha),
            // ponytail: a gradient outline drawn in its first colour.
            Paint::Gradient { stops, .. } => (stops.first()?.1, 1.0),
            // ponytail: a pattern outline drawn in its first cell's colour.
            Paint::Pattern(cells) => ([cells[0], cells[1], cells[2]], 1.0),
            Paint::Picture(_) => return None,
        };
        let open_end = |e: Option<drawingml::props::LineEnd>| e.filter(|e| e.kind != EndKind::None);
        Some(Stroke {
            rgb,
            alpha,
            width: line.width.unwrap_or(DEFAULT_LINE_WIDTH),
            dash: line.dash.clone().unwrap_or_default(),
            cap: line.cap.unwrap_or(LineCap::Flat),
            // The export joins round when the outline names no join
            // (probe-shapes, the outlined picture).
            join: line.join.unwrap_or(LineJoin::Round),
            head: open_end(line.head),
            tail: open_end(line.tail),
        })
    }
}
