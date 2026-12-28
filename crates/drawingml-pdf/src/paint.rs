//! Drawing one shape: its geometry filled and outlined as PowerPoint's PDF
//! export does (docs/MEASUREMENTS.md, "Formas"):
//!
//! - fills use the even-odd rule; a preset's darkened and lightened paths
//!   ([`drawingml::path_shade`]) take the fill colour shaded;
//! - a two-stop gradient is sampled, interpolated in linear light along a
//!   cosine ease; three stops or more interpolate linearly in sRGB. With
//!   `scaled`, the angle holds in the unit square stretched to the box;
//! - dashes are the preset lengths times the line width; with round or
//!   square caps each dash loses one width and each gap gains it;
//! - arrowheads measure 2, 3 or 5 times the line width (2 pt at least) for
//!   small, medium and large; the line stops under the head;
//! - a picture's outline is drawn around it, not centred on its edge;
//! - a preset pattern ([`drawingml::pattern`]) and a tiled picture
//!   (`a:tile`) are tiling patterns: the pattern's cells repeat from the
//!   page's top-left corner, a picture's tiles from the frame's.

use drawingml::geometry::{EvaluatedPath, EvaluatedShape, PathFill, ResolvedCommand};
use drawingml::path_shade::path_shade;
use drawingml::pattern;
use drawingml::props::{Compound, EndKind, EndSize, GradientShape, LineCap, LineEnd, LineJoin};
use drawingml::shape_path::evaluate_shape_geometry;
use drawingml::{ImageEmbedder, Picture, ShapeGeometry, draw_image};
use pdf_out::canvas::{Content, concat};
use pdf_out::document::DocumentWriter;
use pdf_out::shading::{
    AxialGradient, GradientFunction, write_axial_pattern, write_radial_pattern,
};
use pdf_out::tiling::{write_image_tiling, write_rgb_image};
use pdf_writer::types::{ColorSpaceOperand, LineCapStyle, LineJoinStyle};
use pdf_writer::{Name, Ref};

use crate::effects::{Opacity, PICTURE_PREFIX};
use crate::place::Placement;

/// The smallest tile side drawn as a tiling pattern, in points.
const MIN_TILE: f32 = 0.1;

/// A resolved fill.
#[derive(Clone, Debug)]
pub enum Paint {
    Solid {
        rgb: [u8; 3],
        alpha: f32,
    },
    Gradient(Gradient),
    Picture(Box<Picture>),
    /// A preset pattern's 8 x 8 cells, rows top down.
    Pattern {
        rgb: Vec<u8>,
        /// When not all opaque.
        alpha: Option<Vec<u8>>,
    },
}

/// Two pictures count as different: comparing them is not worth it.
impl PartialEq for Paint {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Paint::Solid { rgb, alpha }, Paint::Solid { rgb: r, alpha: a }) => {
                rgb == r && alpha == a
            }
            (Paint::Gradient(a), Paint::Gradient(b)) => a == b,
            (Paint::Pattern { rgb, alpha }, Paint::Pattern { rgb: r, alpha: a }) => {
                rgb == r && alpha == a
            }
            _ => false,
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Gradient {
    /// Position, colour and opacity, sorted by position.
    pub stops: Vec<(f32, [u8; 3], f32)>,
    pub shape: GradientShape,
    /// Insets of the box it spreads over (`a:tileRect`).
    pub tile: [f32; 4],
    /// It does not turn with the shape: it spreads over the box that holds
    /// the turned one.
    pub upright: bool,
}

/// A resolved outline.
#[derive(Clone, Debug, PartialEq)]
pub struct Stroke {
    pub rgb: [u8; 3],
    pub alpha: f32,
    pub width: f32,
    /// In line widths, as `a:prstDash`/`a:custDash` give them.
    pub dash: Vec<f32>,
    pub cap: LineCap,
    pub join: LineJoin,
    pub head: Option<LineEnd>,
    pub tail: Option<LineEnd>,
    /// A gradient or a pattern in place of `rgb`.
    pub ink: Option<Box<Paint>>,
    pub compound: Compound,
}

/// A plain black hairline of a shape: flat ends, round joins.
impl Default for Stroke {
    fn default() -> Self {
        Self {
            rgb: [0; 3],
            alpha: 1.0,
            width: 0.75,
            dash: Vec::new(),
            cap: LineCap::Flat,
            join: LineJoin::Round,
            head: None,
            tail: None,
            ink: None,
            compound: Compound::Single,
        }
    }
}

/// A box in the space being drawn in: left, bottom, width and height.
type Bounds = [f32; 4];

/// The space being drawn in: where the shape's box is in it, and what
/// takes it to the page.
#[derive(Clone, Copy)]
struct Space {
    bounds: Bounds,
    matrix: [f32; 6],
    /// The box holds an ellipse.
    round: bool,
}

/// One page being drawn, with what its shapes need from the document.
pub struct Painter<'a> {
    pub content: Content,
    pub doc: &'a mut DocumentWriter,
    pub images: &'a mut ImageEmbedder,
    /// Gradient and tiling patterns this page names.
    pub patterns: Vec<(String, Ref)>,
    pub page_height: f64,
    /// Printed points a unit of the content's space takes: what the
    /// resolution of blurred effects follows.
    pub scale: f64,
    /// The content's space to the page's default one, where patterns live;
    /// the identity in a slide's content and in a form.
    pub base: [f32; 6],
    /// Graphics states this page names (soft masks).
    pub states: Vec<(String, Ref)>,
    /// An inner shadow waiting for the fill it goes over, before the
    /// outline: an image's name and place.
    pub(crate) inner: Option<(String, [f32; 6])>,
    /// Leave outlines out (a silhouette of the fill alone).
    pub(crate) fill_only: bool,
    /// While an effect records what casts it: the opacity of each picture
    /// drawn ([`crate::effects`]).
    pub(crate) silhouette: Option<Vec<Opacity>>,
}

impl<'a> Painter<'a> {
    pub fn new(
        content: Content,
        doc: &'a mut DocumentWriter,
        images: &'a mut ImageEmbedder,
        page_height: f64,
    ) -> Self {
        Self {
            content,
            doc,
            images,
            patterns: Vec::new(),
            page_height,
            scale: 1.0,
            base: pdf_out::canvas::IDENTITY,
            states: Vec::new(),
            inner: None,
            fill_only: false,
            silhouette: None,
        }
    }
}

fn opacity(alpha: f32) -> Option<u8> {
    let pct = (alpha.clamp(0.0, 1.0) * 100.0).round() as u8;
    (pct < 100).then_some(pct)
}

fn emit(content: &mut Content, commands: &[ResolvedCommand]) {
    for cmd in commands {
        match *cmd {
            ResolvedCommand::MoveTo(x, y) => {
                content.move_to(x as f32, y as f32);
            }
            ResolvedCommand::LineTo(x, y) => {
                content.line_to(x as f32, y as f32);
            }
            ResolvedCommand::CubicTo {
                x1,
                y1,
                x2,
                y2,
                x,
                y,
            } => {
                content.cubic_to(
                    x1 as f32, y1 as f32, x2 as f32, y2 as f32, x as f32, y as f32,
                );
            }
            ResolvedCommand::Close => {
                content.close_path();
            }
        }
    }
}

fn geometry(shape: &ShapeGeometry, w: f64, h: f64) -> EvaluatedShape {
    evaluate_shape_geometry(shape, w, h)
        .or_else(|| evaluate_shape_geometry(&ShapeGeometry::default(), w, h))
        .unwrap_or(EvaluatedShape {
            paths: Vec::new(),
            text_rect: None,
        })
}

impl Painter<'_> {
    /// Draw a shape: `fill` inside its geometry, then `stroke` along it.
    pub fn shape(
        &mut self,
        place: &Placement,
        shape: &ShapeGeometry,
        fill: Option<&Paint>,
        stroke: Option<&Stroke>,
    ) {
        if !place.is_drawable() || (fill.is_none() && stroke.is_none()) {
            return;
        }
        let eval = geometry(shape, place.w, place.h);
        let matrix = place.matrix(self.page_height);
        let space = Space {
            bounds: [0.0, 0.0, place.w as f32, place.h as f32],
            matrix,
            round: shape.preset.as_deref() == Some("ellipse"),
        };
        self.content.save_state();
        self.content.transform(matrix);
        if let Some(fill) = fill {
            self.fill(&eval, shape.preset.as_deref(), fill, place, space);
            self.draw_inner(matrix);
        }
        if let Some(stroke) = stroke.filter(|_| !self.fill_only) {
            self.stroke(&eval, stroke, space);
        }
        self.content.restore_state();
    }

    /// Draw `paths`, given in the own space of the box `place` (y up, from
    /// its bottom-left corner): `fill` inside them (a gradient spans the
    /// box), then `stroke` along them.
    pub fn paths(
        &mut self,
        place: &Placement,
        paths: Vec<Vec<ResolvedCommand>>,
        fill: Option<&Paint>,
        stroke: Option<&Stroke>,
    ) {
        if !place.is_drawable() || paths.is_empty() || (fill.is_none() && stroke.is_none()) {
            return;
        }
        let finite = |c: &ResolvedCommand| match *c {
            ResolvedCommand::MoveTo(x, y) | ResolvedCommand::LineTo(x, y) => {
                x.is_finite() && y.is_finite()
            }
            ResolvedCommand::CubicTo {
                x1,
                y1,
                x2,
                y2,
                x,
                y,
            } => [x1, y1, x2, y2, x, y].iter().all(|v| v.is_finite()),
            ResolvedCommand::Close => true,
        };
        let eval = EvaluatedShape {
            paths: paths
                .into_iter()
                .filter(|p| p.iter().all(finite))
                .map(|commands| EvaluatedPath {
                    commands,
                    fill: PathFill::Norm,
                    stroke: true,
                })
                .collect(),
            text_rect: None,
        };
        let matrix = place.matrix(self.page_height);
        let space = Space {
            bounds: [0.0, 0.0, place.w as f32, place.h as f32],
            matrix,
            round: false,
        };
        self.content.save_state();
        self.content.transform(matrix);
        if let Some(fill) = fill {
            self.fill(&eval, None, fill, place, space);
        }
        if let Some(stroke) = stroke {
            self.stroke(&eval, stroke, space);
        }
        self.content.restore_state();
    }

    /// Draw a picture over its box, clipped to `clip` when it is not a
    /// rectangle, then its outline.
    pub fn picture(
        &mut self,
        place: &Placement,
        picture: &Picture,
        clip: &ShapeGeometry,
        stroke: Option<&Stroke>,
    ) {
        if !place.is_drawable() {
            return;
        }
        let eval = geometry(clip, place.w, place.h);
        self.content.save_state();
        let matrix = place.matrix(self.page_height);
        self.content.transform(matrix);
        self.draw_picture(
            &eval,
            clip.preset.as_deref() == Some("rect"),
            picture,
            place,
        );
        self.draw_inner(matrix);
        if let Some(stroke) = stroke.filter(|_| !self.fill_only) {
            // A picture's outline lies wholly outside it: the export strokes
            // the frame grown by half the width on every side.
            let grow = f64::from(stroke.width.max(0.0));
            let outline = geometry(clip, place.w + grow, place.h + grow);
            let half = (grow / 2.0) as f32;
            let shift = [1.0, 0.0, 0.0, 1.0, -half, -half];
            let space = Space {
                bounds: [0.0, 0.0, (place.w + grow) as f32, (place.h + grow) as f32],
                matrix: concat(shift, matrix),
                round: clip.preset.as_deref() == Some("ellipse"),
            };
            self.content.save_state();
            self.content.transform(shift);
            self.stroke(&outline, stroke, space);
            self.content.restore_state();
        }
        self.content.restore_state();
    }

    /// Draw the waiting inner shadow; `matrix` is the shape's, in force.
    fn draw_inner(&mut self, matrix: [f32; 6]) {
        if let Some((name, place)) = self.inner.take() {
            self.content.restore_state();
            self.content.save_state();
            self.content.transform(place);
            self.content.x_object(Name(name.as_bytes()));
            self.content.restore_state();
            self.content.save_state();
            self.content.transform(matrix);
        }
    }

    /// Stroke a straight line between two points of the page (y up).
    pub fn segment(&mut self, from: (f64, f64), to: (f64, f64), stroke: &Stroke) {
        if ![from.0, from.1, to.0, to.1].iter().all(|v| v.is_finite()) {
            return;
        }
        let line = EvaluatedShape {
            paths: vec![EvaluatedPath {
                commands: vec![
                    ResolvedCommand::MoveTo(from.0, from.1),
                    ResolvedCommand::LineTo(to.0, to.1),
                ],
                fill: PathFill::None,
                stroke: true,
            }],
            text_rect: None,
        };
        let (x, y) = (from.0.min(to.0), from.1.min(to.1));
        let (w, h) = ((from.0 - to.0).abs(), (from.1 - to.1).abs());
        let space = Space {
            bounds: [x, y, w, h].map(|v| v as f32),
            matrix: pdf_out::canvas::IDENTITY,
            round: false,
        };
        self.stroke(&line, stroke, space);
    }

    fn draw_picture(
        &mut self,
        eval: &EvaluatedShape,
        rectangular: bool,
        picture: &Picture,
        place: &Placement,
    ) {
        let (w, h) = (place.w as f32, place.h as f32);
        if w <= 0.0 || h <= 0.0 {
            return;
        }
        if let Some(pictures) = &mut self.silhouette {
            let name = format!("{PICTURE_PREFIX}{}", pictures.len());
            // A tiled picture covers its frame whole.
            pictures.push(match picture.tile {
                Some(_) => None,
                None => drawingml::opacity_mask(picture),
            });
            self.place_picture(eval, rectangular, &name, (w, h));
            return;
        }
        if let Some(tile) = &picture.tile {
            let (tw, th) = picture.tile_size(tile);
            // Tiles too small to see (a hostile scale or resolution) would
            // only slow viewers down: those pictures are stretched.
            if tw >= MIN_TILE && th >= MIN_TILE && tw.is_finite() && th.is_finite() {
                return self.draw_tiles(eval, picture, (tw, th), tile, place);
            }
        }
        let images = &mut *self.images;
        let name = self
            .doc
            .with_parts(|pdf, alloc| images.embed(pdf, alloc, picture, (w, h)));
        self.place_picture(eval, rectangular, &name, (w, h));
    }

    fn place_picture(
        &mut self,
        eval: &EvaluatedShape,
        rectangular: bool,
        name: &str,
        (w, h): (f32, f32),
    ) {
        self.content.save_state();
        if !rectangular {
            for path in eval.paths.iter().filter(|p| p.fill != PathFill::None) {
                emit(&mut self.content, &path.commands);
            }
            self.content.clip_even_odd();
            self.content.end_path();
        }
        draw_image(&mut self.content, name, [0.0, 0.0, w, h]);
        self.content.restore_state();
    }

    /// `picture` tiled over the filled paths of `eval`.
    fn draw_tiles(
        &mut self,
        eval: &EvaluatedShape,
        picture: &Picture,
        (tw, th): (f32, f32),
        tile: &drawingml::Tile,
        place: &Placement,
    ) {
        let (w, h) = (place.w as f32, place.h as f32);
        let images = &mut *self.images;
        let name = self
            .doc
            .with_parts(|pdf, alloc| images.embed(pdf, alloc, picture, (tw, th)));
        let Some(image) = images
            .xobjects()
            .iter()
            .find(|(n, _)| *n == name)
            .map(|&(_, r)| r)
        else {
            return;
        };
        // The first tile's top-left corner, from the frame's (y down).
        let x = tile.align.0 * (w - tw) + tile.offset.0;
        let y = tile.align.1 * (h - th) + tile.offset.1;
        // As the export writes it: the tile's space in pixels, its origin
        // at the first tile's top-left corner (the same tiling).
        let (pw, ph) = (picture.pixel_width as f32, picture.pixel_height as f32);
        let to_box = [tw / pw, 0.0, 0.0, th / ph, x, h - y];
        let matrix = concat(to_box, place.matrix(self.page_height));
        let pattern = self
            .doc
            .with_parts(|pdf, alloc| write_image_tiling(pdf, alloc, image, (pw, ph), matrix));
        if let Some(pattern) = pattern {
            let name = self.name_pattern(pattern);
            self.fill_with_pattern(eval, &name);
        }
    }

    fn name_pattern(&mut self, pattern: Ref) -> String {
        let name = format!("Pt{}", self.patterns.len() + 1);
        self.patterns.push((name.clone(), pattern));
        name
    }

    /// Fill the filled paths of `eval` with the page's pattern `name`.
    fn fill_with_pattern(&mut self, eval: &EvaluatedShape, name: &str) {
        self.content.save_state();
        self.content
            .set_fill_color_space(ColorSpaceOperand::Pattern);
        self.content.set_fill_pattern([], Name(name.as_bytes()));
        for path in eval.paths.iter().filter(|p| p.fill != PathFill::None) {
            emit(&mut self.content, &path.commands);
        }
        self.content.fill_even_odd();
        self.content.restore_state();
    }

    /// A preset pattern's cells, repeated from the page's top-left corner.
    /// The export starts the pattern at the corner of that grid at or
    /// before the shape's own top-left corner (`matrix` maps the box to the
    /// page): the same tiling, which renderers round alike.
    fn preset_pattern(
        &mut self,
        (rgb, alpha): (&[u8], Option<&[u8]>),
        [left, bottom, _, height]: Bounds,
        matrix: [f32; 6],
    ) -> Option<String> {
        // Two pixels a cell over a 16-unit tile, as the export writes them.
        let doubled = |cells: &[u8], n: usize| -> Vec<u8> {
            cells
                .chunks(8 * n)
                .flat_map(|row| {
                    let wide: Vec<u8> = row.chunks(n).flat_map(|px| [px, px].concat()).collect();
                    [wide.clone(), wide].concat()
                })
                .collect()
        };
        let (rgb, alpha) = (doubled(rgb, 3), alpha.map(|a| doubled(a, 1)));
        let unit = pattern::CELL / 2.0;
        let side = f64::from(pattern::CELL) * 8.0;
        let page = self.page_height;
        // The box's top-left corner on the page.
        let [a, b, c, d, e, f] = matrix.map(f64::from);
        let (l, t) = (f64::from(left), f64::from(bottom + height));
        let (x, y) = (a * l + c * t + e, b * l + d * t + f);
        let snap = |v: f64| (v / side + 1e-6).floor() * side;
        let (left, top) = (snap(x), page - snap(page - y));
        let pattern = self.doc.with_parts(|pdf, alloc| {
            let image = write_rgb_image(pdf, alloc, (16, 16), &rgb, alpha.as_deref());
            write_image_tiling(
                pdf,
                alloc,
                image,
                (16.0, 16.0),
                [unit, 0.0, 0.0, unit, left as f32, top as f32],
            )
        })?;
        Some(self.name_pattern(pattern))
    }

    fn fill(
        &mut self,
        eval: &EvaluatedShape,
        preset: Option<&str>,
        paint: &Paint,
        place: &Placement,
        space: Space,
    ) {
        let filled: Vec<(usize, &[ResolvedCommand])> = eval
            .paths
            .iter()
            .enumerate()
            .filter(|(_, p)| p.fill != PathFill::None)
            .map(|(i, p)| (i, p.commands.as_slice()))
            .collect();
        if filled.is_empty() {
            return;
        }
        // Only the opacity counts in a silhouette.
        let opaque = Paint::Solid {
            rgb: [0; 3],
            alpha: 1.0,
        };
        let paint = match paint {
            Paint::Gradient(_) | Paint::Pattern { .. } if self.silhouette.is_some() => &opaque,
            _ => paint,
        };
        match paint {
            Paint::Solid { rgb, alpha } => {
                self.content.save_state();
                if let Some(pct) = opacity(*alpha) {
                    self.content.set_fill_alpha(pct);
                }
                let shade = |i: usize| preset.and_then(|p| path_shade(p, i));
                // The plain paths together (a donut's ring is one fill),
                // then each shaded one over them.
                set_fill(&mut self.content, *rgb);
                for (_, commands) in filled.iter().filter(|(i, _)| shade(*i).is_none()) {
                    emit(&mut self.content, commands);
                }
                self.content.fill_even_odd();
                for (i, commands) in &filled {
                    if let Some(s) = shade(*i) {
                        set_fill(&mut self.content, s.apply(*rgb));
                        emit(&mut self.content, commands);
                        self.content.fill_even_odd();
                    }
                }
                self.content.restore_state();
            }
            Paint::Picture(picture) => self.draw_picture(eval, false, picture, place),
            Paint::Gradient(_) | Paint::Pattern { .. } => {
                self.content.save_state();
                if let Some(name) = self.ink_pattern(paint, space, None) {
                    self.fill_with_pattern(eval, &name);
                }
                self.content.restore_state();
            }
        }
    }

    /// The page pattern of a gradient or a preset pattern over `space`; its
    /// name. A translucent gradient also masks what comes next, set while
    /// `space` (or what `outer` takes it to) is the space in force.
    fn ink_pattern(
        &mut self,
        paint: &Paint,
        space: Space,
        outer: Option<[f32; 6]>,
    ) -> Option<String> {
        match paint {
            Paint::Gradient(g) => self.gradient(g, space, outer),
            Paint::Pattern { rgb, alpha } => {
                self.preset_pattern((rgb, alpha.as_deref()), space.bounds, space.matrix)
            }
            Paint::Solid { .. } | Paint::Picture(_) => None,
        }
    }

    fn gradient(&mut self, g: &Gradient, space: Space, outer: Option<[f32; 6]>) -> Option<String> {
        let mut bounds = space.bounds;
        // What the bounds are given in, to the space in force.
        let mut from = pdf_out::canvas::IDENTITY;
        if g.upright {
            bounds = turned_bounds(bounds, space.matrix);
            from = invert(space.matrix)?;
        }
        let [x, y, w, h] = bounds;
        if !(w > 0.0 && h > 0.0) {
            return None;
        }
        // The gradient's own space is y down, from the box's top left.
        let down = concat([1.0, 0.0, 0.0, -1.0, x, y + h], from);
        let translucent = g.stops.iter().any(|s| s.2 < 1.0);
        let function = |mask: bool| -> Option<GradientFunction> {
            let gray = |a: f32| [(a.clamp(0.0, 1.0) * 255.0).round() as u8; 3];
            let stop = |s: &(f32, [u8; 3], f32)| (s.0, if mask { gray(s.2) } else { s.1 });
            let stops: Vec<_> = g.stops.iter().map(stop).collect();
            if translucent {
                linear_stops(&stops)
            } else {
                gradient_function(&stops)
            }
        };
        // The box it spreads over, its centre and half size.
        let [l, t, r, b] = g.tile;
        let half = (w * (1.0 - l - r) / 2.0, h * (1.0 - t - b) / 2.0);
        let center = (w * l + half.0, h * t + half.1);
        let (coords, to_space, radial) = match &g.shape {
            GradientShape::Linear { angle, scaled } => {
                // The unit square when scaled, else the box.
                let (gw, gh, stretch) = if *scaled {
                    (1.0, 1.0, [w, 0.0, 0.0, h, 0.0, 0.0])
                } else {
                    (w, h, pdf_out::canvas::IDENTITY)
                };
                let (sin, cos) = angle.to_radians().sin_cos();
                let half = (gw * cos.abs() + gh * sin.abs()) / 2.0;
                let (cx, cy) = (gw / 2.0, gh / 2.0);
                let coords = [
                    cx - half * cos,
                    cy - half * sin,
                    cx + half * cos,
                    cy + half * sin,
                ];
                (coords, concat(stretch, down), false)
            }
            GradientShape::Path { kind, .. } if half.0 > 0.0 && half.1 > 0.0 => {
                // A circle through the corners, always about the middle of
                // the box it spreads over; an ellipse follows its outline
                // (probe-gradients).
                let (rx, ry) = match kind.as_str() {
                    "circle" => (half.0.hypot(half.1), half.0.hypot(half.1)),
                    _ if space.round => half,
                    _ => return self.rect_gradient(g, bounds, from, space.matrix),
                };
                let unit = [rx, 0.0, 0.0, ry, center.0, center.1];
                ([0.0; 4], concat(unit, down), true)
            }
            GradientShape::Path { .. } => return None,
        };
        let write = |painter: &mut Self, mask: bool, matrix: [f32; 6]| -> Option<Ref> {
            let gradient = AxialGradient {
                coords,
                matrix,
                function: function(mask)?,
            };
            painter.doc.with_parts(|pdf, alloc| {
                if radial {
                    write_radial_pattern(pdf, alloc, &gradient)
                } else {
                    write_axial_pattern(pdf, alloc, &gradient)
                }
            })
        };
        let page = concat(concat(to_space, space.matrix), self.base);
        let pattern = write(self, false, page)?;
        if translucent {
            let outer = outer.unwrap_or(pdf_out::canvas::IDENTITY);
            let mask = write(self, true, concat(to_space, outer))?;
            // Wide enough for an outline or the overhang of letters.
            let [x, y, w, h] = turned_bounds(space.bounds, outer);
            let far = w + h + 100.0;
            let state = self
                .doc
                .soft_mask_pattern(mask, [x - far, y - far, x + w + far, y + h + far]);
            self.set_mask(state);
        }
        Some(self.name_pattern(pattern))
    }

    /// A gradient from a point out to the sides of `bounds` (`rect`, and
    /// `shape` on anything but an ellipse): an image at 96 dpi, as the
    /// export draws it.
    fn rect_gradient(
        &mut self,
        g: &Gradient,
        [x, y, w, h]: Bounds,
        from: [f32; 6],
        matrix: [f32; 6],
    ) -> Option<String> {
        const LONGEST: f32 = 2048.0;
        let GradientShape::Path { fill_to, .. } = &g.shape else {
            return None;
        };
        let scale = (96.0f32 / 72.0).min(LONGEST / w.max(h));
        let pixels = |v: f32| (v * scale).round().max(1.0) as usize;
        let (columns, rows) = (pixels(w), pixels(h));
        // Per axis, how far each pixel is from the focus, the middle of
        // `a:fillToRect`, to the side it faces.
        let reach = |n: usize, low: f32, high: f32, to: (f32, f32)| -> Vec<f32> {
            let focus = ((to.0 + 1.0 - to.1) / 2.0).clamp(0.0, 1.0);
            (0..n)
                .map(|i| {
                    let at = (i as f32 + 0.5) / n as f32;
                    let at = (at - low) / (1.0 - low - high).max(1e-6);
                    let side = if at < focus { focus } else { 1.0 - focus };
                    ((at - focus).abs() / side.max(1e-6)).min(1.0)
                })
                .collect()
        };
        let [l, t, r, b] = g.tile;
        let [fl, ft, fr, fb] = *fill_to;
        let across = reach(columns, l, r, (fl, fr));
        let along = reach(rows, t, b, (ft, fb));
        let translucent = g.stops.iter().any(|s| s.2 < 1.0);
        let stops: Vec<(f32, [u8; 3])> = g.stops.iter().map(|s| (s.0, s.1)).collect();
        let levels = |s: &(f32, [u8; 3], f32)| (s.0, [(s.2.clamp(0.0, 1.0) * 255.0) as u8; 3]);
        let levels: Vec<(f32, [u8; 3])> = g.stops.iter().map(levels).collect();
        let table = |stops: &[(f32, [u8; 3])]| -> Option<Vec<[u8; 3]>> {
            let function = if translucent {
                linear_stops(stops)
            } else {
                gradient_function(stops)
            };
            Some(function?.samples(256))
        };
        let (colors, alphas) = (table(&stops)?, table(&levels)?);
        let mut rgb = Vec::with_capacity(columns * rows * 3);
        let mut alpha = Vec::new();
        for v in &along {
            for u in &across {
                let at = (u.max(*v) * 255.0).round() as usize;
                rgb.extend_from_slice(&colors[at]);
                if translucent {
                    alpha.push(alphas[at][0]);
                }
            }
        }
        let place = concat(concat([1.0, 0.0, 0.0, 1.0, x, y], from), matrix);
        let place = concat(place, self.base);
        let alpha = translucent.then_some(&alpha[..]);
        let pattern = self.doc.with_parts(|pdf, alloc| {
            let image = write_rgb_image(pdf, alloc, (columns as u32, rows as u32), &rgb, alpha);
            write_image_tiling(pdf, alloc, image, (w, h), place)
        })?;
        Some(self.name_pattern(pattern))
    }

    /// Mask what is drawn until the state is restored with the graphics
    /// state `state`.
    pub(crate) fn set_mask(&mut self, state: Ref) {
        let name = format!("Gm{}", state.get());
        self.content.set_state(Name(name.as_bytes()));
        self.states.push((name, state));
    }

    /// Set `paint` as the fill of what comes next over the box `place`,
    /// which `matrix` puts on the page, while the page's own space is in
    /// force; false when it paints nothing.
    pub(crate) fn set_ink(
        &mut self,
        paint: Option<&Paint>,
        place: &Placement,
        matrix: [f32; 6],
    ) -> bool {
        let pattern = match paint {
            None => return false,
            Some(Paint::Solid { rgb, alpha }) => {
                if let Some(pct) = opacity(*alpha) {
                    self.content.set_fill_alpha(pct);
                }
                set_fill(&mut self.content, *rgb);
                return true;
            }
            // A silhouette is a solid.
            Some(_) if self.silhouette.is_some() => {
                set_fill(&mut self.content, [0, 0, 0]);
                return true;
            }
            Some(paint) => {
                let space = Space {
                    bounds: [0.0, 0.0, place.w as f32, place.h as f32],
                    matrix,
                    round: false,
                };
                self.ink_pattern(paint, space, Some(matrix))
            }
        };
        let Some(name) = pattern else {
            return false;
        };
        self.content
            .set_fill_color_space(ColorSpaceOperand::Pattern);
        self.content.set_fill_pattern([], Name(name.as_bytes()));
        true
    }

    /// Set `stroke` as the outline of what comes next.
    pub(crate) fn set_line(&mut self, stroke: &Stroke) {
        let c = &mut self.content;
        let w = stroke.width.max(0.0);
        if let Some(pct) = opacity(stroke.alpha) {
            c.set_stroke_alpha(pct);
        }
        set_stroke(c, stroke.rgb);
        c.set_line_width(w);
        c.set_line_cap(match stroke.cap {
            LineCap::Flat => LineCapStyle::ButtCap,
            LineCap::Round => LineCapStyle::RoundCap,
            LineCap::Square => LineCapStyle::ProjectingSquareCap,
        });
        match stroke.join {
            LineJoin::Round => {
                c.set_line_join(LineJoinStyle::RoundJoin);
            }
            LineJoin::Bevel => {
                c.set_line_join(LineJoinStyle::BevelJoin);
            }
            LineJoin::Miter(limit) => {
                c.set_line_join(LineJoinStyle::MiterJoin);
                c.set_miter_limit(limit.filter(|l| *l >= 1.0).unwrap_or(8.0));
            }
        }
        let dash = dash_array(&stroke.dash, w, stroke.cap);
        if !dash.is_empty() {
            c.set_dash_pattern(dash, 0.0);
        }
    }

    fn stroke(&mut self, eval: &EvaluatedShape, stroke: &Stroke, space: Space) {
        let any_strokable = eval.paths.iter().any(|p| p.stroke);
        let mut paths: Vec<Vec<ResolvedCommand>> = eval
            .paths
            .iter()
            .filter(|p| !any_strokable || p.stroke)
            .map(|p| p.commands.clone())
            .filter(|c| !c.is_empty())
            .collect();
        if paths.is_empty() {
            return;
        }
        let w = stroke.width.max(0.0);
        let mut heads = Vec::new();
        if let Some(end) = stroke.head.filter(|e| e.kind != EndKind::None)
            && let Some(first) = paths.first_mut()
            && let Some(head) = line_end(first, false, end, w)
        {
            heads.push(head);
        }
        if let Some(end) = stroke.tail.filter(|e| e.kind != EndKind::None)
            && let Some(last) = paths.last_mut()
            && let Some(tail) = line_end(last, true, end, w)
        {
            heads.push(tail);
        }

        self.content.save_state();
        self.set_line(stroke);
        // A gradient spreads over the box grown by half the line all round.
        let [x, y, bw, bh] = space.bounds;
        let grown = Space {
            bounds: [x - w / 2.0, y - w / 2.0, bw + w, bh + w],
            ..space
        };
        let ink = stroke.ink.as_ref().filter(|_| self.silhouette.is_none());
        if let Some(ink) = ink
            && let Some(name) = self.ink_pattern(ink, grown, None)
        {
            self.content.set_stroke_pattern(Name(name.as_bytes()));
        }
        let c = &mut self.content;
        for &(start, width) in bands(stroke.compound) {
            c.set_line_width(w * width);
            let aside = f64::from(w * (0.5 - start - width / 2.0));
            for path in &paths {
                if stroke.compound == Compound::Single {
                    emit(c, path);
                } else {
                    emit(c, &offset(path, aside));
                }
            }
            c.stroke();
        }
        c.restore_state();

        for head in heads {
            self.draw_head(&head, stroke);
        }
    }

    fn draw_head(&mut self, head: &Head, stroke: &Stroke) {
        let c = &mut self.content;
        let at = |along: f32, across: f32| {
            (
                head.tip.0 - head.dir.0 * along - head.dir.1 * across,
                head.tip.1 - head.dir.1 * along + head.dir.0 * across,
            )
        };
        let (len, half) = (head.length, head.width / 2.0);
        c.save_state();
        if let Some(pct) = opacity(stroke.alpha) {
            c.set_fill_alpha(pct);
            c.set_stroke_alpha(pct);
        }
        set_fill(c, stroke.rgb);
        set_stroke(c, stroke.rgb);
        let polygon = |c: &mut Content, points: &[(f32, f32)]| {
            for (i, &(x, y)) in points.iter().enumerate() {
                if i == 0 {
                    c.move_to(x, y);
                } else {
                    c.line_to(x, y);
                }
            }
            c.close_path();
            c.fill_nonzero();
        };
        match head.kind {
            EndKind::Triangle => polygon(c, &[at(0.0, 0.0), at(len, half), at(len, -half)]),
            EndKind::Stealth => polygon(
                c,
                &[
                    at(0.0, 0.0),
                    at(len, half),
                    at(head.body, 0.0),
                    at(len, -half),
                ],
            ),
            EndKind::Diamond => polygon(
                c,
                &[
                    at(-len / 2.0, 0.0),
                    at(0.0, half),
                    at(len / 2.0, 0.0),
                    at(0.0, -half),
                ],
            ),
            EndKind::Oval => {
                // Four Béziers around the ellipse centred on the end.
                const K: f32 = 0.552_284_8;
                let (a, b) = (len / 2.0, half);
                let p = [at(a, 0.0), at(0.0, b), at(-a, 0.0), at(0.0, -b)];
                c.move_to(p[0].0, p[0].1);
                let ctrl = [
                    (at(a, K * b), at(K * a, b)),
                    (at(-K * a, b), at(-a, K * b)),
                    (at(-a, -K * b), at(-K * a, -b)),
                    (at(K * a, -b), at(a, -K * b)),
                ];
                for (i, (c1, c2)) in ctrl.iter().enumerate() {
                    let end = p[(i + 1) % 4];
                    c.cubic_to(c1.0, c1.1, c2.0, c2.1, end.0, end.1);
                }
                c.close_path();
                c.fill_nonzero();
            }
            EndKind::Arrow => {
                // Two wings stroked with the line, meeting in a miter whose
                // point is the end of the line.
                let w = stroke.width.max(0.0);
                let back = (len - w / 2.0).max(0.0);
                let wing = back.hypot(half);
                let inset = if half > 0.0 {
                    w / 2.0 * wing / half
                } else {
                    0.0
                };
                let a = at(inset + back, half);
                let t = at(inset, 0.0);
                let b = at(inset + back, -half);
                c.set_line_width(w);
                c.set_line_cap(LineCapStyle::RoundCap);
                c.set_line_join(LineJoinStyle::MiterJoin);
                c.set_miter_limit(100.0);
                c.move_to(a.0, a.1);
                c.line_to(t.0, t.1);
                c.line_to(b.0, b.1);
                c.stroke();
            }
            EndKind::None => {}
        }
        c.restore_state();
    }
}

fn set_fill(c: &mut Content, [r, g, b]: [u8; 3]) {
    c.set_fill_rgb(
        f32::from(r) / 255.0,
        f32::from(g) / 255.0,
        f32::from(b) / 255.0,
    );
}

fn set_stroke(c: &mut Content, [r, g, b]: [u8; 3]) {
    c.set_stroke_rgb(
        f32::from(r) / 255.0,
        f32::from(g) / 255.0,
        f32::from(b) / 255.0,
    );
}

/// The dash array in points: the lengths times the line width; with round
/// or square caps (which add half a width at each end of a dash) each dash
/// is a width shorter and each gap a width longer.
pub fn dash_array(dash: &[f32], width: f32, cap: LineCap) -> Vec<f32> {
    if dash.is_empty() || width <= 0.0 {
        return Vec::new();
    }
    let capped = cap != LineCap::Flat;
    let out: Vec<f32> = dash
        .iter()
        .enumerate()
        .map(|(i, &d)| {
            let on = i % 2 == 0;
            let units = match (capped, on) {
                (true, true) => (d - 1.0).max(0.0),
                (true, false) => d + 1.0,
                _ => d,
            };
            units * width
        })
        .collect();
    if out.iter().all(|&v| v <= 0.0) {
        return Vec::new();
    }
    out
}

/// A two-stop gradient: PowerPoint exports it sampled, mixing in light of
/// gamma 2.2 along GDI+'s bell shape, a Gaussian's integral with σ a quarter
/// of the way (probe-gradients, 0.3 levels off on average). More stops go
/// as linear ramps in sRGB.
pub fn gradient_function(stops: &[(f32, [u8; 3])]) -> Option<GradientFunction> {
    let [(p0, c0), (p1, c1)] = stops else {
        return linear_stops(stops);
    };
    const N: usize = 256;
    // The integral by the trapezoid rule, normalized to go from 0 to 1.
    let density = |i: usize| {
        let u = i as f32 / (N - 1) as f32;
        (-8.0 * (u - 0.5).powi(2)).exp()
    };
    let mut bell = vec![0.0f32; N];
    for i in 1..N {
        bell[i] = bell[i - 1] + (density(i - 1) + density(i)) / 2.0;
    }
    let whole = bell[N - 1];
    let light = |c: u8| (f32::from(c) / 255.0).powf(2.2);
    let samples = (0..N)
        .map(|i| {
            let t = i as f32 / (N - 1) as f32;
            let u = if p1 > p0 {
                ((t - p0) / (p1 - p0)).clamp(0.0, 1.0)
            } else if t < *p0 {
                0.0
            } else {
                1.0
            };
            let e = bell[(u * (N - 1) as f32).round() as usize] / whole;
            let mix = |k: usize| {
                let (a, b) = (light(c0[k]), light(c1[k]));
                ((a + (b - a) * e).max(0.0).powf(1.0 / 2.2) * 255.0).round() as u8
            };
            [mix(0), mix(1), mix(2)]
        })
        .collect();
    Some(GradientFunction::Samples(samples))
}

/// Linear ramps in sRGB between the stops: more than two of them, and any
/// with some transparency.
fn linear_stops(stops: &[(f32, [u8; 3])]) -> Option<GradientFunction> {
    let unit = |c: [u8; 3]| c.map(|v| f32::from(v) / 255.0);
    let stops: Vec<_> = stops.iter().map(|&(p, c)| (p, unit(c))).collect();
    (!stops.is_empty()).then_some(GradientFunction::Stops(stops))
}

/// The inverse of `m`; None when it flattens.
fn invert([a, b, c, d, e, f]: [f32; 6]) -> Option<[f32; 6]> {
    let det = a * d - b * c;
    if !det.is_finite() || det.abs() < 1e-9 {
        return None;
    }
    let [a, b, c, d] = [d / det, -b / det, -c / det, a / det];
    Some([a, b, c, d, -(e * a + f * c), -(e * b + f * d)])
}

/// The upright box around `bounds` as `m` places it.
fn turned_bounds([x, y, w, h]: Bounds, [a, b, c, d, e, f]: [f32; 6]) -> Bounds {
    let at = |x: f32, y: f32| (a * x + c * y + e, b * x + d * y + f);
    let corners = [at(x, y), at(x + w, y), at(x, y + h), at(x + w, y + h)];
    let low = |v: [f32; 4]| v.into_iter().fold(f32::INFINITY, f32::min);
    let high = |v: [f32; 4]| v.into_iter().fold(f32::NEG_INFINITY, f32::max);
    let (xs, ys) = (corners.map(|p| p.0), corners.map(|p| p.1));
    [low(xs), low(ys), high(xs) - low(xs), high(ys) - low(ys)]
}

/// The lines of a compound outline, from the left of its direction (the
/// outside of a preset shape): where each starts and how wide it is, of the
/// whole width.
fn bands(compound: Compound) -> &'static [(f32, f32)] {
    const SIXTH: f32 = 1.0 / 6.0;
    match compound {
        Compound::Single => &[(0.0, 1.0)],
        Compound::Double => &[(0.0, 2.0 * SIXTH), (4.0 * SIXTH, 2.0 * SIXTH)],
        Compound::ThickThin => &[(0.0, 0.6), (0.8, 0.2)],
        Compound::ThinThick => &[(0.0, 0.2), (0.4, 0.6)],
        Compound::Triple => &[
            (0.0, SIXTH),
            (2.0 * SIXTH, 2.0 * SIXTH),
            (5.0 * SIXTH, SIXTH),
        ],
    }
}

/// `path` moved `by` to its left, its curves as short lines.
fn offset(path: &[ResolvedCommand], by: f64) -> Vec<ResolvedCommand> {
    const STEPS: usize = 24;
    let mut out = Vec::new();
    let mut points: Vec<(f64, f64)> = Vec::new();
    let mut flush = |points: &mut Vec<(f64, f64)>, closed: bool| {
        points.dedup_by(|a, b| (a.0 - b.0).hypot(a.1 - b.1) < 1e-6);
        if closed && points.len() > 1 && {
            let (a, b) = (points[0], points[points.len() - 1]);
            (a.0 - b.0).hypot(a.1 - b.1) < 1e-6
        } {
            points.pop();
        }
        let n = points.len();
        if n > 1 {
            // The left normal of the side after point `i`.
            let normal = |i: usize| {
                let (a, b) = (points[i % n], points[(i + 1) % n]);
                let (dx, dy) = (b.0 - a.0, b.1 - a.1);
                let len = dx.hypot(dy);
                (-dy / len, dx / len)
            };
            let mut line = Vec::new();
            for (i, p) in points.iter().enumerate() {
                let before = (i > 0 || closed).then(|| normal((i + n - 1) % n));
                let after = (i + 1 < n || closed).then(|| normal(i));
                let (a, b) = match (before, after) {
                    (Some(a), Some(b)) => (a, b),
                    (Some(a), None) | (None, Some(a)) => (a, a),
                    (None, None) => continue,
                };
                let facing = 1.0 + a.0 * b.0 + a.1 * b.1;
                if facing > 0.05 {
                    let k = by / facing;
                    line.push((p.0 + (a.0 + b.0) * k, p.1 + (a.1 + b.1) * k));
                } else {
                    // Too sharp a turn to reach its corner.
                    line.push((p.0 + a.0 * by, p.1 + a.1 * by));
                    line.push((p.0 + b.0 * by, p.1 + b.1 * by));
                }
            }
            for (i, (x, y)) in line.into_iter().enumerate() {
                out.push(if i == 0 {
                    ResolvedCommand::MoveTo(x, y)
                } else {
                    ResolvedCommand::LineTo(x, y)
                });
            }
            if closed {
                out.push(ResolvedCommand::Close);
            }
        }
        points.clear();
    };
    for command in path {
        match *command {
            ResolvedCommand::MoveTo(x, y) => {
                flush(&mut points, false);
                points.push((x, y));
            }
            ResolvedCommand::LineTo(x, y) => points.push((x, y)),
            ResolvedCommand::CubicTo {
                x1,
                y1,
                x2,
                y2,
                x,
                y,
            } => {
                let Some(&(x0, y0)) = points.last() else {
                    continue;
                };
                for i in 1..=STEPS {
                    let t = i as f64 / STEPS as f64;
                    let s = 1.0 - t;
                    let k = [s * s * s, 3.0 * s * s * t, 3.0 * s * t * t, t * t * t];
                    points.push((
                        k[0] * x0 + k[1] * x1 + k[2] * x2 + k[3] * x,
                        k[0] * y0 + k[1] * y1 + k[2] * y2 + k[3] * y,
                    ));
                }
            }
            ResolvedCommand::Close => {
                let start = points.first().copied();
                flush(&mut points, true);
                points.extend(start);
            }
        }
    }
    flush(&mut points, false);
    out
}

/// An arrowhead at one end of a path, in the shape's own space.
#[derive(Clone, Debug, PartialEq)]
struct Head {
    kind: EndKind,
    tip: (f32, f32),
    /// Unit vector from the line towards the tip.
    dir: (f32, f32),
    length: f32,
    width: f32,
    /// How far behind the tip the line now stops.
    body: f32,
}

fn end_factor(size: EndSize) -> f32 {
    match size {
        EndSize::Small => 2.0,
        EndSize::Medium => 3.0,
        EndSize::Large => 5.0,
    }
}

/// The head at the start (`tail` false) or end of an open path, with the
/// path shortened to stop under it. None for a closed or degenerate path.
fn line_end(path: &mut [ResolvedCommand], tail: bool, end: LineEnd, width: f32) -> Option<Head> {
    if path.iter().any(|c| matches!(c, ResolvedCommand::Close)) {
        return None;
    }
    let point = |c: &ResolvedCommand| match *c {
        ResolvedCommand::MoveTo(x, y) | ResolvedCommand::LineTo(x, y) => Some((x, y)),
        ResolvedCommand::CubicTo { x, y, .. } => Some((x, y)),
        ResolvedCommand::Close => None,
    };
    // The end point and a point that gives the direction into it.
    let (index, tip, from) = if tail {
        let i = path.len().checked_sub(1)?;
        let tip = point(&path[i])?;
        let from = match path[i] {
            ResolvedCommand::CubicTo { x2, y2, x1, y1, .. } => {
                if (x2, y2) != tip {
                    (x2, y2)
                } else {
                    (x1, y1)
                }
            }
            _ => point(path.get(i.checked_sub(1)?)?)?,
        };
        (i, tip, from)
    } else {
        let tip = point(path.first()?)?;
        let from = match *path.get(1)? {
            ResolvedCommand::CubicTo { x1, y1, x2, y2, .. } => {
                if (x1, y1) != tip {
                    (x1, y1)
                } else {
                    (x2, y2)
                }
            }
            ref c => point(c)?,
        };
        (0, tip, from)
    };
    let (dx, dy) = (tip.0 - from.0, tip.1 - from.1);
    let len = dx.hypot(dy);
    if len.is_nan() || len <= 1e-6 {
        return None;
    }
    let dir = ((dx / len) as f32, (dy / len) as f32);
    let e = width.max(2.0);
    let length = end_factor(end.length) * e;
    let head_width = end_factor(end.width) * e;
    let body = match end.kind {
        EndKind::Triangle => (length - e / 2.0).max(0.0),
        // The notch, as far back as the export draws it for each length.
        EndKind::Stealth => {
            length
                * match end.length {
                    EndSize::Small => 0.5,
                    EndSize::Medium => 2.0 / 3.0,
                    EndSize::Large => 0.6,
                }
        }
        EndKind::Arrow => {
            let back = (length - width / 2.0).max(0.0);
            let half = head_width / 2.0;
            if half > 0.0 {
                width / 2.0 * back.hypot(half) / half
            } else {
                0.0
            }
        }
        EndKind::Diamond | EndKind::Oval | EndKind::None => 0.0,
    };
    let tip_f = (tip.0 as f32, tip.1 as f32);
    if body > 0.0 {
        let new = (
            f64::from(tip_f.0 - dir.0 * body),
            f64::from(tip_f.1 - dir.1 * body),
        );
        match &mut path[index] {
            ResolvedCommand::MoveTo(x, y) | ResolvedCommand::LineTo(x, y) => (*x, *y) = new,
            ResolvedCommand::CubicTo { x, y, .. } => (*x, *y) = new,
            ResolvedCommand::Close => {}
        }
    }
    Some(Head {
        kind: end.kind,
        tip: tip_f,
        dir,
        length,
        width: head_width,
        body,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn end(kind: EndKind, size: EndSize) -> LineEnd {
        LineEnd {
            kind,
            width: size,
            length: size,
        }
    }

    fn line() -> Vec<ResolvedCommand> {
        vec![
            ResolvedCommand::MoveTo(40.0, 460.0),
            ResolvedCommand::LineTo(280.0, 460.0),
        ]
    }

    #[test]
    fn arrowheads_as_exported() {
        // probe-shapes slide 2, a 2 pt line: the small triangle at the start
        // is 4 pt long, the large one at the end 10 pt; the line runs from
        // 43 to 271.
        let mut path = line();
        let head = line_end(
            &mut path,
            false,
            end(EndKind::Triangle, EndSize::Small),
            2.0,
        )
        .unwrap();
        let tail = line_end(&mut path, true, end(EndKind::Triangle, EndSize::Large), 2.0).unwrap();
        assert_eq!((head.length, head.width), (4.0, 4.0));
        assert_eq!((tail.length, tail.width), (10.0, 10.0));
        assert_eq!(path[0], ResolvedCommand::MoveTo(43.0, 460.0));
        assert_eq!(path[1], ResolvedCommand::LineTo(271.0, 460.0));
        assert_eq!(tail.dir, (1.0, 0.0));

        // 0.75 pt and 4.5 pt lines with a medium triangle: 6 and 13.5 long.
        let mut thin = line();
        let t = line_end(
            &mut thin,
            true,
            end(EndKind::Triangle, EndSize::Medium),
            0.75,
        )
        .unwrap();
        assert_eq!(t.length, 6.0);
        assert_eq!(thin[1], ResolvedCommand::LineTo(275.0, 460.0));
        let mut thick = line();
        let t = line_end(
            &mut thick,
            true,
            end(EndKind::Triangle, EndSize::Medium),
            4.5,
        )
        .unwrap();
        assert_eq!(t.length, 13.5);
        assert_eq!(thick[1], ResolvedCommand::LineTo(268.75, 460.0));

        // The open arrow, large on a 2 pt line: the line stops at 277.94.
        let mut open = line();
        let t = line_end(&mut open, true, end(EndKind::Arrow, EndSize::Large), 2.0).unwrap();
        assert!((280.0 - t.body - 277.94).abs() < 0.01, "{}", t.body);
        // Diamonds and ovals sit on the end without shortening the line.
        let mut d = line();
        line_end(&mut d, true, end(EndKind::Diamond, EndSize::Large), 2.0).unwrap();
        assert_eq!(d, line());
        // Closed paths take no heads.
        let mut closed = line();
        closed.push(ResolvedCommand::Close);
        assert!(
            line_end(
                &mut closed,
                true,
                end(EndKind::Triangle, EndSize::Large),
                2.0
            )
            .is_none()
        );
    }

    #[test]
    fn dashes_as_exported() {
        // 3 pt lines: dot with square caps, dash and long dash dot.
        assert_eq!(dash_array(&[1.0, 3.0], 3.0, LineCap::Square), [0.0, 12.0]);
        assert_eq!(dash_array(&[4.0, 3.0], 3.0, LineCap::Flat), [12.0, 9.0]);
        assert_eq!(
            dash_array(&[8.0, 3.0, 1.0, 3.0], 3.0, LineCap::Flat),
            [24.0, 9.0, 3.0, 9.0]
        );
        assert!(dash_array(&[], 3.0, LineCap::Flat).is_empty());
        assert!(dash_array(&[0.0, 0.0], 3.0, LineCap::Flat).is_empty());
    }

    #[test]
    fn two_stop_gradient_samples() {
        // The export's samples of 4472C4 to white at 1/8, 1/4 and 1/2.
        let Some(GradientFunction::Samples(s)) =
            gradient_function(&[(0.0, [0x44, 0x72, 0xC4]), (1.0, [255; 3])])
        else {
            panic!("not sampled")
        };
        let at = |t: f32| s[(t * 255.0).round() as usize];
        let near = |a: [u8; 3], b: [u8; 3]| a.iter().zip(b).all(|(&x, y)| x.abs_diff(y) <= 4);
        assert!(near(at(0.125), [89, 125, 199]), "{:?}", at(0.125));
        assert!(near(at(0.25), [120, 145, 206]), "{:?}", at(0.25));
        assert!(near(at(0.5), [191, 200, 228]), "{:?}", at(0.5));
        assert_eq!(s[0], [0x44, 0x72, 0xC4]);
        assert_eq!(s[255], [255; 3]);
        assert!(matches!(
            gradient_function(&[(0.0, [0; 3]), (0.5, [9; 3]), (1.0, [255; 3])]),
            Some(GradientFunction::Stops(_))
        ));
        assert!(gradient_function(&[]).is_none());
    }

    #[test]
    fn compound_lines_run_beside_the_path() {
        use ResolvedCommand::{Close, LineTo, MoveTo};
        // Clockwise from the top left (y up): the left is the outside.
        let square = [
            MoveTo(0.0, 10.0),
            LineTo(10.0, 10.0),
            LineTo(10.0, 0.0),
            LineTo(0.0, 0.0),
            Close,
        ];
        let out = offset(&square, 1.0);
        assert!(
            matches!(out[0], MoveTo(x, y) if (x + 1.0).abs() < 1e-9 && (y - 11.0).abs() < 1e-9)
        );
        assert!(
            matches!(out[2], LineTo(x, y) if (x - 11.0).abs() < 1e-9 && (y + 1.0).abs() < 1e-9)
        );
        assert_eq!(out.len(), 5);
        assert!(offset(&[MoveTo(1.0, 1.0), Close], 1.0).is_empty());
    }

    #[test]
    fn inverse_of_a_turn() {
        let m = [0.0, 2.0, -2.0, 0.0, 5.0, 7.0];
        let back = concat(m, invert(m).unwrap());
        let off = back.iter().zip(pdf_out::canvas::IDENTITY);
        assert!(off.map(|(a, b)| (a - b).abs()).fold(0.0, f32::max) < 1e-5);
        assert!(invert([0.0; 6]).is_none());
    }
}
