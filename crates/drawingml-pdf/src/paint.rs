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
use drawingml::props::{EndKind, EndSize, GradientShape, LineCap, LineEnd, LineJoin};
use drawingml::shape_path::evaluate_shape_geometry;
use drawingml::{ImageEmbedder, Picture, ShapeGeometry, draw_image};
use pdf_out::canvas::{Content, concat};
use pdf_out::document::DocumentWriter;
use pdf_out::shading::{AxialGradient, GradientFunction, write_axial_pattern};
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
    Gradient {
        /// Sorted by position.
        stops: Vec<(f32, [u8; 3])>,
        shape: GradientShape,
    },
    Picture(Box<Picture>),
    /// A preset pattern's 8 x 8 cells, RGB, rows top down.
    Pattern(Vec<u8>),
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
        self.content.save_state();
        self.content.transform(matrix);
        if let Some(fill) = fill {
            self.fill(&eval, shape.preset.as_deref(), fill, place, matrix);
            self.draw_inner(matrix);
        }
        if let Some(stroke) = stroke.filter(|_| !self.fill_only) {
            self.stroke(&eval, stroke);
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
        self.content.save_state();
        self.content.transform(matrix);
        if let Some(fill) = fill {
            self.fill(&eval, None, fill, place, matrix);
        }
        if let Some(stroke) = stroke {
            self.stroke(&eval, stroke);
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
            self.content.save_state();
            self.content.transform([
                1.0,
                0.0,
                0.0,
                1.0,
                -(grow / 2.0) as f32,
                -(grow / 2.0) as f32,
            ]);
            self.stroke(&outline, stroke);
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
        self.stroke(&line, stroke);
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
    fn preset_pattern(&mut self, cells: &[u8], h: f64, matrix: [f32; 6]) -> Option<String> {
        // Two pixels a cell over a 16-unit tile, as the export writes them.
        let doubled: Vec<u8> = cells
            .chunks(8 * 3)
            .flat_map(|row| {
                let wide: Vec<u8> = row.chunks(3).flat_map(|px| [px, px].concat()).collect();
                [wide.clone(), wide].concat()
            })
            .collect();
        let unit = pattern::CELL / 2.0;
        let side = f64::from(pattern::CELL) * 8.0;
        let page = self.page_height;
        // The box's top-left corner, (0, h) in its own space.
        let [_, _, c, d, e, f] = matrix.map(f64::from);
        let (x, y) = (c * h + e, d * h + f);
        let snap = |v: f64| (v / side + 1e-6).floor() * side;
        let (left, top) = (snap(x), page - snap(page - y));
        let pattern = self.doc.with_parts(|pdf, alloc| {
            let image = write_rgb_image(pdf, alloc, 16, 16, &doubled);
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
        matrix: [f32; 6],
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
            Paint::Gradient { .. } | Paint::Pattern(_) if self.silhouette.is_some() => &opaque,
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
            Paint::Gradient { stops, shape } => {
                if let Some(pattern) = self.gradient(stops, shape, place, matrix) {
                    self.fill_with_pattern(eval, &pattern);
                }
            }
            Paint::Picture(picture) => self.draw_picture(eval, false, picture, place),
            Paint::Pattern(cells) => {
                if let Some(pattern) = self.preset_pattern(cells, place.h, matrix) {
                    self.fill_with_pattern(eval, &pattern);
                }
            }
        }
    }

    /// A gradient pattern over the shape's box; its name on this page.
    fn gradient(
        &mut self,
        stops: &[(f32, [u8; 3])],
        shape: &GradientShape,
        place: &Placement,
        matrix: [f32; 6],
    ) -> Option<String> {
        let (w, h) = (place.w as f32, place.h as f32);
        let function = gradient_function(stops)?;
        let (angle, scaled) = match shape {
            GradientShape::Linear { angle, scaled } => (*angle, *scaled),
            // ponytail: path gradients (circle, rect, shape) drawn linear
            // top to bottom until measured.
            GradientShape::Path { .. } => (90.0, false),
        };
        // The gradient's own space is y down: the unit square when scaled,
        // else the box.
        let (gw, gh, to_box) = if scaled {
            (1.0, 1.0, [w, 0.0, 0.0, -h, 0.0, h])
        } else {
            (w, h, [1.0, 0.0, 0.0, -1.0, 0.0, h])
        };
        if gw <= 0.0 || gh <= 0.0 {
            return None;
        }
        let (sin, cos) = angle.to_radians().sin_cos();
        let half = (gw * cos.abs() + gh * sin.abs()) / 2.0;
        let (cx, cy) = (gw / 2.0, gh / 2.0);
        let gradient = AxialGradient {
            coords: [
                cx - half * cos,
                cy - half * sin,
                cx + half * cos,
                cy + half * sin,
            ],
            matrix: concat(concat(to_box, matrix), self.base),
            function,
        };
        let pattern = self
            .doc
            .with_parts(|pdf, alloc| write_axial_pattern(pdf, alloc, &gradient))?;
        Some(self.name_pattern(pattern))
    }

    /// Set `paint` as the fill of what comes next over the box `place`,
    /// which `matrix` puts on the page; false when it paints nothing.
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
            Some(Paint::Gradient { stops, shape }) => self.gradient(stops, shape, place, matrix),
            Some(Paint::Pattern(cells)) => self.preset_pattern(cells, place.h, matrix),
            Some(Paint::Picture(_)) => None,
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

    fn stroke(&mut self, eval: &EvaluatedShape, stroke: &Stroke) {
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
        let c = &mut self.content;
        for path in &paths {
            emit(c, path);
        }
        c.stroke();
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

/// A two-stop gradient: PowerPoint exports it sampled, mixing in linear
/// light along `(1 − cos πt) / 2` (probe-shapes, slide 1). More stops go
/// as linear ramps in sRGB.
pub fn gradient_function(stops: &[(f32, [u8; 3])]) -> Option<GradientFunction> {
    let unit = |c: [u8; 3]| c.map(|v| f32::from(v) / 255.0);
    match stops {
        [] => None,
        [(_, c)] => Some(GradientFunction::Stops(vec![(0.0, unit(*c))])),
        [(p0, c0), (p1, c1)] => {
            const N: usize = 256;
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
                    let e = (1.0 - (std::f32::consts::PI * u).cos()) / 2.0;
                    let mut out = [0u8; 3];
                    for k in 0..3 {
                        let a = srgb_to_linear(c0[k]);
                        let b = srgb_to_linear(c1[k]);
                        out[k] = linear_to_srgb(a + (b - a) * e);
                    }
                    out
                })
                .collect();
            Some(GradientFunction::Samples(samples))
        }
        many => Some(GradientFunction::Stops(
            many.iter().map(|&(p, c)| (p, unit(c))).collect(),
        )),
    }
}

fn srgb_to_linear(c: u8) -> f32 {
    let s = f32::from(c) / 255.0;
    if s <= 0.04045 {
        s / 12.92
    } else {
        ((s + 0.055) / 1.055).powf(2.4)
    }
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
}
