//! Shadows and glows (`a:outerShdw`, `a:glow`) as PowerPoint's PDF export
//! draws them (docs/MEASUREMENTS.md, "Sombra e brilho"):
//!
//! - they lie under what casts them, the shadow below the glow, and take its
//!   opacity; a shadow is cast by the shape with its glow;
//! - the blur is a Gaussian of a third of `blurRad`; a glow is the shape
//!   grown by half of `rad` and blurred by the other half;
//! - a blurred one is a picture of one colour with a soft mask, its
//!   resolution 200 ppi divided by [`divisor`]; a sharp shadow is a path.
//!
//! What casts them is drawn once more by the same code into a recorded
//! content stream, whose fills, outlines, glyphs and pictures become the
//! silhouette rasterised here.

use std::collections::HashMap;

use drawingml::props::OuterShadow;
use pdf_out::canvas::{Content, IDENTITY, Rec, RecPaint, RecText, TjItem, concat, translate};
use pdf_out::display::{self, Matrix, Segment, TextMode};
use pdf_writer::{Filter, Name, Pdf, Ref};
use tiny_skia::{FillRule, Mask, Path, PathBuilder, Pixmap, PixmapPaint, Transform};

use crate::paint::Painter;
use crate::place::Placement;
use crate::text::Fonts;

/// The finest resolution of a blurred effect, pixels per point.
const FINEST: f64 = 200.0 / 72.0;
/// How many pixels short of its shape a silhouette ends (0.3 to 0.5 over 68
/// radii and every resolution).
const SHORT: f64 = 0.4;
/// The most pixels one effect takes; a larger one is drawn coarser.
const MAX_PIXELS: f64 = 4.0e6;

/// A colour, its opacity and the geometry of a shadow.
#[derive(Clone, Debug)]
pub struct Shadow {
    pub rgb: [u8; 3],
    pub alpha: f32,
    pub shape: OuterShadow,
}

#[derive(Clone, Debug)]
pub struct Glow {
    pub rgb: [u8; 3],
    pub alpha: f32,
    /// In points.
    pub radius: f64,
}

/// A shape's resolved effects.
#[derive(Clone, Debug, Default)]
pub struct Effects {
    pub shadow: Option<Shadow>,
    pub glow: Option<Glow>,
}

impl Effects {
    pub fn is_empty(&self) -> bool {
        self.shadow.is_none() && self.glow.is_none()
    }

    /// The effects a shape's text takes: PowerPoint gives it no glow.
    pub fn of_text(&self) -> Self {
        Self {
            shadow: self.shadow.clone(),
            glow: None,
        }
    }
}

/// How opaque a picture is, as [`drawingml::opacity_mask`]
/// gives it; None for an opaque one.
pub(crate) type Opacity = Option<(u32, u32, Vec<u8>)>;

/// By how much the export divides 200 ppi for a blur of `blur` points: the
/// blur takes at most 8 pixels (exact for 44 radii from 0.5 to 100 pt).
fn divisor(blur: f64) -> f64 {
    (blur * FINEST / 8.0).ceil().max(1.0)
}

impl Painter<'_> {
    /// Draw the shadow and glow of what `draw` draws, whose box is `place`.
    /// `draw` paints a silhouette that does not reach the page; the caller
    /// draws the thing itself afterwards.
    pub fn effects(
        &mut self,
        effects: &Effects,
        place: &Placement,
        fonts: &Fonts,
        draw: impl FnOnce(&mut Self),
    ) {
        if effects.is_empty() || !place.is_drawable() || self.silhouette.is_some() {
            return;
        }
        let page = std::mem::replace(&mut self.content, Content::recorded());
        self.silhouette = Some(Vec::new());
        draw(self);
        let mut content = std::mem::replace(&mut self.content, page);
        let pictures = self.silhouette.take().unwrap_or_default();
        let mut reader = Reader {
            pieces: Vec::new(),
            pictures: &pictures,
            fonts,
            pens: HashMap::new(),
        };
        reader.read(&content.take_recording(), IDENTITY, &[]);
        let pieces = reader.pieces;
        if pieces.is_empty() {
            return;
        }
        if let Some(shadow) = &effects.shadow {
            self.shadow(shadow, effects.glow.as_ref(), place, &pieces);
        }
        if let Some(glow) = &effects.glow {
            let blur = glow.radius / 2.0;
            let resolution = self.resolution(divisor(blur * self.scale));
            let raster = Raster::new(&pieces, IDENTITY, glow.radius, resolution);
            if let Some(mut raster) = raster {
                raster.glow(glow.radius);
                self.put(&raster, glow.rgb, glow.alpha);
            }
        }
    }

    fn shadow(
        &mut self,
        shadow: &Shadow,
        glow: Option<&Glow>,
        place: &Placement,
        pieces: &[Piece],
    ) {
        let matrix = shadow_matrix(&shadow.shape, place, self.page_height);
        if !matrix.iter().all(|v| v.is_finite()) || shadow.alpha <= 0.0 {
            return;
        }
        let blur = shadow.shape.blur;
        // Where a sharp shadow's pieces overlap, one opacity would show
        // twice: those are drawn as a picture too.
        let plain = blur <= 0.0
            && glow.is_none()
            && pieces.iter().all(|p| p.clips.is_empty())
            && pieces.iter().all(|p| matches!(p.ink, Ink::Path(..)))
            && (pieces.len() == 1 || pieces.iter().all(|p| p.alpha * shadow.alpha >= 1.0));
        if plain {
            self.sharp(shadow, matrix, pieces);
            return;
        }
        let (radius, coarse) = match glow {
            Some(g) => (
                g.radius,
                (divisor(g.radius / 2.0 * self.scale) / 2.0).ceil(),
            ),
            None => (0.0, 1.0),
        };
        let resolution = self.resolution(divisor(blur * self.scale).max(coarse));
        let raster = Raster::new(pieces, matrix, blur + radius, resolution);
        let Some(mut raster) = raster else {
            return;
        };
        if let Some(glow) = glow {
            let shape = raster.alpha.clone();
            raster.glow(radius);
            for (g, s) in raster.alpha.iter_mut().zip(&shape) {
                *g = s + *g * glow.alpha * (1.0 - s);
            }
        }
        raster.blur(blur);
        self.put(&raster, shadow.rgb, shadow.alpha);
    }

    /// 200 ppi on paper divided by `divisor`, in pixels per unit.
    fn resolution(&self, divisor: f64) -> f64 {
        FINEST * self.scale / divisor
    }

    /// A shadow without blur, as paths.
    fn sharp(&mut self, shadow: &Shadow, matrix: Matrix, pieces: &[Piece]) {
        let c = &mut self.content;
        for piece in pieces {
            let Ink::Path(path, rule) = &piece.ink else {
                continue;
            };
            c.save_state();
            let pct = (piece.alpha * shadow.alpha * 100.0).round() as u8;
            if pct < 100 {
                c.set_fill_alpha(pct);
            }
            let [r, g, b] = shadow.rgb.map(|v| f32::from(v) / 255.0);
            c.set_fill_rgb(r, g, b);
            c.transform(matrix);
            emit(c, path);
            match rule {
                FillRule::Winding => c.fill_nonzero(),
                FillRule::EvenOdd => c.fill_even_odd(),
            };
            c.restore_state();
        }
    }

    /// Draw a raster in one colour.
    fn put(&mut self, raster: &Raster, rgb: [u8; 3], alpha: f32) {
        let mask: Vec<u8> = raster
            .alpha
            .iter()
            .map(|a| (a * alpha * 255.0).round().clamp(0.0, 255.0) as u8)
            .collect();
        if mask.iter().all(|&a| a == 0) {
            return;
        }
        let (w, h) = (raster.w as u32, raster.h as u32);
        let image = self
            .doc
            .with_parts(|pdf, alloc| write_masked(pdf, alloc, w, h, rgb, &mask));
        let name = self.images.name(image);
        let side = 1.0 / raster.scale;
        self.content.save_state();
        self.content.transform([
            (raster.w as f64 * side) as f32,
            0.0,
            0.0,
            (raster.h as f64 * side) as f32,
            raster.x as f32,
            raster.y as f32,
        ]);
        self.content.x_object(Name(name.as_bytes()));
        self.content.restore_state();
    }
}

/// An image of one colour with a soft mask (a byte a pixel, rows top down).
fn write_masked(
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    w: u32,
    h: u32,
    rgb: [u8; 3],
    mask: &[u8],
) -> Ref {
    let (image, soft) = (alloc(), alloc());
    let deflate = |bytes: &[u8]| miniz_oxide::deflate::compress_to_vec_zlib(bytes, 6);
    let (colour, opacity) = (deflate(&rgb.repeat(mask.len())), deflate(mask));
    let mut x = pdf.image_xobject(image, &colour);
    x.filter(Filter::FlateDecode);
    x.width(w as i32).height(h as i32).bits_per_component(8);
    x.color_space().device_rgb();
    x.s_mask(soft);
    drop(x);
    let mut x = pdf.image_xobject(soft, &opacity);
    x.filter(Filter::FlateDecode);
    x.width(w as i32).height(h as i32).bits_per_component(8);
    x.color_space().device_gray();
    image
}

/// Where a shadow puts each point of the page (y up): scaled and skewed
/// about its alignment point, then offset, in the shape's own box with
/// `rotWithShape`, else in the box around the turned shape.
fn shadow_matrix(s: &OuterShadow, place: &Placement, page_height: f64) -> Matrix {
    let own = place.matrix(page_height);
    let (w, h, frame) = if s.with_shape {
        (place.w, place.h, own)
    } else {
        let corner = |x: f64, y: f64| {
            let [a, b, c, d, e, f] = own.map(f64::from);
            (a * x + c * y + e, b * x + d * y + f)
        };
        let corners = [
            corner(0.0, 0.0),
            corner(place.w, 0.0),
            corner(0.0, place.h),
            corner(place.w, place.h),
        ];
        let (mut lo, mut hi) = (corners[0], corners[0]);
        for (x, y) in corners {
            lo = (lo.0.min(x), lo.1.min(y));
            hi = (hi.0.max(x), hi.1.max(y));
        }
        (
            hi.0 - lo.0,
            hi.1 - lo.1,
            translate(lo.0 as f32, lo.1 as f32),
        )
    };
    let (px, py) = ((s.align.0 * w) as f32, ((1.0 - s.align.1) * h) as f32);
    let (sin, cos) = s.direction.to_radians().sin_cos();
    let warp = [
        s.scale.0 as f32,
        -s.skew.1.to_radians().tan() as f32,
        -s.skew.0.to_radians().tan() as f32,
        s.scale.1 as f32,
        0.0,
        0.0,
    ];
    let offset = translate(
        px + (s.distance * cos) as f32,
        py - (s.distance * sin) as f32,
    );
    let local = concat(concat(translate(-px, -py), warp), offset);
    concat(concat(invert(frame), local), frame)
}

/// The inverse of a placement's matrix (a rotation with flips, so never
/// singular).
fn invert([a, b, c, d, e, f]: Matrix) -> Matrix {
    let det = a * d - b * c;
    let [a, b, c, d] = [d / det, -b / det, -c / det, a / det];
    [a, b, c, d, -(e * a + f * c), -(e * b + f * d)]
}

// ------------------------------------------------------------ silhouette

/// Something opaque, in the painter's space.
struct Piece {
    ink: Ink,
    alpha: f32,
    clips: Vec<(Path, FillRule)>,
}

enum Ink {
    Path(Path, FillRule),
    /// A picture's opacity and the matrix of its unit square.
    Picture(Pixmap, Matrix),
}

fn skia([a, b, c, d, e, f]: Matrix) -> Transform {
    Transform::from_row(a, b, c, d, e, f)
}

fn rule(r: display::FillRule) -> FillRule {
    match r {
        display::FillRule::NonZero => FillRule::Winding,
        display::FillRule::EvenOdd => FillRule::EvenOdd,
    }
}

fn build(path: &display::Path) -> Option<Path> {
    let mut b = PathBuilder::new();
    for s in &path.0 {
        match *s {
            Segment::MoveTo(x, y) => b.move_to(x, y),
            Segment::LineTo(x, y) => b.line_to(x, y),
            Segment::CubicTo(x1, y1, x2, y2, x, y) => b.cubic_to(x1, y1, x2, y2, x, y),
            Segment::Rect(x, y, w, h) => {
                b.move_to(x, y);
                b.line_to(x + w, y);
                b.line_to(x + w, y + h);
                b.line_to(x, y + h);
                b.close();
            }
            Segment::Close => b.close(),
        }
    }
    b.finish()
}

fn emit(c: &mut Content, path: &Path) {
    let mut last = (0.0, 0.0);
    for s in path.segments() {
        use tiny_skia::PathSegment as S;
        match s {
            S::MoveTo(p) => {
                c.move_to(p.x, p.y);
                last = (p.x, p.y);
            }
            S::LineTo(p) => {
                c.line_to(p.x, p.y);
                last = (p.x, p.y);
            }
            S::QuadTo(q, p) => {
                let third = |a: f32, b: f32| a + (b - a) * 2.0 / 3.0;
                c.cubic_to(
                    third(last.0, q.x),
                    third(last.1, q.y),
                    third(p.x, q.x),
                    third(p.y, q.y),
                    p.x,
                    p.y,
                );
                last = (p.x, p.y);
            }
            S::CubicTo(a, b, p) => {
                c.cubic_to(a.x, a.y, b.x, b.y, p.x, p.y);
                last = (p.x, p.y);
            }
            S::Close => {
                c.close_path();
            }
        }
    }
}

/// How much finer than a point curves are flattened when outlined.
const STROKE_DETAIL: f32 = 4.0;

fn outline(path: &Path, style: &display::StrokeStyle) -> Option<Path> {
    let stroke = tiny_skia::Stroke {
        width: style.width,
        miter_limit: style.miter_limit,
        line_cap: match style.cap {
            display::LineCap::Butt => tiny_skia::LineCap::Butt,
            display::LineCap::Round => tiny_skia::LineCap::Round,
            display::LineCap::Square => tiny_skia::LineCap::Square,
        },
        line_join: match style.join {
            display::LineJoin::Miter => tiny_skia::LineJoin::Miter,
            display::LineJoin::Round => tiny_skia::LineJoin::Round,
            display::LineJoin::Bevel => tiny_skia::LineJoin::Bevel,
        },
        dash: None,
    };
    let mut dash = style.dash.clone();
    if dash.len() % 2 == 1 {
        dash.extend_from_within(..);
    }
    let dashed = tiny_skia::StrokeDash::new(dash, style.dash_phase)
        .and_then(|d| path.dash(&d, STROKE_DETAIL));
    dashed
        .as_ref()
        .unwrap_or(path)
        .stroke(&stroke, STROKE_DETAIL)
}

/// Turns recorded items into pieces.
struct Reader<'a> {
    pieces: Vec<Piece>,
    pictures: &'a [Opacity],
    fonts: &'a Fonts,
    /// Where each text object's last show left the pen.
    pens: HashMap<u32, Matrix>,
}

impl Reader<'_> {
    fn read(&mut self, items: &[Rec], mut ctm: Matrix, clips: &[(Path, FillRule)]) {
        let mut clips = clips.to_vec();
        for item in items {
            match item {
                Rec::Group(items) => self.read(items, ctm, &clips),
                Rec::Transform(m) => ctm = concat(*m, ctm),
                Rec::Clip { path, fill_rule } => {
                    // An empty clip hides everything, which nothing drawn
                    // here asks for.
                    if let Some(p) = build(path).and_then(|p| p.transform(skia(ctm))) {
                        clips.push((p, rule(*fill_rule)));
                    }
                }
                Rec::Fill {
                    path,
                    fill_rule,
                    paint,
                } => {
                    self.path(build(path), rule(*fill_rule), alpha(paint), ctm, &clips);
                }
                Rec::Stroke { path, paint, style } => {
                    let line = build(path).and_then(|p| outline(&p, style));
                    self.path(line, FillRule::Winding, alpha(paint), ctm, &clips);
                }
                Rec::Text(run) => self.text(run, ctm, &clips),
                Rec::XObject(name) => self.picture(name, ctm, &clips),
            }
        }
    }

    fn path(
        &mut self,
        path: Option<Path>,
        rule: FillRule,
        alpha: f32,
        ctm: Matrix,
        clips: &[(Path, FillRule)],
    ) {
        if let Some(path) = path.and_then(|p| p.transform(skia(ctm)))
            && alpha > 0.0
        {
            self.pieces.push(Piece {
                ink: Ink::Path(path, rule),
                alpha,
                clips: clips.to_vec(),
            });
        }
    }

    /// A picture drawn as `silhouette_picture` names it.
    fn picture(&mut self, name: &str, ctm: Matrix, clips: &[(Path, FillRule)]) {
        let Some(opacity) = name
            .strip_prefix(PICTURE_PREFIX)
            .and_then(|n| n.parse::<usize>().ok())
            .and_then(|n| self.pictures.get(n))
        else {
            return;
        };
        match opacity {
            None => {
                let unit = display::Path(vec![Segment::Rect(0.0, 0.0, 1.0, 1.0)]);
                self.path(build(&unit), FillRule::Winding, 1.0, ctm, clips);
            }
            Some((w, h, alpha)) => {
                let Some(mut pixels) = Pixmap::new(*w, *h) else {
                    return;
                };
                for (p, a) in pixels.data_mut().chunks_mut(4).zip(alpha) {
                    p[3] = *a;
                }
                self.pieces.push(Piece {
                    ink: Ink::Picture(pixels, ctm),
                    alpha: 1.0,
                    clips: clips.to_vec(),
                });
            }
        }
    }

    fn text(&mut self, run: &RecText, ctm: Matrix, clips: &[(Path, FillRule)]) {
        let start = match self.pens.get(&run.text_object) {
            Some(&pen) if run.continues => pen,
            _ => run.matrix,
        };
        let mut x = 0.0;
        let mut glyphs = PathBuilder::new();
        self.fonts.with_face(&run.font, |entry, face| {
            let unit = run.size / f32::from(face.units_per_em()).max(1.0);
            for item in &run.items {
                match item {
                    TjItem::Adjust(a) => x -= a / 1000.0 * run.size * run.horizontal_scaling,
                    TjItem::Text(codes) => {
                        for &code in codes.as_chunks::<2>().0 {
                            let code = u16::from_be_bytes(code);
                            let Some(glyph) = entry.code_glyphs.get(&code) else {
                                continue;
                            };
                            let mut pen = GlyphPen(PathBuilder::new());
                            face.outline_glyph(ttf_parser::GlyphId(glyph.gid), &mut pen);
                            let at = Transform::from_row(
                                unit * run.horizontal_scaling,
                                0.0,
                                0.0,
                                unit,
                                x,
                                0.0,
                            );
                            if let Some(p) = pen.0.finish().and_then(|p| p.transform(at)) {
                                glyphs.push_path(&p);
                            }
                            x += (glyph.width_1000 / 1000.0 * run.size + run.char_spacing)
                                * run.horizontal_scaling;
                        }
                    }
                }
            }
        });
        self.pens
            .insert(run.text_object, concat(translate(x, 0.0), start));
        let Some(glyphs) = glyphs.finish().and_then(|p| p.transform(skia(start))) else {
            return;
        };
        if matches!(run.mode, TextMode::Stroke | TextMode::FillStroke) {
            let style = tiny_skia::Stroke {
                width: run.stroke.1,
                ..Default::default()
            };
            let line = glyphs.stroke(&style, STROKE_DETAIL);
            self.path(line, FillRule::Winding, alpha(&run.stroke.0), ctm, clips);
        }
        if matches!(run.mode, TextMode::Fill | TextMode::FillStroke) {
            let ink = alpha(&run.fill);
            self.path(Some(glyphs), FillRule::Winding, ink, ctm, clips);
        }
    }
}

fn alpha(paint: &RecPaint) -> f32 {
    match paint {
        RecPaint::Solid(p) => p.alpha,
        RecPaint::Pattern(_) => 1.0,
    }
}

struct GlyphPen(PathBuilder);

impl ttf_parser::OutlineBuilder for GlyphPen {
    fn move_to(&mut self, x: f32, y: f32) {
        self.0.move_to(x, y);
    }
    fn line_to(&mut self, x: f32, y: f32) {
        self.0.line_to(x, y);
    }
    fn quad_to(&mut self, x1: f32, y1: f32, x: f32, y: f32) {
        self.0.quad_to(x1, y1, x, y);
    }
    fn curve_to(&mut self, x1: f32, y1: f32, x2: f32, y2: f32, x: f32, y: f32) {
        self.0.cubic_to(x1, y1, x2, y2, x, y);
    }
    fn close(&mut self) {
        self.0.close();
    }
}

/// How a silhouette names the pictures it draws, by their place in
/// `Painter::silhouette`.
pub(crate) const PICTURE_PREFIX: &str = "Silhouette";

// ---------------------------------------------------------------- raster

/// Opacities from 0 to 1, rows top down.
struct Raster {
    w: usize,
    h: usize,
    /// Pixels per point.
    scale: f64,
    /// The bottom-left corner, in points.
    x: f64,
    y: f64,
    alpha: Vec<f32>,
}

impl Raster {
    /// `pieces` through `matrix`, with `margin` points around them, at
    /// `scale` pixels a unit.
    fn new(pieces: &[Piece], matrix: Matrix, margin: f64, mut scale: f64) -> Option<Self> {
        let to_page = skia(matrix);
        let mut bounds: Option<[f64; 4]> = None;
        for piece in pieces {
            let b = match &piece.ink {
                Ink::Path(p, _) => p.clone().transform(to_page)?.bounds(),
                Ink::Picture(_, m) => {
                    PathBuilder::from_rect(tiny_skia::Rect::from_ltrb(0.0, 0.0, 1.0, 1.0)?)
                        .transform(skia(concat(*m, matrix)))?
                        .bounds()
                }
            };
            let b = [b.left(), b.top(), b.right(), b.bottom()].map(f64::from);
            bounds = Some(match bounds {
                None => b,
                Some(o) => [
                    o[0].min(b[0]),
                    o[1].min(b[1]),
                    o[2].max(b[2]),
                    o[3].max(b[3]),
                ],
            });
        }
        let content = bounds?;
        let [l, b, r, t] = content;
        let (l, b, r, t) = (l - margin, b - margin, r + margin, t + margin);
        if ![l, b, r, t].iter().all(|v| v.is_finite()) {
            return None;
        }
        let pixels = (r - l) * (t - b) * scale * scale;
        if pixels > MAX_PIXELS {
            scale *= (MAX_PIXELS / pixels).sqrt();
        }
        // From the top-left corner, which the finest grid snaps.
        let left = (l * FINEST).floor() / FINEST;
        let top = (t * FINEST).ceil() / FINEST;
        let w = ((r - left) * scale).ceil().max(1.0);
        let h = ((top - b) * scale).ceil().max(1.0);
        // A sliver far longer than it is wide passes the pixel count.
        if w > 32_000.0 || h > 32_000.0 {
            return None;
        }
        let (w, h) = (w as usize, h as usize);
        let mut out = Self {
            w,
            h,
            scale,
            x: left,
            y: top - h as f64 / scale,
            alpha: Vec::new(),
        };
        out.alpha = out.draw(pieces, matrix, content)?;
        Some(out)
    }

    /// The silhouette of `pieces`, whose bounds through `matrix` are `l`,
    /// `b`, `r` and `t`.
    fn draw(&self, pieces: &[Piece], matrix: Matrix, [l, b, r, t]: [f64; 4]) -> Option<Vec<f32>> {
        let (w, h) = (self.w as u32, self.h as u32);
        let s = self.scale as f32;
        // The export's silhouettes end SHORT pixels early on the right and
        // at the bottom, thin lines keeping their width: scaled, not cut.
        let short = |side: f64| {
            let pixels = side * self.scale;
            if pixels > 1.0 {
                1.0 - SHORT / pixels
            } else {
                1.0
            }
        };
        let (kx, ky) = (short(r - l), short(t - b));
        let top = self.y + self.h as f64 / self.scale;
        let to_pixels = concat(
            matrix,
            [
                s * kx as f32,
                0.0,
                0.0,
                -s * ky as f32,
                ((l - l * kx - self.x) * self.scale) as f32,
                ((top - t + t * ky) * self.scale) as f32,
            ],
        );
        let mut canvas = Pixmap::new(w, h)?;
        for piece in pieces {
            let mut mask: Option<Mask> = None;
            for (path, rule) in &piece.clips {
                match &mut mask {
                    Some(m) => m.intersect_path(path, *rule, true, skia(to_pixels)),
                    None => {
                        let mut m = Mask::new(w, h)?;
                        m.fill_path(path, *rule, true, skia(to_pixels));
                        mask = Some(m);
                    }
                }
            }
            match &piece.ink {
                Ink::Path(path, rule) => {
                    let mut paint = tiny_skia::Paint::default();
                    let ink = (piece.alpha * 255.0).round().clamp(0.0, 255.0) as u8;
                    paint.set_color_rgba8(0, 0, 0, ink);
                    canvas.fill_path(path, &paint, *rule, skia(to_pixels), mask.as_ref());
                }
                Ink::Picture(pixels, m) => {
                    let unit = [
                        1.0 / pixels.width() as f32,
                        0.0,
                        0.0,
                        -1.0 / pixels.height() as f32,
                        0.0,
                        1.0,
                    ];
                    let paint = PixmapPaint {
                        quality: tiny_skia::FilterQuality::Bilinear,
                        ..Default::default()
                    };
                    let place = skia(concat(concat(unit, *m), to_pixels));
                    canvas.draw_pixmap(0, 0, pixels.as_ref(), &paint, place, mask.as_ref());
                }
            }
        }
        Some(
            canvas
                .data()
                .as_chunks::<4>()
                .0
                .iter()
                .map(|p| f32::from(p[3]) / 255.0)
                .collect(),
        )
    }

    /// Turn the silhouette into its glow of `radius` points.
    fn glow(&mut self, radius: f64) {
        // Whole pixels, the fraction dropped.
        let grow = (radius / 2.0 * self.scale) as usize;
        self.alpha = dilate(&self.alpha, self.w, grow);
        self.blur(radius / 2.0);
    }

    /// Blur by `radius` points.
    fn blur(&mut self, radius: f64) {
        let radius = radius * self.scale;
        if radius <= 0.0 {
            return;
        }
        let sigma = radius / 3.0;
        let reach = radius.ceil() as usize;
        let weight = |i: usize| (-((i * i) as f64) / (2.0 * sigma * sigma)).exp();
        let total: f64 = weight(0) + 2.0 * (1..=reach).map(weight).sum::<f64>();
        let kernel: Vec<f32> = (0..=reach).map(|i| (weight(i) / total) as f32).collect();
        let (w, h) = (self.w, self.h);
        // Along the rows, each padded with nothing.
        let mut across = vec![0.0; w * h];
        let mut padded = vec![0.0; w + 2 * reach];
        for (row, out) in self.alpha.chunks_exact(w).zip(across.chunks_exact_mut(w)) {
            padded[reach..reach + w].copy_from_slice(row);
            for (x, o) in out.iter_mut().enumerate() {
                let window = &padded[x..=x + 2 * reach];
                *o = kernel[0] * window[reach]
                    + (1..=reach)
                        .map(|i| kernel[i] * (window[reach - i] + window[reach + i]))
                        .sum::<f32>();
            }
        }
        // Down the columns, a row at a time.
        self.alpha.fill(0.0);
        for y in 0..h {
            let from = y.saturating_sub(reach);
            for near in from..(y + reach + 1).min(h) {
                let k = kernel[near.abs_diff(y)];
                let source = &across[near * w..(near + 1) * w];
                for (o, s) in self.alpha[y * w..(y + 1) * w].iter_mut().zip(source) {
                    *o += k * s;
                }
            }
        }
    }
}

/// Grow what is opaque by a disc of `radius` pixels: each pixel takes the
/// largest value within it.
fn dilate(alpha: &[f32], w: usize, radius: usize) -> Vec<f32> {
    let mut out = alpha.to_vec();
    if radius == 0 || w == 0 {
        return out;
    }
    let h = alpha.len() / w;
    let r = radius as f32 + 0.5;
    for dy in 0..=radius.min(h.saturating_sub(1)) {
        let reach = (r * r - (dy * dy) as f32).sqrt() as usize;
        for y in 0..h {
            // The row's own maximum over `reach` on each side.
            let source = &alpha[y * w..(y + 1) * w];
            let targets = [y.checked_sub(dy), Some(y + dy).filter(|&t| t < h && dy > 0)];
            for target in targets.into_iter().flatten() {
                let row = &mut out[target * w..(target + 1) * w];
                for dx in 0..=reach.min(w - 1) {
                    for (o, s) in row[dx..].iter_mut().zip(source) {
                        *o = o.max(*s);
                    }
                    for (o, s) in row.iter_mut().zip(&source[dx..]) {
                        *o = o.max(*s);
                    }
                }
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use drawingml::props::Color;

    fn shadow() -> OuterShadow {
        OuterShadow {
            color: Color::rgb([0; 3]),
            blur: 0.0,
            distance: 0.0,
            direction: 0.0,
            scale: (1.0, 1.0),
            skew: (0.0, 0.0),
            align: (0.5, 0.5),
            with_shape: false,
        }
    }

    fn place(rotation: f64) -> Placement {
        Placement {
            x: 50.0,
            y: 40.0,
            w: 140.0,
            h: 90.0,
            rotation,
            flip_h: false,
            flip_v: false,
        }
    }

    fn at(m: Matrix, x: f32, y: f32) -> (f32, f32) {
        (m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5])
    }

    fn near(a: (f32, f32), b: (f32, f32)) {
        assert!(
            (a.0 - b.0).abs() < 0.02 && (a.1 - b.1).abs() < 0.02,
            "{a:?} {b:?}"
        );
    }

    #[test]
    fn resolutions_of_the_export() {
        // 200, 100, 66.7, 50, 40, 33.3, 28.6, 18.2, 11.1 and 5.7 ppi.
        let radii = [2.5, 3.0, 6.0, 9.0, 14.0, 16.0, 20.0, 30.0, 50.0, 100.0];
        let expected = [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 11.0, 18.0, 35.0];
        assert_eq!(radii.map(divisor), expected);
    }

    #[test]
    fn offsets_turn_with_the_shape_when_asked() {
        // probe-effects, slide 1: 10 pt at 45 degrees on a box turned 30.
        let mut s = OuterShadow {
            distance: 10.0,
            direction: 45.0,
            ..shadow()
        };
        near(
            at(shadow_matrix(&s, &place(30.0), 540.0), 0.0, 0.0),
            (7.07, -7.07),
        );
        s.with_shape = true;
        near(
            at(shadow_matrix(&s, &place(30.0), 540.0), 0.0, 0.0),
            (2.59, -9.66),
        );
    }

    #[test]
    fn a_skewed_shadow_keeps_its_corner() {
        let s = OuterShadow {
            scale: (1.0, 0.5),
            skew: (20.0, 0.0),
            align: (0.0, 1.0),
            ..shadow()
        };
        let m = shadow_matrix(&s, &place(0.0), 540.0);
        near(at(m, 50.0, 410.0), (50.0, 410.0));
        // The top-left corner leans left by the whole height's tangent.
        near(at(m, 50.0, 500.0), (50.0 - 32.76, 455.0));
    }

    /// The edge of a blurred shape, against the masks PowerPoint writes.
    #[test]
    fn edges_follow_the_export() {
        let step = |n: usize| -> Vec<f32> {
            (0..64 * 40)
                .map(|i| if i % 64 >= n { 1.0 } else { 0.0 })
                .collect()
        };
        let raster = |scale: f64, alpha| Raster {
            w: 64,
            h: 40,
            scale,
            x: 0.0,
            y: 0.0,
            alpha,
        };
        let row = |r: &Raster, from: usize| -> Vec<i32> {
            r.alpha[20 * 64 + from..20 * 64 + from + 6]
                .iter()
                .map(|v| (v * 255.0).round() as i32)
                .collect()
        };
        // A 4 pt shadow at 100 ppi: 1 7 22 52 100 155 203 233 248 254.
        let mut r = raster(100.0 / 72.0, step(20));
        r.blur(4.0);
        for (got, want) in row(&r, 17).iter().zip([22, 52, 100, 155, 203, 233]) {
            assert!((got - want).abs() <= 1, "{got} {want}");
        }
        // A 10 pt glow at 100 ppi, 6 pixels out: 35 65 105 150 190 220.
        let mut r = raster(100.0 / 72.0, step(30));
        r.glow(10.0);
        for (got, want) in row(&r, 21).iter().zip([35, 65, 105, 150, 190, 220]) {
            assert!((got - want).abs() <= 2, "{got} {want}");
        }
    }
}
