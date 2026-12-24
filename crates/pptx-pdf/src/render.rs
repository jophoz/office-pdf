//! Slides to pages: one page per shown slide, of the slide's size, with its
//! background ([`pptx::background`]) as a rectangle over the whole page,
//! then the master's shapes, the layout's and the slide's own, each tree in
//! drawing order.
//!
//! What each shape draws comes from its own `spPr` over the theme's style
//! matrix as its `p:style` picks it; colours go through the slide's colour
//! map. Placeholders on masters and layouts are prompts, never printed; a
//! slide's placeholder takes the position, geometry, fill and outline it
//! leaves out from them (`Presentation::resolved_shape`). Each shape's text
//! is drawn right after it ([`crate::text`]); the fonts of every slide are
//! embedded once, before the first page. Tables ([`crate::table`], P6) draw
//! where their frame stands; a SmartArt draws the shapes of its drawing
//! (P7) inside its frame, each one's text in its own text box, and a chart
//! ([`crate::chart`]) fills its frame.

use std::collections::HashSet;

use drawingml::props::{Color, EndKind, Fill, Line, LineCap, LineJoin, StyleMatrix, Xfrm};
use drawingml::{ImageEmbedder, ShapeGeometry, Theme, pattern};
use office_fonts::FontIndex;
use pdf_out::canvas::Content;
use pdf_out::document::{DocumentWriter, Metadata, PageResources};
use pptx::background::Background;
use pptx::shapes::{Shape, ShapeKind, ShapeProps};
use pptx::table::{StyleFill, StyleLine};
use pptx::{ColorMap, Presentation, Slide};

use crate::Options;
use crate::error::{Deadline, Error};
use crate::paint::{Paint, Painter, Stroke};
use crate::place::{GroupTransform, Placement};
use crate::{chart, table, text};

/// The width PowerPoint gives an outline that names none.
const DEFAULT_LINE_WIDTH: f32 = 0.75;

/// Colour resolution for one slide.
pub(crate) struct Colors<'a> {
    map: ColorMap,
    pub(crate) theme: &'a Theme,
    styles: &'a StyleMatrix,
}

impl Colors<'_> {
    fn scheme(&self, name: &str) -> Option<[u8; 3]> {
        let slot = self.map.slot(name);
        self.theme.colors.get(slot).copied()
    }

    /// `color`, with `placeholder` standing for `phClr`.
    pub(crate) fn resolve(
        &self,
        color: &Color,
        placeholder: Option<[u8; 3]>,
    ) -> Option<([u8; 3], f32)> {
        let rgba = color.resolve(&|name| {
            if name == "phClr" {
                placeholder
            } else {
                self.scheme(name)
            }
        })?;
        Some((rgba.rgb, rgba.alpha))
    }

    fn reference_color(&self, color: Option<&Color>) -> Option<[u8; 3]> {
        color
            .and_then(|c| self.resolve(c, None))
            .map(|(rgb, _)| rgb)
    }

    pub(crate) fn paint(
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

    /// The shape's fill: its own, else the style's `fillRef`.
    fn fill(&self, props: &ShapeProps, group: Option<&Fill>) -> Option<Paint> {
        let reference = props.style.as_ref().and_then(|s| s.fill.as_ref());
        let placeholder = self.reference_color(reference.and_then(|r| r.color.as_ref()));
        match &props.fill {
            Some(fill) => self.paint(fill, placeholder, group),
            None => {
                let r = reference?;
                self.paint(self.styles.fill(r.index)?, placeholder, group)
            }
        }
    }

    /// What a background fills the slide with: its own fill, or the
    /// theme's background fill its reference picks.
    fn background(&self, background: &Background) -> Option<Paint> {
        match background {
            Background::Fill(fill) => self.paint(fill, None, None),
            Background::Reference(r) => {
                let placeholder = self.reference_color(r.color.as_ref());
                self.paint(self.styles.fill(r.index)?, placeholder, None)
            }
        }
    }

    /// A table style's fill: its own, or the theme fill it references.
    pub(crate) fn table_fill(&self, fill: &StyleFill) -> Option<Paint> {
        match fill {
            StyleFill::Own(fill) => self.paint(fill, None, None),
            StyleFill::Ref(r) => {
                let placeholder = self.reference_color(r.color.as_ref());
                self.paint(self.styles.fill(r.index)?, placeholder, None)
            }
        }
    }

    /// A table border: its own outline, or the theme line it references;
    /// None when it draws nothing. Borders take no arrowheads.
    pub(crate) fn table_line(&self, line: &StyleLine) -> Option<Stroke> {
        let stroke = match line {
            StyleLine::Own(line) => self.line_stroke(line, None),
            StyleLine::Ref(r) => {
                let placeholder = self.reference_color(r.color.as_ref());
                self.line_stroke(self.styles.line(r.index)?, placeholder)
            }
        }?;
        Some(Stroke {
            head: None,
            tail: None,
            ..stroke
        })
    }

    /// The shape's outline: its own `a:ln` over the style's `lnRef` line.
    fn stroke(&self, props: &ShapeProps) -> Option<Stroke> {
        let reference = props.style.as_ref().and_then(|s| s.line.as_ref());
        let placeholder = self.reference_color(reference.and_then(|r| r.color.as_ref()));
        let base = reference.and_then(|r| self.styles.line(r.index));
        let line: Line = match (&props.line, base) {
            (Some(own), Some(base)) => own.over(base),
            (Some(own), None) => own.clone(),
            (None, Some(base)) => base.clone(),
            (None, None) => return None,
        };
        self.line_stroke(&line, placeholder)
    }

    /// An outline as drawn, with `placeholder` standing for `phClr`.
    pub(crate) fn line_stroke(&self, line: &Line, placeholder: Option<[u8; 3]>) -> Option<Stroke> {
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

/// Which trees a slide shows, bottom first.
fn trees<'p>(p: &'p Presentation, slide: &'p Slide) -> Vec<(&'p [Shape], bool)> {
    let layout = p.layout_of(slide);
    let master = p.master_of(slide);
    let mut out = Vec::new();
    if slide.show_master_shapes {
        if let Some(m) = master
            && layout.is_none_or(|l| l.show_master_shapes)
        {
            out.push((m.shapes.as_slice(), false));
        }
        if let Some(l) = layout {
            out.push((l.shapes.as_slice(), false));
        }
    }
    out.push((slide.shapes.as_slice(), true));
    out
}

/// What a slide's placeholder inherits; None for the master's and
/// layout's trees.
type Resolve<'r> = Option<&'r dyn Fn(&Shape) -> Shape>;

/// What [`walk`] calls for each shape: the shape, where it lands, the
/// fill `a:grpFill` takes and, for a diagram's shape, where its text box
/// lands.
type Visit<'v> = dyn FnMut(&Shape, &Placement, Option<&Fill>, Option<&Placement>) + 'v;

/// Calls `visit` with every shape a tree draws, in drawing order, placed
/// on the slide. A SmartArt frame stands for the shapes of its drawing,
/// whose coordinates start at the frame's corner.
fn walk(
    shapes: &[Shape],
    group: Option<(&GroupTransform, Option<&Fill>)>,
    resolve: Resolve,
    visit: &mut Visit,
) {
    for shape in shapes {
        let resolved;
        let shape = match (resolve, &shape.placeholder) {
            (Some(resolve), Some(_)) => {
                resolved = resolve(shape);
                &resolved
            }
            (None, Some(_)) => continue,
            _ => shape,
        };
        if shape.hidden {
            continue;
        }
        let Some(xfrm) = &shape.xfrm else {
            continue;
        };
        let placed = |x: &Xfrm| {
            let own = Placement::of(x);
            match group {
                Some((t, _)) => t.apply(&own),
                None => own,
            }
        };
        let place = placed(xfrm);
        let group_fill = group.and_then(|(_, f)| f);
        match &shape.kind {
            ShapeKind::Group { fill, children } => {
                let t = GroupTransform::new(place, xfrm);
                let inner = fill.as_ref().or(group_fill);
                walk(children, Some((&t, inner)), resolve, visit);
            }
            ShapeKind::GraphicFrame { diagram, .. } if !diagram.is_empty() => {
                let frame = Xfrm {
                    child: Some([0.0, 0.0, xfrm.w, xfrm.h]),
                    ..*xfrm
                };
                let t = GroupTransform::new(place, &frame);
                walk(diagram, Some((&t, None)), None, visit);
            }
            _ => {
                let text_place = shape.text_box.as_ref().map(placed);
                visit(shape, &place, group_fill, text_place.as_ref());
            }
        }
    }
}

/// Every shape `slide` shows, bottom first.
fn walk_slide(p: &Presentation, slide: &Slide, visit: &mut Visit) {
    let resolve = |shape: &Shape| p.resolved_shape(slide, shape);
    for (tree, on_slide) in trees(p, slide) {
        let resolve: Resolve = if on_slide { Some(&resolve) } else { None };
        walk(tree, None, resolve, visit);
    }
}

fn paint_shape(
    painter: &mut Painter,
    colors: &Colors,
    shape: &Shape,
    place: &Placement,
    group_fill: Option<&Fill>,
) {
    match &shape.kind {
        ShapeKind::Shape { props } | ShapeKind::Connector { props } => {
            let geometry = props.geometry.clone().unwrap_or_default();
            let fill = colors.fill(props, group_fill);
            let stroke = colors.stroke(props);
            painter.shape(place, &geometry, fill.as_ref(), stroke.as_ref());
        }
        ShapeKind::Picture { props, picture } => {
            let geometry = props.geometry.clone().unwrap_or_default();
            let stroke = colors.stroke(props);
            match picture {
                Some(picture) => painter.picture(place, picture, &geometry, stroke.as_ref()),
                None => painter.shape(place, &geometry, None, stroke.as_ref()),
            }
        }
        // Tables and charts draw on their own (crate::table, crate::chart), a
        // diagram's shapes in its place (walk).
        ShapeKind::GraphicFrame { .. } | ShapeKind::Group { .. } => {}
    }
}

/// A shape's text, prepared for its slide; None without any.
fn shape_text(
    p: &Presentation,
    slide: &Slide,
    number: usize,
    colors: &Colors,
    fonts: &FontIndex,
    shape: &Shape,
) -> Option<text::Prepared> {
    let resolved = p.resolve_text(slide, shape)?;
    let color = |c: &Color| colors.resolve(c, None).map(|(rgb, _)| rgb);
    let env = text::Env {
        theme: colors.theme,
        color: &color,
        slide_number: number,
        fonts,
    };
    let prepared = text::prepare(&resolved, &env);
    (!prepared.is_empty()).then_some(prepared)
}

/// A table frame's table, prepared for its slide.
fn shape_table<'s>(
    p: &Presentation,
    slide: &Slide,
    number: usize,
    colors: &Colors,
    fonts: &FontIndex,
    shape: &'s Shape,
) -> Option<table::Prepared<'s>> {
    let ShapeKind::GraphicFrame {
        table: Some(table), ..
    } = &shape.kind
    else {
        return None;
    };
    let color = |c: &Color| colors.resolve(c, None).map(|(rgb, _)| rgb);
    let env = text::Env {
        theme: colors.theme,
        color: &color,
        slide_number: number,
        fonts,
    };
    table::prepare(p, slide, &env, table)
}

/// A chart frame's chart, prepared for its slide.
fn shape_chart<'s>(
    number: usize,
    colors: &Colors,
    fonts: &FontIndex,
    shape: &'s Shape,
) -> Option<chart::Prepared<'s>> {
    let ShapeKind::GraphicFrame { chart: Some(c), .. } = &shape.kind else {
        return None;
    };
    let color = |c: &Color| colors.resolve(c, None).map(|(rgb, _)| rgb);
    let env = text::Env {
        theme: colors.theme,
        color: &color,
        slide_number: number,
        fonts,
    };
    Some(chart::prepare(c, colors, &env))
}

fn geometry_of(shape: &Shape) -> ShapeGeometry {
    match &shape.kind {
        ShapeKind::Shape { props }
        | ShapeKind::Connector { props }
        | ShapeKind::Picture { props, .. } => props.geometry.clone().unwrap_or_default(),
        _ => ShapeGeometry::default(),
    }
}

pub fn render(p: &Presentation, options: &Options) -> Result<Vec<u8>, Error> {
    let deadline = Deadline::new(options.timeout);
    // Slide numbers count hidden slides too.
    let shown: Vec<(usize, &Slide)> = p
        .slides
        .iter()
        .enumerate()
        .filter(|(_, s)| !s.hidden)
        .map(|(i, s)| (i + 1, s))
        .collect();
    if shown.len() > options.max_pages {
        return Err(Error::TooManySlides(options.max_pages));
    }
    let (width, height) = p.slide_size;
    let mut doc = DocumentWriter::new();

    // The deadline is also checked before each shape, so one heavy slide
    // overruns it by one shape at most.
    let mut late = false;
    let index = FontIndex::for_setup(&options.font_setup);
    // The fonts and characters of every text, embedded once.
    let mut keys = HashSet::new();
    let mut chars: HashSet<char> = HashSet::new();
    for &(number, slide) in &shown {
        deadline.check()?;
        let theme = p.theme(slide);
        let styles = p.styles(slide);
        let colors = Colors {
            map: p.color_map(slide),
            theme: &theme,
            styles: &styles,
        };
        walk_slide(p, slide, &mut |shape, _, _, _| {
            if late || deadline.check().is_err() {
                late = true;
                return;
            }
            if let Some(t) = shape_text(p, slide, number, &colors, index, shape) {
                t.collect(&mut keys, &mut chars);
            }
            if let Some(t) = shape_table(p, slide, number, &colors, index, shape) {
                t.collect(&mut keys, &mut chars);
            }
            if let Some(c) = shape_chart(number, &colors, index, shape) {
                c.collect(&mut keys, &mut chars);
            }
        });
        if late {
            return Err(Error::Timeout);
        }
    }
    let fonts = text::Fonts::register(&mut doc, keys, &chars, index, &p.embedded_fonts);

    let mut images = ImageEmbedder::new(None);
    for &(number, slide) in &shown {
        deadline.check()?;
        let theme = p.theme(slide);
        let styles = p.styles(slide);
        let colors = Colors {
            map: p.color_map(slide),
            theme: &theme,
            styles: &styles,
        };
        let mut painter = Painter {
            content: Content::new(),
            doc: &mut doc,
            images: &mut images,
            patterns: Vec::new(),
            page_height: f64::from(height),
        };
        if let Some(paint) = p.background(slide).and_then(|b| colors.background(b)) {
            let page = Placement {
                x: 0.0,
                y: 0.0,
                w: f64::from(width),
                h: f64::from(height),
                rotation: 0.0,
                flip_h: false,
                flip_v: false,
            };
            painter.shape(&page, &ShapeGeometry::default(), Some(&paint), None);
        }
        walk_slide(p, slide, &mut |shape, place, group_fill, text_place| {
            if late || deadline.check().is_err() {
                late = true;
                return;
            }
            if place.is_drawable()
                && let Some(t) = shape_table(p, slide, number, &colors, index, shape)
            {
                table::draw(&mut painter, &colors, &fonts, &t, place);
                return;
            }
            if let Some(c) = shape_chart(number, &colors, index, shape) {
                chart::draw(&mut painter, &fonts, &c, place);
                return;
            }
            paint_shape(&mut painter, &colors, shape, place, group_fill);
            // A diagram's text fills its text box, not its geometry's
            // text rectangle.
            let (text_place, geometry) = match text_place {
                Some(t) => (t, ShapeGeometry::default()),
                None => (place, geometry_of(shape)),
            };
            if text_place.is_drawable()
                && let Some(t) = shape_text(p, slide, number, &colors, index, shape)
            {
                text::draw(
                    &mut painter.content,
                    &fonts,
                    &t,
                    text_place,
                    &geometry,
                    f64::from(height),
                );
            }
        });
        if late {
            return Err(Error::Timeout);
        }
        let Painter {
            content, patterns, ..
        } = painter;
        let resources = PageResources {
            fonts: fonts.resources(),
            xobjects: images.xobjects().to_vec(),
            patterns,
        };
        doc.add_page([width, height], content, &resources);
    }
    if doc.page_count() == 0 {
        doc.add_page([width, height], Content::new(), &PageResources::default());
    }
    Ok(doc.finish(&Metadata::default()))
}

#[cfg(test)]
mod tests {
    use super::*;
    use drawingml::ShapeGeometry;
    use drawingml::props::{ShapeStyle, StyleRef};

    fn theme() -> Theme {
        let mut t = Theme::default();
        t.colors.insert("accent1".into(), [0x15, 0x60, 0x82]);
        t.colors.insert("dk1".into(), [0, 0, 0]);
        t.colors.insert("lt1".into(), [255, 255, 255]);
        t
    }

    const THEME_XML: &str = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:fmtScheme><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="12700" cap="flat"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:miter lim="800000"/></a:ln><a:ln w="19050" cap="flat"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:miter lim="800000"/></a:ln></a:lnStyleLst></a:fmtScheme></a:themeElements></a:theme>"#;

    fn scheme(name: &str) -> Color {
        Color {
            base: drawingml::props::BaseColor::Scheme(name.into()),
            ..Color::rgb([0; 3])
        }
    }

    #[test]
    fn style_references_fill_the_gaps() {
        let theme = theme();
        let styles = StyleMatrix::parse(THEME_XML);
        let colors = Colors {
            map: ColorMap::default(),
            theme: &theme,
            styles: &styles,
        };
        let mut shade = scheme("accent1");
        shade.transforms.shade = Some(0.15);
        let props = ShapeProps {
            geometry: None,
            fill: None,
            line: Some(Line {
                width: Some(6.0),
                ..Line::default()
            }),
            style: Some(ShapeStyle {
                line: Some(StyleRef {
                    index: 2,
                    color: Some(shade),
                }),
                fill: Some(StyleRef {
                    index: 1,
                    color: Some(scheme("accent1")),
                }),
                ..ShapeStyle::default()
            }),
        };
        let Some(Paint::Solid { rgb, alpha }) = colors.fill(&props, None) else {
            panic!("no fill")
        };
        assert_eq!((rgb, alpha), ([0x15, 0x60, 0x82], 1.0));
        let s = colors.stroke(&props).unwrap();
        // The width is the shape's; colour, cap and join the theme line's.
        assert_eq!(s.width, 6.0);
        assert_eq!(s.rgb, [0x04, 0x24, 0x33]);
        assert_eq!(s.cap, LineCap::Flat);
        assert_eq!(s.join, LineJoin::Miter(Some(8.0)));

        // No style and no outline: nothing to stroke; `tx1` maps to dk1.
        let bare = ShapeProps {
            fill: Some(Fill::Solid(scheme("tx1"))),
            ..ShapeProps::default()
        };
        assert!(colors.stroke(&bare).is_none());
        assert!(matches!(
            colors.fill(&bare, None),
            Some(Paint::Solid { rgb: [0, 0, 0], .. })
        ));
        // A group fill comes from the group.
        let grouped = ShapeProps {
            fill: Some(Fill::Group),
            ..ShapeProps::default()
        };
        let group = Fill::Solid(Color::rgb([1, 2, 3]));
        assert!(matches!(
            colors.fill(&grouped, Some(&group)),
            Some(Paint::Solid { rgb: [1, 2, 3], .. })
        ));
        assert!(colors.fill(&grouped, None).is_none());
    }

    #[test]
    fn empty_geometry_default_is_a_rectangle() {
        assert_eq!(ShapeGeometry::default().preset.as_deref(), Some("rect"));
    }
}
