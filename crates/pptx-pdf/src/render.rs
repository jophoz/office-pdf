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

use drawingml::props::{Color, Fill, StyleMatrix, Xfrm};
use drawingml::{ImageEmbedder, ShapeGeometry, Theme};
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
use drawingml_pdf::colors::Scheme;
use drawingml_pdf::effects::Effects;

/// Colour resolution for one slide.
pub(crate) struct Colors<'a> {
    map: ColorMap,
    pub(crate) theme: &'a Theme,
    styles: &'a StyleMatrix,
}

impl Scheme for Colors<'_> {
    fn scheme(&self, name: &str) -> Option<[u8; 3]> {
        let slot = self.map.slot(name);
        self.theme.colors.get(slot).copied()
    }
}

impl Colors<'_> {
    /// The shape's fill: its own, else the style's `fillRef`.
    fn fill(&self, props: &ShapeProps, group: Option<&Fill>) -> Option<Paint> {
        self.shape_fill(
            props.fill.as_ref(),
            props.style.as_ref(),
            self.styles,
            group,
        )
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
        self.shape_stroke(props.line.as_ref(), props.style.as_ref(), self.styles)
    }

    /// The shape's effects.
    fn effects(&self, shape: &Shape) -> Effects {
        match &shape.kind {
            ShapeKind::Shape { props }
            | ShapeKind::Connector { props }
            | ShapeKind::Picture { props, .. } => {
                self.shape_effects(props.effects.as_ref(), props.style.as_ref(), self.styles)
            }
            ShapeKind::Group { effects, .. } => {
                self.shape_effects(effects.as_ref(), None, self.styles)
            }
            ShapeKind::GraphicFrame { .. } => Effects::default(),
        }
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
/// Whether a group's members are still to be visited (no: `visit` drew them).
type Visit<'v> = dyn FnMut(&Shape, &Placement, Option<&Fill>, Option<&Placement>) -> bool + 'v;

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
            ShapeKind::Group { fill, children, .. } => {
                // First the group itself, for its effects.
                if !visit(shape, &place, group_fill, None) {
                    continue;
                }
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
fn shape_chart<'s>(colors: &Colors, shape: &'s Shape) -> Option<chart::Prepared<'s>> {
    let ShapeKind::GraphicFrame { chart: Some(c), .. } = &shape.kind else {
        return None;
    };
    Some(chart::prepare(c, colors))
}

/// What drawing a slide's shapes takes.
struct OnSlide<'a> {
    p: &'a Presentation,
    slide: &'a Slide,
    number: usize,
    colors: &'a Colors<'a>,
    fonts: &'a text::Fonts,
    index: &'a FontIndex,
}

impl OnSlide<'_> {
    /// Draw one shape with its effects and text; a group with effects,
    /// which take its members together, draws them too. Whether a group's
    /// members are still to be drawn.
    fn draw(
        &self,
        painter: &mut Painter,
        shape: &Shape,
        place: &Placement,
        group_fill: Option<&Fill>,
        text_place: Option<&Placement>,
    ) -> bool {
        let (colors, fonts) = (self.colors, self.fonts);
        if place.is_drawable()
            && let Some(t) = shape_table(self.p, self.slide, self.number, colors, self.index, shape)
        {
            table::draw(painter, colors, fonts, &t, place);
            return false;
        }
        if let Some(c) = shape_chart(colors, shape) {
            let color = |c: &Color| colors.resolve(c, None).map(|(rgb, _)| rgb);
            let env = text::Env {
                theme: colors.theme,
                color: &color,
                slide_number: self.number,
                fonts: self.index,
            };
            let host = text::ChartText { env: &env, fonts };
            chart::draw(painter, &host, &c, place);
            return false;
        }
        if let ShapeKind::Group { fill, children, .. } = &shape.kind {
            let effects = colors.effects(shape).of_group();
            let Some(xfrm) = shape.xfrm.as_ref().filter(|_| !effects.is_empty()) else {
                return true;
            };
            let t = GroupTransform::new(*place, xfrm);
            let inner = fill.as_ref().or(group_fill);
            let resolve = |shape: &Shape| self.p.resolved_shape(self.slide, shape);
            let draw = |painter: &mut Painter| {
                walk(
                    children,
                    Some((&t, inner)),
                    Some(&resolve),
                    &mut |shape, place, fill, text_place| {
                        self.draw(painter, shape, place, fill, text_place)
                    },
                );
            };
            painter.with_effects(&effects, place, fonts, &draw, None);
            return false;
        }
        // A diagram's text fills its text box, not its geometry's text
        // rectangle.
        let (text_place, geometry) = match text_place {
            Some(t) => (t, ShapeGeometry::default()),
            None => (place, geometry_of(shape)),
        };
        let text = shape_text(self.p, self.slide, self.number, colors, self.index, shape)
            .filter(|_| text_place.is_drawable());
        let draw_text = |painter: &mut Painter| {
            if let Some(t) = &text {
                let height = painter.page_height;
                text::draw(
                    &mut painter.content,
                    fonts,
                    t,
                    text_place,
                    &geometry,
                    height,
                );
            }
        };
        let effects = colors.effects(shape);
        let draw = |painter: &mut Painter| paint_shape(painter, colors, shape, place, group_fill);
        painter.with_effects(&effects, place, fonts, &draw, Some(&draw_text));
        false
    }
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
                return false;
            }
            if let Some(t) = shape_text(p, slide, number, &colors, index, shape) {
                t.collect(&mut keys, &mut chars);
            }
            if let Some(t) = shape_table(p, slide, number, &colors, index, shape) {
                t.collect(&mut keys, &mut chars);
            }
            if let Some(c) = shape_chart(&colors, shape) {
                let color = |c: &Color| colors.resolve(c, None).map(|(rgb, _)| rgb);
                let env = text::Env {
                    theme: colors.theme,
                    color: &color,
                    slide_number: number,
                    fonts: index,
                };
                for l in c.labels() {
                    text::Label::new(&l.text, &l.props, &env).collect(&mut keys, &mut chars);
                }
            }
            true
        });
        if late {
            return Err(Error::Timeout);
        }
    }
    let fonts = text::Fonts::register(
        &mut doc,
        keys,
        &chars,
        index,
        &p.embedded_fonts,
        "F",
        drawingml_pdf::App::PowerPoint,
    );

    let mut images = ImageEmbedder::new(None).with_fonts(index);
    for &(number, slide) in &shown {
        deadline.check()?;
        let theme = p.theme(slide);
        let styles = p.styles(slide);
        let colors = Colors {
            map: p.color_map(slide),
            theme: &theme,
            styles: &styles,
        };
        let mut painter = Painter::new(Content::new(), &mut doc, &mut images, f64::from(height));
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
        let on_slide = OnSlide {
            p,
            slide,
            number,
            colors: &colors,
            fonts: &fonts,
            index,
        };
        walk_slide(p, slide, &mut |shape, place, group_fill, text_place| {
            if late || deadline.check().is_err() {
                late = true;
                return false;
            }
            on_slide.draw(&mut painter, shape, place, group_fill, text_place)
        });
        if late {
            return Err(Error::Timeout);
        }
        let Painter {
            content,
            patterns,
            states,
            ..
        } = painter;
        let resources = PageResources {
            fonts: fonts.resources(),
            xobjects: images.xobjects().to_vec(),
            patterns,
            states,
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
    use drawingml::props::{Line, LineCap, LineJoin, ShapeStyle, StyleRef};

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
            effects: None,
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
