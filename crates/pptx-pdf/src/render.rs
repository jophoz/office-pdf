//! Slides to pages: one page per shown slide, of the slide's size, with the
//! master's shapes, then the layout's, then the slide's own, each tree in
//! drawing order.
//!
//! What each shape draws comes from its own `spPr` over the theme's style
//! matrix as its `p:style` picks it; colours go through the slide's colour
//! map. Placeholders on masters and layouts are prompts, never printed; a
//! slide's placeholder takes the position, geometry, fill and outline it
//! leaves out from them (`Presentation::resolved_shape`). Text,
//! backgrounds, tables and charts are later steps (P4–P7).

use drawingml::props::{Color, EndKind, Fill, Line, LineCap, LineJoin, StyleMatrix};
use drawingml::{ImageEmbedder, Theme};
use pdf_out::canvas::Content;
use pdf_out::document::{DocumentWriter, Metadata, PageResources};
use pptx::shapes::{Shape, ShapeKind, ShapeProps};
use pptx::{ColorMap, Presentation, Slide};

use crate::Options;
use crate::error::{Deadline, Error};
use crate::paint::{Paint, Painter, Stroke};
use crate::place::{GroupTransform, Placement};

/// The width PowerPoint gives an outline that names none.
const DEFAULT_LINE_WIDTH: f32 = 0.75;

/// Colour resolution for one slide.
struct Colors<'a> {
    map: ColorMap,
    theme: &'a Theme,
    styles: &'a StyleMatrix,
}

impl Colors<'_> {
    fn scheme(&self, name: &str) -> Option<[u8; 3]> {
        let slot = self.map.slot(name);
        self.theme.colors.get(slot).copied()
    }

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

    fn reference_color(&self, color: Option<&Color>) -> Option<[u8; 3]> {
        color
            .and_then(|c| self.resolve(c, None))
            .map(|(rgb, _)| rgb)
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
            // ponytail: a pattern fill as its two colours mixed by the
            // pattern's ink coverage, until the patterns are drawn.
            Fill::Pattern { preset, fg, bg } => {
                let fg = fg
                    .as_ref()
                    .and_then(|c| self.resolve(c, placeholder))
                    .map_or([0, 0, 0], |c| c.0);
                let bg = bg
                    .as_ref()
                    .and_then(|c| self.resolve(c, placeholder))
                    .map_or([255, 255, 255], |c| c.0);
                let ink = preset
                    .strip_prefix("pct")
                    .and_then(|p| p.parse::<f32>().ok())
                    .map_or(0.5, |p| (p / 100.0).clamp(0.0, 1.0));
                let mut rgb = [0u8; 3];
                for k in 0..3 {
                    rgb[k] =
                        (f32::from(fg[k]) * ink + f32::from(bg[k]) * (1.0 - ink)).round() as u8;
                }
                Some(Paint::Solid { rgb, alpha: 1.0 })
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
        let (rgb, alpha) = match self.paint(line.fill.as_ref()?, placeholder, None)? {
            Paint::Solid { rgb, alpha } => (rgb, alpha),
            // ponytail: a gradient outline drawn in its first colour.
            Paint::Gradient { stops, .. } => (stops.first()?.1, 1.0),
            Paint::Picture(_) => return None,
        };
        let open_end = |e: Option<drawingml::props::LineEnd>| e.filter(|e| e.kind != EndKind::None);
        Some(Stroke {
            rgb,
            alpha,
            width: line.width.unwrap_or(DEFAULT_LINE_WIDTH),
            dash: line.dash.unwrap_or_default(),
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

fn draw_tree(
    painter: &mut Painter,
    colors: &Colors,
    shapes: &[Shape],
    group: Option<(&GroupTransform, Option<&Fill>)>,
    resolve: Resolve,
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
        let own = Placement::of(xfrm);
        let place = match group {
            Some((t, _)) => t.apply(&own),
            None => own,
        };
        let group_fill = group.and_then(|(_, f)| f);
        match &shape.kind {
            ShapeKind::Shape { props } | ShapeKind::Connector { props } => {
                let geometry = props.geometry.clone().unwrap_or_default();
                let fill = colors.fill(props, group_fill);
                let stroke = colors.stroke(props);
                painter.shape(&place, &geometry, fill.as_ref(), stroke.as_ref());
            }
            ShapeKind::Picture { props, picture } => {
                let geometry = props.geometry.clone().unwrap_or_default();
                let stroke = colors.stroke(props);
                match picture {
                    Some(picture) => painter.picture(&place, picture, &geometry, stroke.as_ref()),
                    None => painter.shape(&place, &geometry, None, stroke.as_ref()),
                }
            }
            ShapeKind::Group { fill, children } => {
                let t = GroupTransform::new(place, xfrm);
                let inner = fill.as_ref().or(group_fill);
                draw_tree(painter, colors, children, Some((&t, inner)), resolve);
            }
            // Tables, charts and SmartArt: P6/P7.
            ShapeKind::GraphicFrame { .. } => {}
        }
    }
}

pub fn render(p: &Presentation, options: &Options) -> Result<Vec<u8>, Error> {
    let deadline = Deadline::new(options.timeout);
    let shown: Vec<&Slide> = p.slides.iter().filter(|s| !s.hidden).collect();
    if shown.len() > options.max_pages {
        return Err(Error::TooManySlides(options.max_pages));
    }
    let (width, height) = p.slide_size;
    let mut doc = DocumentWriter::new();
    let mut images = ImageEmbedder::new(None);
    for slide in &shown {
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
        let resolve = |shape: &Shape| p.resolved_shape(slide, shape);
        for (tree, on_slide) in trees(p, slide) {
            let resolve: Resolve = if on_slide { Some(&resolve) } else { None };
            draw_tree(&mut painter, &colors, tree, None, resolve);
        }
        let Painter {
            content, patterns, ..
        } = painter;
        let resources = PageResources {
            fonts: Vec::new(),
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
