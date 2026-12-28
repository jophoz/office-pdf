//! The shape tree of a slide, layout or master (`p:cSld/p:spTree`), roadmap
//! P2: shapes, connectors, pictures and groups in drawing order, with their
//! transforms, geometry, fills, outlines and style references.
//!
//! Colours stay unresolved (`drawingml::props::Color`): they depend on the
//! slide's colour map. A shape's text body is read as written
//! ([`drawingml::text`]); [`crate::text`] resolves what it inherits. A
//! graphic frame keeps its kind and, for a table, the table ([`crate::table`],
//! P6); for SmartArt, the shapes of the diagram's drawing (P7, see
//! [`read_diagram`]); for a chart, its chart part ([`drawingml::chart`]).

use drawingml::chart::ChartSpace;
use drawingml::props::{EffectList, Fill, Line, PictureSource, ShapeStyle, Xfrm};
use drawingml::text::TextBody;
use drawingml::{Picture, ShapeGeometry, geometry_xml};

use crate::table::{TABLE_URI, Table};
use crate::xml::{El, attr, bool_attr, child, rel_attr, rel_id};

/// `a:graphicData @uri` of a SmartArt diagram.
pub const DIAGRAM_URI: &str = "http://schemas.openxmlformats.org/drawingml/2006/diagram";

/// `a:graphicData @uri` of a chart.
pub const CHART_URI: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";

/// Groups nested deeper than this are left out, so a malicious file cannot
/// exhaust the stack.
const MAX_GROUP_DEPTH: usize = 32;

/// `p:nvPr/p:ph`: the placeholder a shape fills (P3).
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Placeholder {
    /// `type` (`title`, `body`, `ctrTitle`, `pic` …); None is `obj`.
    pub kind: Option<String>,
    pub index: Option<u32>,
}

/// What a shape's `spPr` and `p:style` say.
#[derive(Clone, Debug, Default)]
pub struct ShapeProps {
    /// None when the shape has neither `a:prstGeom` nor `a:custGeom` (a
    /// placeholder inherits its layout's).
    pub geometry: Option<ShapeGeometry>,
    pub fill: Option<Fill>,
    pub line: Option<Line>,
    pub style: Option<ShapeStyle>,
    pub effects: Option<EffectList>,
}

#[derive(Clone, Debug)]
pub enum ShapeKind {
    /// `p:sp`.
    Shape { props: ShapeProps },
    /// `p:cxnSp`.
    Connector { props: ShapeProps },
    /// `p:pic`: the picture of its `p:blipFill` (None when the part is
    /// missing or not an image this converter reads).
    Picture {
        props: ShapeProps,
        picture: Option<Box<Picture>>,
    },
    /// `p:grpSp`: its fill is what `a:grpFill` children take.
    Group {
        fill: Option<Fill>,
        effects: Option<EffectList>,
        children: Vec<Shape>,
    },
    /// `p:graphicFrame`: the `a:graphicData @uri` (table, chart, diagram)
    /// and, for a table, its `a:tbl`. `rel` is the relationship of the part
    /// a diagram or chart is read from (`dgm:relIds @r:dm`, `c:chart
    /// @r:id`); the presentation fills in `diagram`, the shapes of its
    /// drawing placed in the frame's box, and `chart`.
    GraphicFrame {
        uri: String,
        table: Option<Box<Table>>,
        rel: Option<String>,
        diagram: Vec<Shape>,
        chart: Option<Box<ChartSpace>>,
    },
}

#[derive(Clone, Debug)]
pub struct Shape {
    /// `p:cNvPr @id`.
    pub id: u32,
    pub name: String,
    /// `p:cNvPr @hidden`.
    pub hidden: bool,
    pub placeholder: Option<Placeholder>,
    /// `a:xfrm` (`p:xfrm` for a graphic frame); None inherits (placeholders)
    /// or means no size.
    pub xfrm: Option<Xfrm>,
    pub kind: ShapeKind,
    /// `p:txBody` of a `p:sp`.
    pub text: Option<Box<TextBody>>,
    /// Whether the shape comes from a SmartArt drawing: its text inherits
    /// differently ([`crate::text`]).
    pub diagram: bool,
    /// `dsp:txXfrm` of a diagram's shape: the box its text fills, in the
    /// shape's space (its geometry's text rectangle does not apply).
    pub text_box: Option<Xfrm>,
}

/// The shape tree under a part's root element (`p:sld`, `p:sldLayout`,
/// `p:sldMaster`). `pictures` turns an `a:blipFill`/`p:blipFill` into a
/// picture (it knows the part's relationships).
pub fn read_tree(root: El, pictures: &mut PictureSource) -> Vec<Shape> {
    child(root, "cSld")
        .and_then(|c| child(c, "spTree"))
        .map(|tree| read_children(tree, pictures, 0))
        .unwrap_or_default()
}

/// The shapes of a SmartArt drawing (`dsp:drawing`, the diagram as
/// PowerPoint last laid it out), in its frame's space.
pub fn read_diagram(root: El, pictures: &mut PictureSource) -> Vec<Shape> {
    fn mark(shapes: &mut [Shape]) {
        for s in shapes {
            s.diagram = true;
            if let ShapeKind::Group { children, .. } = &mut s.kind {
                mark(children);
            }
        }
    }
    let mut shapes = child(root, "spTree")
        .map(|tree| read_children(tree, pictures, 0))
        .unwrap_or_default();
    mark(&mut shapes);
    shapes
}

fn read_children(parent: El, pictures: &mut PictureSource, depth: usize) -> Vec<Shape> {
    let mut shapes = Vec::new();
    for node in parent.children().filter(|n| n.is_element()) {
        // Markup compatibility: the fallback is what any reader understands.
        let node = if node.tag_name().name() == "AlternateContent" {
            match child(node, "Fallback")
                .or_else(|| child(node, "Choice"))
                .and_then(|c| c.children().find(|n| n.is_element()))
            {
                Some(n) => n,
                None => continue,
            }
        } else {
            node
        };
        if let Some(shape) = read_shape(node, pictures, depth) {
            shapes.push(shape);
        }
    }
    shapes
}

fn read_shape(node: El, pictures: &mut PictureSource, depth: usize) -> Option<Shape> {
    let (nv_name, pr_name) = match node.tag_name().name() {
        "sp" => ("nvSpPr", "spPr"),
        "cxnSp" => ("nvCxnSpPr", "spPr"),
        "pic" => ("nvPicPr", "spPr"),
        "grpSp" => ("nvGrpSpPr", "grpSpPr"),
        "graphicFrame" => ("nvGraphicFramePr", ""),
        _ => return None,
    };
    let nv = child(node, nv_name);
    let c_nv_pr = nv.and_then(|n| child(n, "cNvPr"));
    let placeholder = nv
        .and_then(|n| child(n, "nvPr"))
        .and_then(|n| child(n, "ph"))
        .map(|ph| Placeholder {
            kind: attr(ph, "type").map(String::from),
            index: attr(ph, "idx").and_then(|v| v.trim().parse().ok()),
        });
    let pr = child(node, pr_name);
    let xfrm = if pr_name.is_empty() {
        child(node, "xfrm")
    } else {
        pr.and_then(|p| child(p, "xfrm"))
    }
    .map(Xfrm::parse);

    let kind = match node.tag_name().name() {
        "grpSp" => {
            if depth >= MAX_GROUP_DEPTH {
                return None;
            }
            ShapeKind::Group {
                fill: pr.and_then(|p| Fill::parse_in(p, pictures)),
                effects: pr.and_then(EffectList::parse_in),
                children: read_children(node, pictures, depth + 1),
            }
        }
        "graphicFrame" => {
            let data = child(node, "graphic").and_then(|g| child(g, "graphicData"));
            let uri = data.and_then(|d| attr(d, "uri")).unwrap_or("").trim();
            ShapeKind::GraphicFrame {
                table: data
                    .filter(|_| uri == TABLE_URI)
                    .and_then(|d| child(d, "tbl"))
                    .map(|t| Box::new(Table::parse(t, pictures))),
                rel: match uri {
                    DIAGRAM_URI => data
                        .and_then(|d| child(d, "relIds"))
                        .and_then(|r| rel_attr(r, "dm")),
                    CHART_URI => data.and_then(|d| child(d, "chart")).and_then(rel_id),
                    _ => None,
                }
                .map(String::from),
                diagram: Vec::new(),
                chart: None,
                uri: uri.to_string(),
            }
        }
        name => {
            let props = ShapeProps {
                geometry: pr.and_then(geometry_xml::parse_geometry),
                fill: pr.and_then(|p| Fill::parse_in(p, pictures)),
                line: pr
                    .and_then(|p| child(p, "ln"))
                    .map(|ln| Line::parse(ln, pictures)),
                effects: pr.and_then(EffectList::parse_in),
                style: child(node, "style").map(ShapeStyle::parse),
            };
            match name {
                "sp" => ShapeKind::Shape { props },
                "cxnSp" => ShapeKind::Connector { props },
                _ => ShapeKind::Picture {
                    props,
                    picture: child(node, "blipFill")
                        .and_then(&mut *pictures)
                        .map(Box::new),
                },
            }
        }
    };
    Some(Shape {
        id: c_nv_pr
            .and_then(|c| attr(c, "id"))
            .and_then(|v| v.trim().parse().ok())
            .unwrap_or(0),
        name: c_nv_pr
            .and_then(|c| attr(c, "name"))
            .unwrap_or("")
            .to_string(),
        hidden: c_nv_pr
            .and_then(|c| bool_attr(c, "hidden"))
            .unwrap_or(false),
        placeholder,
        xfrm,
        text: if node.tag_name().name() == "sp" {
            child(node, "txBody").map(|t| Box::new(TextBody::parse(t)))
        } else {
            None
        },
        kind,
        diagram: false,
        text_box: child(node, "txXfrm").map(Xfrm::parse),
    })
}

/// Every shape of a tree, groups' children after the group, in drawing
/// order.
pub fn flatten(shapes: &[Shape]) -> Vec<&Shape> {
    fn walk<'a>(shapes: &'a [Shape], out: &mut Vec<&'a Shape>) {
        for s in shapes {
            out.push(s);
            if let ShapeKind::Group { children, .. } = &s.kind {
                walk(children, out);
            }
        }
    }
    let mut out = Vec::new();
    walk(shapes, &mut out);
    out
}
