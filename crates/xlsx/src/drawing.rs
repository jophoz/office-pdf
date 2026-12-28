//! A sheet's drawing part (`xl/drawings/drawingN.xml`): the pictures,
//! charts, shapes, connectors and groups, and where they are anchored.
//!
//! Each object keeps its place in the part (`order`): later ones draw
//! over earlier ones. Colours stay unresolved: the converter resolves them
//! through the workbook's theme.

use std::collections::HashMap;
use std::io::{Read, Seek};

use drawingml::chart::ChartSpace;
use drawingml::props::{EffectList, Fill, Line, ShapeStyle, Xfrm};
use drawingml::text::TextBody;
use drawingml::{Picture, ShapeGeometry, geometry_xml};
use opc::Package;

use crate::xml::{El, attr, child};

const EMU_PER_POINT: f64 = 12700.0;

/// A cell corner plus an offset into the cell, in points (at the sheet's
/// stored column widths and row heights).
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Marker {
    pub col: u32,
    pub col_off: f32,
    pub row: u32,
    pub row_off: f32,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Anchor {
    /// Both corners on cells (`twoCellAnchor`).
    TwoCell { from: Marker, to: Marker },
    /// The top-left corner on a cell, the size in points (`oneCellAnchor`).
    OneCell { from: Marker, size: (f32, f32) },
    /// Position and size in points from the sheet's top-left corner
    /// (`absoluteAnchor`).
    Absolute { at: (f32, f32), size: (f32, f32) },
}

impl Anchor {
    /// The cell the anchor starts at.
    pub fn first_cell(&self) -> Option<(u32, u32)> {
        match self {
            Anchor::TwoCell { from, .. } | Anchor::OneCell { from, .. } => {
                Some((from.row, from.col))
            }
            Anchor::Absolute { .. } => None,
        }
    }
}

#[derive(Clone, Debug)]
pub struct SheetPicture {
    /// The anchor's place among the part's objects.
    pub order: usize,
    pub name: String,
    pub anchor: Anchor,
    pub picture: Picture,
    /// Its own `a:effectLst`, else the theme's by `effectRef`.
    pub effects: Option<EffectList>,
    pub style: Option<ShapeStyle>,
}

#[derive(Clone, Debug)]
pub struct SheetChart {
    /// The anchor's place among the part's objects.
    pub order: usize,
    pub name: String,
    pub anchor: Anchor,
    pub chart: ChartSpace,
}

/// What a shape's `spPr` and `xdr:style` say.
#[derive(Clone, Debug, Default)]
pub struct ShapeProps {
    pub geometry: Option<ShapeGeometry>,
    pub fill: Option<Fill>,
    pub line: Option<Line>,
    pub style: Option<ShapeStyle>,
    pub effects: Option<EffectList>,
}

#[derive(Clone, Debug)]
pub enum ShapeKind {
    /// `xdr:sp`, with its text body.
    Shape {
        props: ShapeProps,
        text: Option<Box<TextBody>>,
    },
    /// `xdr:cxnSp`.
    Connector { props: ShapeProps },
    /// `xdr:pic` inside a group (a picture of its own anchor is a
    /// [`SheetPicture`]); None when its image does not read.
    Picture {
        props: ShapeProps,
        picture: Option<Box<Picture>>,
    },
    /// `xdr:grpSp`: its fill is what `a:grpFill` children take.
    Group {
        fill: Option<Fill>,
        effects: Option<EffectList>,
        children: Vec<DrawnShape>,
    },
}

#[derive(Clone, Debug)]
pub struct DrawnShape {
    pub name: String,
    /// `a:xfrm` in points; a group's children are placed in its child
    /// space by theirs.
    pub xfrm: Option<Xfrm>,
    pub kind: ShapeKind,
}

/// A shape, connector or group with its own anchor.
#[derive(Clone, Debug)]
pub struct SheetShape {
    /// The anchor's place among the part's objects.
    pub order: usize,
    pub anchor: Anchor,
    pub shape: DrawnShape,
}

/// Groups nested deeper than this are left out, so a malicious file cannot
/// exhaust the stack.
const MAX_GROUP_DEPTH: usize = 32;

const CHART_URI: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";

/// The printed charts of a drawing part: chart frames (`graphicFrame`)
/// whose chart part reads. Hidden frames and those not printed with the
/// sheet are left out.
pub fn read_charts<R: Read + Seek>(
    pkg: &Package<R>,
    part: &str,
) -> Result<Vec<SheetChart>, opc::Error> {
    let Some(xml) = pkg.text(part)? else {
        return Ok(Vec::new());
    };
    let Ok(doc) = opc::parse_xml(part, &xml) else {
        return Ok(Vec::new());
    };
    let rels = pkg.relationships(part)?;
    let mut out = Vec::new();
    for (order, node) in doc
        .root_element()
        .children()
        .filter(|n| n.is_element())
        .enumerate()
    {
        let Some(anchor) = parse_anchor(node) else {
            continue;
        };
        let printed = prints(node);
        let Some(frame) = child(node, "graphicFrame") else {
            continue;
        };
        let nv = child(frame, "nvGraphicFramePr").and_then(|n| child(n, "cNvPr"));
        let hidden = nv
            .and_then(|n| attr(n, "hidden"))
            .is_some_and(|v| v == "1" || v == "true");
        if !printed || hidden {
            continue;
        }
        let Some(data) = child(frame, "graphic").and_then(|g| child(g, "graphicData")) else {
            continue;
        };
        if attr(data, "uri") != Some(CHART_URI) {
            continue;
        }
        let Some(id) = child(data, "chart").and_then(|c| {
            c.attributes()
                .find(|a| a.name() == "id")
                .map(|a| a.value().to_string())
        }) else {
            continue;
        };
        let Some(target) = rels.iter().find(|r| r.id == id && !r.external) else {
            continue;
        };
        let Some(chart_xml) = pkg.text(&target.target)? else {
            continue;
        };
        let Ok(chart_doc) = opc::parse_xml(&target.target, &chart_xml) else {
            continue;
        };
        out.push(SheetChart {
            order,
            name: nv
                .and_then(|n| attr(n, "name"))
                .unwrap_or_default()
                .to_string(),
            anchor,
            chart: ChartSpace::parse(chart_doc.root_element()),
        });
    }
    Ok(out)
}

/// The printed pictures of a drawing part. Hidden pictures, pictures not
/// printed with the sheet and formats `Picture` cannot read are left out.
pub fn read_pictures<R: Read + Seek>(
    pkg: &Package<R>,
    part: &str,
) -> Result<Vec<SheetPicture>, opc::Error> {
    let Some(xml) = pkg.text(part)? else {
        return Ok(Vec::new());
    };
    let Ok(doc) = opc::parse_xml(part, &xml) else {
        return Ok(Vec::new());
    };
    let rels = pkg.relationships(part)?;
    let mut media: HashMap<String, Option<Picture>> = HashMap::new();
    let mut out = Vec::new();
    for (order, node) in doc
        .root_element()
        .children()
        .filter(|n| n.is_element())
        .enumerate()
    {
        let Some(anchor) = parse_anchor(node) else {
            continue;
        };
        let printed = child(node, "clientData")
            .and_then(|c| attr(c, "fPrintsWithSheet"))
            .is_none_or(|v| v != "0" && v != "false");
        let Some(pic) = child(node, "pic") else {
            continue;
        };
        let nv = child(pic, "nvPicPr").and_then(|n| child(n, "cNvPr"));
        let hidden = nv
            .and_then(|n| attr(n, "hidden"))
            .is_some_and(|v| v == "1" || v == "true");
        if !printed || hidden {
            continue;
        }
        let Some(fill) = child(pic, "blipFill") else {
            continue;
        };
        // The vector picture first, then its raster fallback.
        let mut picture = None;
        for id in drawingml::picture::find_blip_embeds(fill) {
            let Some(target) = rels
                .iter()
                .find(|r| r.id == id && !r.external)
                .map(|r| r.target.clone())
            else {
                continue;
            };
            if !media.contains_key(&target) {
                let p = pkg.bytes(&target)?.and_then(Picture::from_bytes);
                media.insert(target.clone(), p);
            }
            if let Some(p) = media.get(&target).cloned().flatten() {
                picture = Some(p);
                break;
            }
        }
        let Some(picture) = picture else {
            continue;
        };
        out.push(SheetPicture {
            order,
            name: nv
                .and_then(|n| attr(n, "name"))
                .unwrap_or_default()
                .to_string(),
            anchor,
            picture: picture.with_blip_props(fill),
            effects: child(pic, "spPr").and_then(EffectList::parse_in),
            style: child(pic, "style").map(ShapeStyle::parse),
        });
    }
    Ok(out)
}

/// Whether an anchor prints with the sheet (`clientData @fPrintsWithSheet`).
fn prints(anchor: El) -> bool {
    child(anchor, "clientData")
        .and_then(|c| attr(c, "fPrintsWithSheet"))
        .is_none_or(|v| v != "0" && v != "false")
}

fn hidden(c_nv_pr: Option<El>) -> bool {
    c_nv_pr
        .and_then(|n| attr(n, "hidden"))
        .is_some_and(|v| v == "1" || v == "true")
}

/// The printed shapes, connectors and groups of a drawing part. Hidden
/// ones and those not printed with the sheet are left out; so are the
/// hidden members of a group.
pub fn read_shapes<R: Read + Seek>(
    pkg: &Package<R>,
    part: &str,
) -> Result<Vec<SheetShape>, opc::Error> {
    let Some(xml) = pkg.text(part)? else {
        return Ok(Vec::new());
    };
    let Ok(doc) = opc::parse_xml(part, &xml) else {
        return Ok(Vec::new());
    };
    let rels = pkg.relationships(part)?;
    let mut media: HashMap<String, Option<Picture>> = HashMap::new();
    let mut failure = None;
    // A picture in a shape (a group's `xdr:pic`, a `blipFill`): the vector
    // picture first, then its raster fallback.
    let mut pictures = |fill: El| -> Option<Picture> {
        for id in drawingml::picture::find_blip_embeds(fill) {
            let Some(target) = rels
                .iter()
                .find(|r| r.id == id && !r.external)
                .map(|r| r.target.clone())
            else {
                continue;
            };
            if !media.contains_key(&target) {
                let p = match pkg.bytes(&target) {
                    Ok(b) => b.and_then(Picture::from_bytes),
                    Err(e) => {
                        failure.get_or_insert(e);
                        None
                    }
                };
                media.insert(target.clone(), p);
            }
            if let Some(p) = media.get(&target).cloned().flatten() {
                return Some(p.with_blip_props(fill));
            }
        }
        None
    };
    let mut out = Vec::new();
    for (order, node) in doc
        .root_element()
        .children()
        .filter(|n| n.is_element())
        .enumerate()
    {
        let Some(anchor) = parse_anchor(node) else {
            continue;
        };
        if !prints(node) {
            continue;
        }
        let Some(shape) = node
            .children()
            .filter(|n| n.is_element())
            .filter(|n| matches!(n.tag_name().name(), "sp" | "cxnSp" | "grpSp"))
            .find_map(|n| read_shape(n, &mut pictures, 0))
        else {
            continue;
        };
        out.push(SheetShape {
            order,
            anchor,
            shape,
        });
    }
    match failure {
        Some(e @ opc::Error::TooLarge { .. }) => Err(e),
        _ => Ok(out),
    }
}

fn read_shape(
    node: El,
    pictures: &mut drawingml::props::PictureSource,
    depth: usize,
) -> Option<DrawnShape> {
    let name = node.tag_name().name();
    let (nv_name, pr_name) = match name {
        "sp" => ("nvSpPr", "spPr"),
        "cxnSp" => ("nvCxnSpPr", "spPr"),
        "pic" => ("nvPicPr", "spPr"),
        "grpSp" => ("nvGrpSpPr", "grpSpPr"),
        _ => return None,
    };
    let c_nv_pr = child(node, nv_name).and_then(|n| child(n, "cNvPr"));
    if hidden(c_nv_pr) {
        return None;
    }
    let pr = child(node, pr_name);
    let xfrm = pr.and_then(|p| child(p, "xfrm")).map(Xfrm::parse);
    let kind = if name == "grpSp" {
        if depth >= MAX_GROUP_DEPTH {
            return None;
        }
        ShapeKind::Group {
            fill: pr.and_then(|p| Fill::parse_in(p, pictures)),
            effects: pr.and_then(EffectList::parse_in),
            children: node
                .children()
                .filter(|n| n.is_element())
                .filter_map(|n| read_shape(n, pictures, depth + 1))
                .collect(),
        }
    } else {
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
            "sp" => ShapeKind::Shape {
                props,
                text: child(node, "txBody").map(|t| Box::new(TextBody::parse(t))),
            },
            "cxnSp" => ShapeKind::Connector { props },
            _ => ShapeKind::Picture {
                props,
                picture: child(node, "blipFill")
                    .and_then(&mut *pictures)
                    .map(Box::new),
            },
        }
    };
    Some(DrawnShape {
        name: c_nv_pr
            .and_then(|c| attr(c, "name"))
            .unwrap_or_default()
            .to_string(),
        xfrm,
        kind,
    })
}

fn emu(node: El, name: &str) -> Option<f32> {
    let v: f64 = attr(node, name)?.trim().parse().ok()?;
    v.is_finite()
        .then(|| (v / EMU_PER_POINT).clamp(-1e7, 1e7) as f32)
}

fn number<T: std::str::FromStr>(node: El, name: &'static str) -> Option<T> {
    child(node, name)?.text()?.trim().parse().ok()
}

fn marker(node: El) -> Option<Marker> {
    let off = |name| {
        let v: f64 = number(node, name).unwrap_or(0.0);
        if v.is_finite() {
            (v / EMU_PER_POINT).clamp(-1e7, 1e7) as f32
        } else {
            0.0
        }
    };
    Some(Marker {
        col: number::<u32>(node, "col")?.min(crate::refs::MAX_COLS - 1),
        col_off: off("colOff"),
        row: number::<u32>(node, "row")?.min(crate::refs::MAX_ROWS - 1),
        row_off: off("rowOff"),
    })
}

fn size(node: El) -> Option<(f32, f32)> {
    let ext = child(node, "ext")?;
    Some((emu(ext, "cx")?.max(0.0), emu(ext, "cy")?.max(0.0)))
}

fn parse_anchor(node: El) -> Option<Anchor> {
    match node.tag_name().name() {
        "twoCellAnchor" => Some(Anchor::TwoCell {
            from: marker(child(node, "from")?)?,
            to: marker(child(node, "to")?)?,
        }),
        "oneCellAnchor" => Some(Anchor::OneCell {
            from: marker(child(node, "from")?)?,
            size: size(node)?,
        }),
        "absoluteAnchor" => {
            let pos = child(node, "pos")?;
            Some(Anchor::Absolute {
                at: (emu(pos, "x")?, emu(pos, "y")?),
                size: size(node)?,
            })
        }
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const NS: &str = r#"xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    #[test]
    fn anchors() {
        let xml = format!(
            r#"<xdr:wsDr {NS}>
  <xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>254000</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>12700</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to></xdr:twoCellAnchor>
  <xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>x</xdr:colOff><xdr:row>99999999</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="914400" cy="457200"/></xdr:oneCellAnchor>
  <xdr:absoluteAnchor><xdr:pos x="12700" y="25400"/><xdr:ext cx="1e400" cy="0"/></xdr:absoluteAnchor>
  <xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col></xdr:from></xdr:twoCellAnchor>
</xdr:wsDr>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let got: Vec<Option<Anchor>> = doc
            .root_element()
            .children()
            .filter(|n| n.is_element())
            .map(parse_anchor)
            .collect();
        assert_eq!(
            got[0],
            Some(Anchor::TwoCell {
                from: Marker {
                    col: 1,
                    col_off: 20.0,
                    row: 2,
                    row_off: 1.0
                },
                to: Marker {
                    col: 3,
                    col_off: 0.0,
                    row: 9,
                    row_off: 0.0
                },
            })
        );
        let Some(Anchor::OneCell { from, size }) = got[1] else {
            panic!("{:?}", got[1]);
        };
        assert_eq!(
            (from.col_off, from.row, size),
            (0.0, crate::refs::MAX_ROWS - 1, (72.0, 36.0))
        );
        assert_eq!(got[2], None, "an infinite size is dropped");
        assert_eq!(got[3], None);
    }

    #[test]
    fn shapes_and_groups() {
        let xml = format!(
            r#"<xdr:wsDr {NS}><xdr:grpSp>
  <xdr:nvGrpSpPr><xdr:cNvPr id="5" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>
  <xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="127000" cy="127000"/><a:chOff x="0" y="0"/><a:chExt cx="254000" cy="254000"/></a:xfrm></xdr:grpSpPr>
  <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="R"/><xdr:cNvSpPr/></xdr:nvSpPr>
    <xdr:spPr><a:xfrm rot="1800000"><a:off x="12700" y="0"/><a:ext cx="25400" cy="12700"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    <xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>
    <xdr:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr sz="1100"/><a:t>Oi</a:t></a:r></a:p></xdr:txBody></xdr:sp>
  <xdr:sp><xdr:nvSpPr><xdr:cNvPr id="3" name="Oculta" hidden="1"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp>
  <xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="4" name="C"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr><xdr:spPr><a:ln w="38100"/></xdr:spPr></xdr:cxnSp>
</xdr:grpSp></xdr:wsDr>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let group = doc.root_element().first_element_child().unwrap();
        let mut no_pictures = |_: El| None;
        let shape = read_shape(group, &mut no_pictures, 0).unwrap();
        let ShapeKind::Group { children, .. } = &shape.kind else {
            panic!("{:?}", shape.kind);
        };
        assert_eq!(shape.xfrm.unwrap().child, Some([0.0, 0.0, 20.0, 20.0]));
        let names: Vec<&str> = children.iter().map(|c| c.name.as_str()).collect();
        assert_eq!(names, ["R", "C"], "the hidden member is left out");
        let ShapeKind::Shape { props, text } = &children[0].kind else {
            panic!("{:?}", children[0].kind);
        };
        let x = children[0].xfrm.unwrap();
        assert_eq!((x.x, x.w, x.h, x.rotation), (1.0, 2.0, 1.0, 30.0));
        assert!(props.geometry.is_some() && props.style.is_some());
        assert_eq!(text.as_ref().map(|t| t.paragraphs.len()), Some(1));
        let ShapeKind::Connector { props } = &children[1].kind else {
            panic!("{:?}", children[1].kind);
        };
        assert_eq!(props.line.as_ref().and_then(|l| l.width), Some(3.0));
        // Deeper than the limit, a group is left out.
        assert!(read_shape(group, &mut no_pictures, MAX_GROUP_DEPTH).is_none());
    }
}
