//! A sheet's drawing part (`xl/drawings/drawingN.xml`): the pictures and
//! charts and where they are anchored. Shapes and groups are not read yet.

use std::collections::HashMap;
use std::io::{Read, Seek};

use drawingml::Picture;
use drawingml::chart::ChartSpace;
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
    pub name: String,
    pub anchor: Anchor,
    pub picture: Picture,
}

#[derive(Clone, Debug)]
pub struct SheetChart {
    pub name: String,
    pub anchor: Anchor,
    pub chart: ChartSpace,
}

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
    for node in doc.root_element().children().filter(|n| n.is_element()) {
        let Some(anchor) = parse_anchor(node) else {
            continue;
        };
        let printed = child(node, "clientData")
            .and_then(|c| attr(c, "fPrintsWithSheet"))
            .is_none_or(|v| v != "0" && v != "false");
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
    for node in doc.root_element().children().filter(|n| n.is_element()) {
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
            name: nv
                .and_then(|n| attr(n, "name"))
                .unwrap_or_default()
                .to_string(),
            anchor,
            picture: picture.with_blip_props(fill),
        });
    }
    Ok(out)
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
}
