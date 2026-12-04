//! `a:prstGeom` and `a:custGeom` read into a [`ShapeGeometry`]. Copied from
//! docxide-pdf `src/docx/textbox.rs` (`parse_shape_geometry`, `parse_avlst`,
//! `parse_custom_geometry`, `parse_path_commands`, `collect_dml_points`).

use crate::geometry::{FormulaOp, PathFill};
use crate::model::{
    CustomGeometry, CustomGuideDef, CustomPathCommand, CustomPathDef, ShapeGeometry,
};
use crate::xml::{DML_NS, dml};

fn dml_children<'a, 'i: 'a>(
    node: roxmltree::Node<'a, 'i>,
    name: &'static str,
) -> impl Iterator<Item = roxmltree::Node<'a, 'i>> {
    node.children()
        .filter(move |n| n.has_tag_name((DML_NS, name)))
}

fn collect_dml_points(parent: roxmltree::Node) -> Vec<(String, String)> {
    dml_children(parent, "pt")
        .map(|pt| {
            (
                pt.attribute("x").unwrap_or("0").to_string(),
                pt.attribute("y").unwrap_or("0").to_string(),
            )
        })
        .collect()
}

/// The geometry under a shape's properties (`spPr`): `a:prstGeom` or
/// `a:custGeom`; None without either (a placeholder inherits its own).
pub fn parse_geometry(sp_pr: roxmltree::Node) -> Option<ShapeGeometry> {
    if let Some(prst_geom) = dml(sp_pr, "prstGeom") {
        let preset = prst_geom.attribute("prst").unwrap_or("rect").to_string();
        let adjustments = parse_avlst(prst_geom);
        return Some(ShapeGeometry {
            preset: Some(preset),
            adjustments,
            custom: None,
        });
    }
    let cust_geom = dml(sp_pr, "custGeom")?;
    Some(ShapeGeometry {
        preset: None,
        adjustments: Vec::new(),
        custom: Some(parse_custom_geometry(cust_geom)),
    })
}

/// `a:avLst`: the adjustments given as `val <n>`.
pub fn parse_avlst(parent: roxmltree::Node) -> Vec<(String, i64)> {
    let Some(avlst) = dml(parent, "avLst") else {
        return Vec::new();
    };
    dml_children(avlst, "gd")
        .filter_map(|gd| {
            let name = gd.attribute("name")?.to_string();
            let fmla = gd.attribute("fmla")?;
            let val = fmla.strip_prefix("val ")?.trim().parse::<i64>().ok()?;
            Some((name, val))
        })
        .collect()
}

fn parse_custom_geometry(cust_geom: roxmltree::Node) -> CustomGeometry {
    let adjust_defaults = parse_avlst(cust_geom);

    let guides = dml(cust_geom, "gdLst")
        .map(|gdlst| {
            dml_children(gdlst, "gd")
                .filter_map(|gd| {
                    let name = gd.attribute("name")?.to_string();
                    let fmla = gd.attribute("fmla")?;
                    let parts: Vec<&str> = fmla.split_whitespace().collect();
                    let op = FormulaOp::from_str(parts.first()?)?;
                    let x = parts.get(1).unwrap_or(&"").to_string();
                    let y = parts.get(2).unwrap_or(&"").to_string();
                    let z = parts.get(3).unwrap_or(&"").to_string();
                    Some(CustomGuideDef { name, op, x, y, z })
                })
                .collect()
        })
        .unwrap_or_default();

    // A path size of zero or less would divide by zero: use the shape's.
    let size = |path: roxmltree::Node, name: &str| {
        path.attribute(name)
            .and_then(|v| v.parse::<i64>().ok())
            .filter(|&v| v > 0)
    };
    let paths = dml(cust_geom, "pathLst")
        .map(|path_lst| {
            dml_children(path_lst, "path")
                .map(|path| {
                    let fill = match path.attribute("fill") {
                        Some("none") => PathFill::None,
                        _ => PathFill::Norm,
                    };
                    let stroke = !matches!(path.attribute("stroke"), Some("0" | "false"));
                    CustomPathDef {
                        commands: parse_path_commands(path),
                        w: size(path, "w"),
                        h: size(path, "h"),
                        fill,
                        stroke,
                    }
                })
                .collect()
        })
        .unwrap_or_default();

    CustomGeometry {
        adjust_defaults,
        guides,
        paths,
    }
}

fn parse_path_commands(path: roxmltree::Node) -> Vec<CustomPathCommand> {
    let mut commands = Vec::new();
    for child in path
        .children()
        .filter(|n| n.tag_name().namespace() == Some(DML_NS))
    {
        match child.tag_name().name() {
            "moveTo" => {
                if let Some((x, y)) = collect_dml_points(child).into_iter().next() {
                    commands.push(CustomPathCommand::MoveTo { x, y });
                }
            }
            "lnTo" => {
                if let Some((x, y)) = collect_dml_points(child).into_iter().next() {
                    commands.push(CustomPathCommand::LineTo { x, y });
                }
            }
            "arcTo" => {
                commands.push(CustomPathCommand::ArcTo {
                    wr: child.attribute("wR").unwrap_or("0").to_string(),
                    hr: child.attribute("hR").unwrap_or("0").to_string(),
                    st_ang: child.attribute("stAng").unwrap_or("0").to_string(),
                    sw_ang: child.attribute("swAng").unwrap_or("0").to_string(),
                });
            }
            "cubicBezTo" => {
                let pts = collect_dml_points(child);
                if pts.len() == 3 {
                    commands.push(CustomPathCommand::CubicBezTo {
                        x1: pts[0].0.clone(),
                        y1: pts[0].1.clone(),
                        x2: pts[1].0.clone(),
                        y2: pts[1].1.clone(),
                        x3: pts[2].0.clone(),
                        y3: pts[2].1.clone(),
                    });
                }
            }
            "quadBezTo" => {
                let pts = collect_dml_points(child);
                if pts.len() == 2 {
                    commands.push(CustomPathCommand::QuadBezTo {
                        x1: pts[0].0.clone(),
                        y1: pts[0].1.clone(),
                        x2: pts[1].0.clone(),
                        y2: pts[1].1.clone(),
                    });
                }
            }
            "close" => {
                commands.push(CustomPathCommand::Close);
            }
            _ => {}
        }
    }
    commands
}

#[cfg(test)]
mod tests {
    use super::*;

    fn geometry(inner: &str) -> Option<ShapeGeometry> {
        let xml = format!(
            r#"<p:spPr xmlns:p="urn:p" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{inner}</p:spPr>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        parse_geometry(doc.root_element())
    }

    #[test]
    fn preset_with_adjustments() {
        let g = geometry(
            r#"<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 40000"/><a:gd name="bad" fmla="*/ 1 2 3"/></a:avLst></a:prstGeom>"#,
        )
        .unwrap();
        assert_eq!(g.preset.as_deref(), Some("roundRect"));
        assert_eq!(g.adjustments, vec![("adj".to_string(), 40000)]);
        assert!(geometry("").is_none());
    }

    #[test]
    fn freeform_and_degenerate_path_size() {
        let g = geometry(
            r#"<a:custGeom><a:pathLst><a:path w="0" h="100" fill="none" stroke="0"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="5"/></a:lnTo><a:cubicBezTo><a:pt x="1" y="1"/></a:cubicBezTo><a:close/></a:path></a:pathLst></a:custGeom>"#,
        )
        .unwrap();
        let custom = g.custom.unwrap();
        let path = &custom.paths[0];
        assert_eq!(path.w, None);
        assert_eq!(path.h, Some(100));
        assert_eq!(path.fill, PathFill::None);
        assert!(!path.stroke);
        // The cubic with one point is dropped.
        assert_eq!(path.commands.len(), 3);
    }
}
