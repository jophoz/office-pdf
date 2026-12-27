//! Pictures of headers and footers (`&G`). The sheet's `legacyDrawingHF`
//! is a VML drawing with one picture shape per section, named after it:
//! `LH`, `CH`, `RH` (header), `LF`, `CF`, `RF` (footer), with `FIRST` or
//! `EVEN` after the name for the first and even pages' headers
//! (`xlsx/probe-header-pictures`).

use std::collections::HashMap;
use std::io::{Read, Seek};

use drawingml::Picture;
use opc::Package;
use roxmltree::Node;

const VML_NS: &str = "urn:schemas-microsoft-com:vml";
const OFFICE_NS: &str = "urn:schemas-microsoft-com:office:office";
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// One section's picture.
#[derive(Clone, Debug)]
pub struct HeaderPicture {
    /// The section, as the shape names it: `CH`, `LF`, `RHFIRST`, …
    pub section: String,
    /// The size the shape gives it, in points.
    pub width: f32,
    pub height: f32,
    pub picture: Picture,
}

/// Whether `id` names a header or footer section.
fn is_section(id: &str) -> bool {
    let base = id
        .strip_suffix("FIRST")
        .or_else(|| id.strip_suffix("EVEN"))
        .unwrap_or(id);
    matches!(base, "LH" | "CH" | "RH" | "LF" | "CF" | "RF")
}

/// A VML length (`2in`, `36pt`, `48px`, `1.5cm`) in points.
fn length(v: &str) -> Option<f32> {
    let v = v.trim();
    let split = v.find(|c: char| c.is_ascii_alphabetic()).unwrap_or(v.len());
    let (num, unit) = v.split_at(split);
    let n: f32 = num.trim().parse().ok()?;
    let pt = match unit {
        "pt" => n,
        "in" => n * 72.0,
        "cm" => n * 72.0 / 2.54,
        "mm" => n * 72.0 / 25.4,
        "pc" => n * 12.0,
        // No unit: pixels at 96 dpi, as `px`.
        "px" | "" => n * 0.75,
        _ => return None,
    };
    (pt.is_finite() && pt > 0.0).then_some(pt)
}

/// A crop fraction: `0.25`, or `16384f` in 65536ths.
fn fraction(v: &str) -> Option<f32> {
    let v = v.trim();
    let f = match v.strip_suffix('f') {
        Some(n) => n.parse::<f32>().ok()? / 65536.0,
        None => v.parse::<f32>().ok()?,
    };
    f.is_finite().then_some(f)
}

/// The sections' pictures of a VML drawing part: shapes of a section with
/// a size and an image `Picture` reads. Anything else is left out.
pub fn read<R: Read + Seek>(
    pkg: &Package<R>,
    part: &str,
) -> Result<Vec<HeaderPicture>, opc::Error> {
    let Some(xml) = pkg.text(part)? else {
        return Ok(Vec::new());
    };
    let Ok(doc) = opc::parse_xml(part, &xml) else {
        return Ok(Vec::new());
    };
    let rels = pkg.relationships(part)?;
    let mut media: HashMap<String, Option<Picture>> = HashMap::new();
    let mut out: Vec<HeaderPicture> = Vec::new();
    let vml = |n: &Node, name: &str| n.is_element() && n.tag_name() == (VML_NS, name).into();
    for shape in doc.descendants().filter(|n| vml(n, "shape")) {
        let Some(section) = shape.attribute("id").filter(|id| is_section(id)) else {
            continue;
        };
        if out.iter().any(|p| p.section == section) {
            continue;
        }
        let style: HashMap<&str, &str> = shape
            .attribute("style")
            .unwrap_or_default()
            .split(';')
            .filter_map(|kv| kv.split_once(':'))
            .map(|(k, v)| (k.trim(), v.trim()))
            .collect();
        let (Some(width), Some(height)) = (
            style.get("width").and_then(|v| length(v)),
            style.get("height").and_then(|v| length(v)),
        ) else {
            continue;
        };
        let Some(data) = shape.children().find(|n| vml(n, "imagedata")) else {
            continue;
        };
        let Some(id) = data
            .attribute((OFFICE_NS, "relid"))
            .or_else(|| data.attribute((REL_NS, "id")))
        else {
            continue;
        };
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
        let Some(mut picture) = media.get(&target).cloned().flatten() else {
            continue;
        };
        let crop = ["cropleft", "croptop", "cropright", "cropbottom"]
            .map(|k| data.attribute(k).and_then(fraction).unwrap_or(0.0));
        if crop.iter().any(|&c| c != 0.0) {
            picture.src_rect = Some(crop);
        }
        out.push(HeaderPicture {
            section: section.to_string(),
            width,
            height,
            picture,
        });
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sections_are_named_by_place_and_page() {
        for id in ["LH", "CH", "RF", "CHFIRST", "LFEVEN"] {
            assert!(is_section(id), "{id}");
        }
        for id in ["", "XH", "CHODD", "_x0000_s1025", "FIRST"] {
            assert!(!is_section(id), "{id}");
        }
    }

    #[test]
    fn lengths_and_crops_read_vml_units() {
        assert_eq!(length("2in"), Some(144.0));
        assert_eq!(length("36pt"), Some(36.0));
        assert_eq!(length("48px"), Some(36.0));
        assert_eq!(length("48"), Some(36.0));
        assert_eq!(length("-1pt"), None);
        assert_eq!(length("1em"), None);
        assert_eq!(length("NaNpt"), None);
        assert_eq!(fraction("16384f"), Some(0.25));
        assert_eq!(fraction(".1"), Some(0.1));
        assert_eq!(fraction("x"), None);
    }
}
