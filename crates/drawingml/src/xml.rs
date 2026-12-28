//! XML helpers for DrawingML: the namespace, child lookup and unit readers.
//! Copied from docxide-pdf `src/docx/xml.rs` (and `parse_hex_color` from
//! `src/docx/mod.rs`).

pub const DML_NS: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";

/// EMUs per point.
pub const EMU_PER_PT: f32 = 12700.0;

/// The first child element `a:<name>`.
pub fn dml<'a>(node: roxmltree::Node<'a, 'a>, name: &str) -> Option<roxmltree::Node<'a, 'a>> {
    node.children().find(|n| n.has_tag_name((DML_NS, name)))
}

/// A numeric attribute; `None` when absent or unparsable.
pub fn f32_attr<'n, 'm>(
    node: roxmltree::Node,
    attr: impl Into<roxmltree::ExpandedName<'n, 'm>>,
) -> Option<f32> {
    node.attribute(attr)
        .and_then(|v| v.parse::<f32>().ok())
        .filter(|v| v.is_finite())
}

/// An EMU attribute in points; `None` when absent.
pub fn emu_attr_opt<'n, 'm>(
    node: roxmltree::Node,
    attr: impl Into<roxmltree::ExpandedName<'n, 'm>>,
) -> Option<f32> {
    f32_attr(node, attr).map(|v| v / EMU_PER_PT)
}

/// An EMU attribute in points; 0 when absent.
pub fn emu_attr(node: roxmltree::Node, attr: &str) -> f32 {
    emu_attr_opt(node, attr).unwrap_or(0.0)
}

/// A DrawingML angle attribute (60000ths of a degree) in degrees.
pub fn angle_attr<'n, 'm>(
    node: roxmltree::Node,
    attr: impl Into<roxmltree::ExpandedName<'n, 'm>>,
) -> Option<f32> {
    f32_attr(node, attr).map(|v| v / 60_000.0)
}

/// A DrawingML percentage attribute (`ST_Percentage` as 1/1000 of a percent)
/// as a fraction.
pub fn frac_attr<'n, 'm>(
    node: roxmltree::Node,
    attr: impl Into<roxmltree::ExpandedName<'n, 'm>>,
) -> Option<f32> {
    f32_attr(node, attr).map(|v| v / 100_000.0)
}

/// `RRGGBB` as bytes; `None` for `auto` or anything that is not six hex digits.
pub fn parse_hex_color(val: &str) -> Option<[u8; 3]> {
    if val.len() != 6 || !val.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    let v = u32::from_str_radix(val, 16).ok()?;
    Some([(v >> 16) as u8, (v >> 8) as u8, v as u8])
}

/// Whether `xml` has more tags, or deeper, than allowed. Asked before parsing:
/// roxmltree makes room for every tag first, and its readers recurse.
pub fn too_complex(xml: &str, max_tags: usize, max_depth: usize) -> bool {
    let bytes = xml.as_bytes();
    let (mut at, mut depth, mut tags) = (0, 0usize, 0usize);
    let past = |from: usize, end: &str| xml[from..].find(end).map(|i| from + i + end.len());
    while let Some(open) = bytes[at..].iter().position(|&b| b == b'<') {
        let start = at + open;
        let rest = &bytes[start..];
        let skipped = if rest.starts_with(b"<!--") {
            past(start, "-->")
        } else if rest.starts_with(b"<![CDATA[") {
            past(start, "]]>")
        } else if rest.starts_with(b"<?") {
            past(start, "?>")
        } else {
            let mut quote = None;
            let Some(len) = rest.iter().position(|&b| {
                match quote {
                    Some(q) if q == b => quote = None,
                    None if b == b'"' || b == b'\'' => quote = Some(b),
                    _ => {}
                }
                b == b'>' && quote.is_none()
            }) else {
                break;
            };
            tags += 1;
            if rest.starts_with(b"</") {
                depth = depth.saturating_sub(1);
            } else if rest[len - 1] != b'/' {
                depth += 1;
            }
            if depth > max_depth || tags > max_tags {
                return true;
            }
            Some(start + len + 1)
        };
        // Cut short: the parser rejects it.
        let Some(next) = skipped else { break };
        at = next;
    }
    false
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn hex_colors() {
        assert_eq!(parse_hex_color("4472C4"), Some([0x44, 0x72, 0xC4]));
        assert_eq!(parse_hex_color("auto"), None);
        assert_eq!(parse_hex_color("+12345"), None);
        assert_eq!(parse_hex_color("12345"), None);
    }

    #[test]
    fn units() {
        let xml = r#"<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="12700" ang="5400000" pos="50000" bad="x"/>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let n = doc.root_element();
        assert_eq!(emu_attr(n, "w"), 1.0);
        assert_eq!(angle_attr(n, "ang"), Some(90.0));
        assert_eq!(frac_attr(n, "pos"), Some(0.5));
        assert_eq!(f32_attr(n, "bad"), None);
        assert_eq!(emu_attr(n, "missing"), 0.0);
    }
}
