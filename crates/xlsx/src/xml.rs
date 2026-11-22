//! Small helpers over roxmltree for SpreadsheetML. Elements are matched by
//! local name, so transitional and strict namespaces read alike.

use roxmltree::Node;

pub type El<'a, 'i> = Node<'a, 'i>;

pub fn children<'a, 'i>(node: El<'a, 'i>, name: &'static str) -> impl Iterator<Item = El<'a, 'i>> {
    node.children()
        .filter(move |n| n.is_element() && n.tag_name().name() == name)
}

pub fn child<'a, 'i>(node: El<'a, 'i>, name: &'static str) -> Option<El<'a, 'i>> {
    children(node, name).next()
}

/// An attribute without a namespace.
pub fn attr<'a>(node: El<'a, '_>, name: &str) -> Option<&'a str> {
    node.attributes()
        .find(|a| a.namespace().is_none() && a.name() == name)
        .map(|a| a.value())
}

/// `r:id`, whatever the relationships namespace (transitional or strict).
pub fn rel_id<'a>(node: El<'a, '_>) -> Option<&'a str> {
    node.attributes()
        .find(|a| {
            a.name() == "id"
                && a.namespace()
                    .is_some_and(|ns| ns.ends_with("relationships"))
        })
        .map(|a| a.value())
}

pub fn u32_attr(node: El, name: &str) -> Option<u32> {
    attr(node, name)?.trim().parse().ok()
}

pub fn i32_attr(node: El, name: &str) -> Option<i32> {
    attr(node, name)?.trim().parse().ok()
}

/// A finite number attribute.
pub fn f64_attr(node: El, name: &str) -> Option<f64> {
    attr(node, name)?
        .trim()
        .parse::<f64>()
        .ok()
        .filter(|v| v.is_finite())
}

pub fn f32_attr(node: El, name: &str) -> Option<f32> {
    f64_attr(node, name)
        .map(|v| v as f32)
        .filter(|v| v.is_finite())
}

/// An `xsd:boolean` attribute: `1`/`true` or `0`/`false`.
pub fn bool_attr(node: El, name: &str) -> Option<bool> {
    match attr(node, name)?.trim() {
        "1" | "true" => Some(true),
        "0" | "false" => Some(false),
        _ => None,
    }
}

/// A `CT_BooleanProperty` child (`<b/>`, `<b val="0"/>`): present means on
/// unless `val` says otherwise.
pub fn flag(node: El, name: &'static str) -> bool {
    child(node, name).is_some_and(|n| bool_attr(n, "val").unwrap_or(true))
}

/// The `val` attribute of a child element.
pub fn child_val<'a>(node: El<'a, '_>, name: &'static str) -> Option<&'a str> {
    attr(child(node, name)?, "val")
}

/// The text of an element, with ST_Xstring escapes (`_x000D_`) decoded.
pub fn text(node: El) -> String {
    unescape(node.text().unwrap_or(""))
}

/// Decode `_xHHHH_` escapes: `_x000A_` is a line feed, `_x005F_` a literal
/// underscore (so `_x005F_x000A_` stays `_x000A_`).
pub fn unescape(s: &str) -> String {
    if !s.contains("_x") {
        return s.to_string();
    }
    let mut out = String::with_capacity(s.len());
    let mut rest = s;
    while let Some(i) = rest.find("_x") {
        out.push_str(&rest[..i]);
        let tail = &rest[i..];
        let decoded = tail
            .get(2..6)
            .filter(|h| h.bytes().all(|b| b.is_ascii_hexdigit()))
            .filter(|_| tail.as_bytes().get(6) == Some(&b'_'))
            .and_then(|h| u32::from_str_radix(h, 16).ok())
            .and_then(char::from_u32);
        match decoded {
            Some(ch) => {
                out.push(ch);
                rest = &tail[7..];
            }
            None => {
                out.push_str("_x");
                rest = &tail[2..];
            }
        }
    }
    out.push_str(rest);
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unescapes_xstrings() {
        assert_eq!(unescape("a_x000D__x000A_b"), "a\r\nb");
        assert_eq!(unescape("_x005F_x000A_"), "_x000A_");
        assert_eq!(unescape("_x12_ _xZZZZ_ _x"), "_x12_ _xZZZZ_ _x");
        assert_eq!(unescape("_xD800_"), "_xD800_");
    }
}
