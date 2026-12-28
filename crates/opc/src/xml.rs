//! Small helpers over roxmltree for the SpreadsheetML and
//! PresentationML readers. Elements are matched by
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
    rel_attr(node, "id")
}

/// `r:<name>` (`r:id`, `r:dm` …), whatever the relationships namespace.
pub fn rel_attr<'a>(node: El<'a, '_>, name: &str) -> Option<&'a str> {
    node.attributes()
        .find(|a| {
            a.name() == name
                && a.namespace()
                    .is_some_and(|ns| ns.ends_with("relationships"))
        })
        .map(|a| a.value())
}

/// A finite number attribute.
pub fn f64_attr(node: El, name: &str) -> Option<f64> {
    attr(node, name)?
        .trim()
        .parse::<f64>()
        .ok()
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
