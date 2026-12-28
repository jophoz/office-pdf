//! Placeholders (roadmap P3): which layout and master placeholder a slide's
//! placeholder inherits from, and the shape it makes with what they give.
//!
//! A slide's placeholder finds its layout's by `idx` (a title has none:
//! idx 0), then by type; a layout's finds its master's by type only, the
//! master having one placeholder of each kind (`title`, `body`, `dt`,
//! `ftr`, `sldNum`): a centred title is a title there, and a subtitle,
//! object, table, chart or picture placeholder a body. probe-text-inheritance
//! slide 4 shows the `idx` matching: the two bodies of "Two Content" land in
//! their own columns.

use crate::shapes::{Placeholder, Shape, ShapeKind, ShapeProps};
use crate::{Presentation, Slide};

/// The kind of placeholder a master holds for `kind` (`p:ph @type`, None
/// for `obj`).
pub fn master_kind(kind: Option<&str>) -> &'static str {
    match kind {
        Some("title" | "ctrTitle") => "title",
        Some("dt") => "dt",
        Some("ftr") => "ftr",
        Some("sldNum") => "sldNum",
        Some("hdr") => "hdr",
        _ => "body",
    }
}

fn placeholders(shapes: &[Shape]) -> impl Iterator<Item = (&Shape, &Placeholder)> {
    crate::shapes::flatten(shapes)
        .into_iter()
        .filter_map(|s| Some((s, s.placeholder.as_ref()?)))
}

/// The layout placeholder a slide's `ph` inherits from: the same `idx`
/// (the same kind first, when several share it), else the same kind.
pub fn layout_placeholder<'a>(ph: &Placeholder, layout: &'a [Shape]) -> Option<&'a Shape> {
    let index = ph.index.unwrap_or(0);
    let key = master_kind(ph.kind.as_deref());
    let same_index: Vec<(&Shape, &Placeholder)> = placeholders(layout)
        .filter(|(_, p)| p.index.unwrap_or(0) == index)
        .collect();
    same_index
        .iter()
        .find(|(_, p)| master_kind(p.kind.as_deref()) == key)
        .or(same_index.first())
        .map(|(s, _)| *s)
        .or_else(|| {
            placeholders(layout)
                .find(|(_, p)| master_kind(p.kind.as_deref()) == key)
                .map(|(s, _)| s)
        })
}

/// The master placeholder of a layout placeholder's kind.
pub fn master_placeholder<'a>(ph: &Placeholder, master: &'a [Shape]) -> Option<&'a Shape> {
    let key = master_kind(ph.kind.as_deref());
    placeholders(master)
        .find(|(_, p)| master_kind(p.kind.as_deref()) == key)
        .map(|(s, _)| s)
}

/// What a slide's shape inherits from: its layout placeholder and master
/// placeholder (both None for a shape that is not a placeholder).
#[derive(Clone, Copy, Debug, Default)]
pub struct Sources<'a> {
    pub layout: Option<&'a Shape>,
    pub master: Option<&'a Shape>,
}

impl<'a> Sources<'a> {
    /// The inherited shapes, nearest first.
    pub fn iter(&self) -> impl Iterator<Item = &'a Shape> {
        [self.layout, self.master].into_iter().flatten()
    }
}

fn props(shape: &Shape) -> Option<&ShapeProps> {
    match &shape.kind {
        ShapeKind::Shape { props }
        | ShapeKind::Connector { props }
        | ShapeKind::Picture { props, .. } => Some(props),
        _ => None,
    }
}

impl Presentation {
    /// The layout and master placeholders `shape`, one of `slide`'s, fills.
    pub fn sources<'a>(&'a self, slide: &Slide, shape: &Shape) -> Sources<'a> {
        let Some(ph) = &shape.placeholder else {
            return Sources::default();
        };
        let layout = self
            .layout_of(slide)
            .and_then(|l| layout_placeholder(ph, &l.shapes));
        // The master is reached through the layout's placeholder, whose kind
        // may differ from the slide's (a body over an `obj`).
        let kind = layout.and_then(|l| l.placeholder.as_ref()).unwrap_or(ph);
        let master = self
            .master_of(slide)
            .and_then(|m| master_placeholder(kind, &m.shapes));
        Sources { layout, master }
    }

    /// `shape` as it shows on `slide`: a placeholder takes the transform,
    /// geometry, fill, outline and style it leaves out from its layout's
    /// placeholder, then its master's; its outline lies over theirs.
    pub fn resolved_shape(&self, slide: &Slide, shape: &Shape) -> Shape {
        let sources = self.sources(slide, shape);
        let mut out = shape.clone();
        for source in sources.iter() {
            if out.xfrm.is_none() {
                out.xfrm = source.xfrm;
            }
            let (Some(base), Some(own)) = (props(source), props_mut(&mut out)) else {
                continue;
            };
            if own.geometry.is_none() {
                own.geometry = base.geometry.clone();
            }
            if own.fill.is_none() {
                own.fill = base.fill.clone();
            }
            own.line = match (own.line.take(), &base.line) {
                (Some(line), Some(base)) => Some(line.over(base)),
                (line, base) => line.or_else(|| base.clone()),
            };
            if own.style.is_none() {
                own.style = base.style.clone();
            }
            if own.effects.is_none() {
                own.effects = base.effects.clone();
            }
        }
        out
    }
}

fn props_mut(shape: &mut Shape) -> Option<&mut ShapeProps> {
    match &mut shape.kind {
        ShapeKind::Shape { props }
        | ShapeKind::Connector { props }
        | ShapeKind::Picture { props, .. } => Some(props),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn ph(id: u32, kind: Option<&str>, index: Option<u32>) -> Shape {
        Shape {
            id,
            name: String::new(),
            hidden: false,
            placeholder: Some(Placeholder {
                kind: kind.map(String::from),
                index,
            }),
            xfrm: None,
            kind: ShapeKind::Shape {
                props: ShapeProps::default(),
            },
            text: None,
            diagram: false,
            text_box: None,
        }
    }

    fn key(kind: Option<&str>, index: Option<u32>) -> Placeholder {
        Placeholder {
            kind: kind.map(String::from),
            index,
        }
    }

    #[test]
    fn layout_by_index_then_by_kind() {
        let layout = [
            ph(1, Some("title"), None),
            ph(2, None, Some(1)),
            ph(3, None, Some(2)),
            ph(4, Some("ftr"), Some(11)),
        ];
        let find = |k| layout_placeholder(&k, &layout).map(|s| s.id);
        assert_eq!(find(key(Some("title"), None)), Some(1));
        assert_eq!(find(key(None, Some(2))), Some(3));
        // A body by idx matches the layout's object placeholder.
        assert_eq!(find(key(Some("body"), Some(1))), Some(2));
        // An idx the layout lacks: the kind decides.
        assert_eq!(find(key(Some("ftr"), Some(99))), Some(4));
        assert_eq!(find(key(Some("ctrTitle"), Some(7))), Some(1));
        assert_eq!(find(key(Some("sldNum"), Some(12))), None);
    }

    #[test]
    fn master_by_kind() {
        let master = [
            ph(1, Some("title"), None),
            ph(2, Some("body"), Some(1)),
            ph(3, Some("dt"), Some(2)),
        ];
        let find = |k| master_placeholder(&k, &master).map(|s| s.id);
        assert_eq!(find(key(Some("ctrTitle"), None)), Some(1));
        assert_eq!(find(key(Some("subTitle"), Some(1))), Some(2));
        assert_eq!(find(key(None, Some(13))), Some(2));
        assert_eq!(find(key(Some("pic"), Some(3))), Some(2));
        assert_eq!(find(key(Some("dt"), Some(10))), Some(3));
        assert_eq!(find(key(Some("ftr"), Some(11))), None);
    }
}
