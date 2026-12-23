//! Slide backgrounds (`p:cSld/p:bg`, roadmap P5).
//!
//! A slide without its own background shows its layout's, and a layout
//! without one its master's. `showMasterSp="0"` hides the master's and
//! layout's shapes, never the background (probe-backgrounds, slide 10).

use drawingml::props::{Color, Fill, PictureSource, StyleRef};

use crate::xml::{El, attr, child};

#[derive(Clone, Debug)]
pub enum Background {
    /// `p:bgPr`: a fill of its own.
    Fill(Fill),
    /// `p:bgRef`: a fill of the theme's (`idx` 1001 and up picks from the
    /// background fill styles), its `phClr` the given colour.
    Reference(StyleRef),
}

impl Background {
    /// The `p:bg` of a part's root element (`p:sld`, `p:sldLayout`,
    /// `p:sldMaster`); None without one, or with one that holds nothing
    /// this reader knows.
    pub fn read(root: El, pictures: &mut PictureSource) -> Option<Self> {
        let bg = child(child(root, "cSld")?, "bg")?;
        if let Some(props) = child(bg, "bgPr") {
            return Fill::parse_in(props, pictures).map(Background::Fill);
        }
        let reference = child(bg, "bgRef")?;
        Some(Background::Reference(StyleRef {
            index: attr(reference, "idx")
                .and_then(|v| v.trim().parse().ok())
                .unwrap_or(0),
            color: Color::parse_in(reference),
        }))
    }
}
