//! The shaded paths of the preset shapes: a path whose `fill` is `darken`,
//! `lighten` (or their `Less` forms) is filled with the shape's colour made
//! darker or lighter, as the side of a cube or the top of a can.
//!
//! The table comes from `presetShapeDefinitions.xml` (ECMA-376, the copy in
//! `crates/docx-pdf/tools/data/`): the generated `geometry/definitions.rs`
//! keeps those paths as `Norm`. The factors were measured on PowerPoint's
//! export (docs/MEASUREMENTS.md, "Formas"): from accent1 156082, `lighten`
//! gives 73A0B4, `lightenLess` 437F9B and `darkenLess` 114D69 (the factors
//! below land within one unit of each channel).

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Shade {
    Darken,
    DarkenLess,
    Lighten,
    LightenLess,
}

impl Shade {
    /// The colour of a path shaded from `rgb`: darkened by scaling each
    /// sRGB channel (0.6 and 0.8), lightened by mixing it with white (40 %
    /// and 20 %).
    pub fn apply(self, rgb: [u8; 3]) -> [u8; 3] {
        let (scale, white) = match self {
            Shade::Darken => (0.6, 0.0),
            Shade::DarkenLess => (0.8, 0.0),
            Shade::Lighten => (0.6, 0.4),
            Shade::LightenLess => (0.8, 0.2),
        };
        rgb.map(|c| {
            (f32::from(c) * scale + 255.0 * white)
                .round()
                .clamp(0.0, 255.0) as u8
        })
    }
}

/// The shade of path `index` (from 0, in the preset's `pathLst` order) of a
/// preset shape; None for a path filled plainly (or not at all).
pub fn path_shade(preset: &str, index: usize) -> Option<Shade> {
    use Shade::*;
    let shades: &[(usize, Shade)] = match preset {
        "actionButtonBackPrevious"
        | "actionButtonBeginning"
        | "actionButtonEnd"
        | "actionButtonForwardNext"
        | "actionButtonHelp"
        | "actionButtonMovie"
        | "actionButtonReturn"
        | "actionButtonSound" => &[(1, Darken)],
        "actionButtonDocument" | "actionButtonHome" => &[(1, DarkenLess), (2, Darken)],
        "actionButtonInformation" => &[(1, Darken), (2, Lighten)],
        "bevel" => &[(1, LightenLess), (2, DarkenLess), (3, Lighten), (4, Darken)],
        "can" => &[(1, Lighten)],
        "cube" => &[(1, DarkenLess), (2, LightenLess)],
        "curvedDownArrow" | "curvedLeftArrow" | "curvedRightArrow" | "curvedUpArrow"
        | "ellipseRibbon" | "ellipseRibbon2" | "foldedCorner" | "horizontalScroll"
        | "leftRightRibbon" | "ribbon" | "ribbon2" | "smileyFace" | "verticalScroll" => {
            &[(1, DarkenLess)]
        }
        _ => &[],
    };
    shades.iter().find(|(i, _)| *i == index).map(|(_, s)| *s)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn measured_shades() {
        let accent1 = [0x15, 0x60, 0x82];
        let near = |shade: Shade, office: [u8; 3]| {
            let ours = shade.apply(accent1);
            assert!(
                ours.iter().zip(office).all(|(&a, b)| a.abs_diff(b) <= 1),
                "{shade:?}: {ours:02X?} vs {office:02X?}"
            );
        };
        near(Shade::Lighten, [0x73, 0xA0, 0xB4]);
        near(Shade::LightenLess, [0x43, 0x7F, 0x9B]);
        near(Shade::DarkenLess, [0x11, 0x4D, 0x69]);
        assert_eq!(path_shade("can", 1), Some(Shade::Lighten));
        assert_eq!(path_shade("can", 0), None);
        assert_eq!(path_shade("rect", 1), None);
    }
}
