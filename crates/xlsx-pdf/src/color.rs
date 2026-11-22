//! SpreadsheetML colours (`CT_Color`) resolved to RGB: theme slots in
//! Excel's order, the legacy indexed palette, and Excel's tint.
//!
//! The tint is applied in HLS on Windows' 0–240 scale (`ColorRGBToHLS`):
//! against the 36 tinted accents Excel exported in `xlsx/probe-theme-colors`
//! (docs/MEASUREMENTS.md) it is within 2/255 on every channel, the closest
//! of the variants tried; none matched exactly.

use drawingml::Theme;
use xlsx::{Color, ColorKind, Styles};

/// The legacy 64-colour palette (`indexed` 0–63).
const PALETTE: [u32; 64] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, //
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, //
    0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080, //
    0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, //
    0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF, //
    0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99, //
    0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696, //
    0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
];

/// Theme slots by `theme` index: Excel swaps the light and dark pairs
/// relative to the scheme's order.
const THEME_SLOTS: [&str; 12] = [
    "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

fn rgb(v: u32) -> [u8; 3] {
    [(v >> 16) as u8, (v >> 8) as u8, v as u8]
}

/// What `auto` and the system colours stand for where the colour is used.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Role {
    /// Text and borders: automatic is black.
    Foreground,
    /// Fills: automatic is white.
    Background,
}

/// `color` as RGB; `None` (no colour given) is the role's automatic colour.
pub fn resolve(color: Option<&Color>, role: Role, styles: &Styles, theme: &Theme) -> [u8; 3] {
    let auto = match role {
        Role::Foreground => [0, 0, 0],
        Role::Background => [255, 255, 255],
    };
    let Some(color) = color else {
        return auto;
    };
    let base = match color.kind {
        ColorKind::Auto => auto,
        ColorKind::Argb([_, r, g, b]) => [r, g, b],
        ColorKind::Theme(i) => THEME_SLOTS
            .get(i as usize)
            .and_then(|slot| theme.colors.get(*slot))
            .copied()
            .unwrap_or(auto),
        ColorKind::Indexed(i) => match i {
            64 => [0, 0, 0],
            65 => [255, 255, 255],
            _ => styles
                .indexed_colors
                .as_ref()
                .and_then(|p| p.get(i as usize))
                .map(|[_, r, g, b]| [*r, *g, *b])
                .or_else(|| PALETTE.get(i as usize).map(|v| rgb(*v)))
                .unwrap_or(auto),
        },
    };
    if color.tint == 0.0 {
        base
    } else {
        tint(base, color.tint)
    }
}

const HLS_MAX: f64 = 240.0;

/// Excel's tint: lightness scaled toward black (`t` < 0) or white, in HLS
/// with each component rounded to the 0–240 scale.
pub fn tint(c: [u8; 3], t: f64) -> [u8; 3] {
    let [r, g, b] = c.map(|v| f64::from(v) / 255.0);
    let (h, l, s) = rgb_to_hls(r, g, b);
    let (h, s) = ((h * HLS_MAX).round(), (s * HLS_MAX).round());
    let l = (l * HLS_MAX).round();
    let l = if t < 0.0 {
        l * (1.0 + t)
    } else {
        l * (1.0 - t) + HLS_MAX * t
    };
    let (r, g, b) = hls_to_rgb(h / HLS_MAX, l.round() / HLS_MAX, s / HLS_MAX);
    [r, g, b].map(|v| (v * 255.0).round().clamp(0.0, 255.0) as u8)
}

fn rgb_to_hls(r: f64, g: f64, b: f64) -> (f64, f64, f64) {
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let l = (max + min) / 2.0;
    if max == min {
        return (0.0, l, 0.0);
    }
    let d = max - min;
    let s = if l <= 0.5 {
        d / (max + min)
    } else {
        d / (2.0 - max - min)
    };
    let h = if max == r {
        (g - b) / d
    } else if max == g {
        2.0 + (b - r) / d
    } else {
        4.0 + (r - g) / d
    };
    ((h / 6.0).rem_euclid(1.0), l, s)
}

fn hls_to_rgb(h: f64, l: f64, s: f64) -> (f64, f64, f64) {
    if s == 0.0 {
        return (l, l, l);
    }
    let m2 = if l <= 0.5 {
        l * (1.0 + s)
    } else {
        l + s - l * s
    };
    let m1 = 2.0 * l - m2;
    let v = |hue: f64| {
        let hue = hue.rem_euclid(1.0);
        if hue < 1.0 / 6.0 {
            m1 + (m2 - m1) * hue * 6.0
        } else if hue < 0.5 {
            m2
        } else if hue < 2.0 / 3.0 {
            m1 + (m2 - m1) * (2.0 / 3.0 - hue) * 6.0
        } else {
            m1
        }
    };
    (v(h + 1.0 / 3.0), v(h), v(h - 1.0 / 3.0))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// docs/MEASUREMENTS.md, "SpreadsheetML": accent1–6 at each tint.
    #[test]
    fn tints_within_two_of_excel() {
        let base = [0x156082, 0xE97132, 0x196B24, 0x0F9ED5, 0xA02B93, 0x4EA72E];
        let table: [(f64, [u32; 6]); 6] = [
            (
                -0.499984740745262,
                [0x0B3040, 0x7E350E, 0x0D3512, 0x074F69, 0x51154A, 0x275317],
            ),
            (
                -0.249977111117893,
                [0x104861, 0xBE5014, 0x12501A, 0x0C769E, 0x782170, 0x3C7D22],
            ),
            (
                0.249977111117893,
                [0x229ACE, 0xEE9564, 0x2BB73D, 0x38BEF1, 0xCE4AC1, 0x73CE51],
            ),
            (
                0.399_975_585_192_419_2,
                [0x44B3E1, 0xF1A983, 0x47D359, 0x61CBF3, 0xD86DCD, 0x8ED973],
            ),
            (
                0.599_993_896_298_104_8,
                [0x83CCEB, 0xF7C7AC, 0x83E28E, 0x94DCF8, 0xE49EDD, 0xB5E6A2],
            ),
            (
                0.799_981_688_894_314_4,
                [0xC0E6F5, 0xFBE2D5, 0xC1F0C8, 0xCAEDFB, 0xF2CEEF, 0xDAF2D0],
            ),
        ];
        for (t, row) in table {
            for (b, want) in base.iter().zip(row) {
                let got = tint(rgb(*b), t);
                let want = rgb(want);
                for k in 0..3 {
                    assert!(
                        got[k].abs_diff(want[k]) <= 2,
                        "{b:06X} tint {t}: {got:?} vs {want:?}"
                    );
                }
            }
        }
    }

    #[test]
    fn slots_palette_and_auto() {
        let mut theme = Theme::default();
        theme.colors.insert("lt1".into(), [1, 2, 3]);
        theme.colors.insert("accent1".into(), [4, 5, 6]);
        let styles = Styles::default();
        let c = |kind| Color { kind, tint: 0.0 };
        let r = |kind, role| resolve(Some(&c(kind)), role, &styles, &theme);
        assert_eq!(r(ColorKind::Theme(0), Role::Foreground), [1, 2, 3]);
        assert_eq!(r(ColorKind::Theme(4), Role::Foreground), [4, 5, 6]);
        assert_eq!(r(ColorKind::Theme(99), Role::Background), [255, 255, 255]);
        assert_eq!(r(ColorKind::Indexed(10), Role::Background), [255, 0, 0]);
        assert_eq!(r(ColorKind::Indexed(64), Role::Background), [0, 0, 0]);
        assert_eq!(r(ColorKind::Auto, Role::Foreground), [0, 0, 0]);
        assert_eq!(resolve(None, Role::Background, &styles, &theme), [255; 3]);
    }
}
