//! DrawingML colours: `srgbClr`/`schemeClr`/`prstClr` with their transforms
//! (`lumMod`, `tint`, `shade`, …), and the colour operators on a content
//! stream. Copied from docxide-pdf `src/docx/color.rs` and `src/pdf/color.rs`.

use pdf_out::canvas::Content;

use crate::theme::Theme;
use crate::xml::{DML_NS, dml, emu_attr_opt, f32_attr, frac_attr, parse_hex_color};

/// Set fill color from an RGB byte array.
pub fn fill_rgb(content: &mut Content, [r, g, b]: [u8; 3]) {
    content.set_fill_rgb(r as f32 / 255.0, g as f32 / 255.0, b as f32 / 255.0);
}

/// Set stroke color from an RGB byte array.
pub fn stroke_rgb(content: &mut Content, [r, g, b]: [u8; 3]) {
    content.set_stroke_rgb(r as f32 / 255.0, g as f32 / 255.0, b as f32 / 255.0);
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct ColorTransforms {
    pub lum_mod: Option<f32>,
    pub lum_off: Option<f32>,
    pub sat_mod: Option<f32>,
    pub tint: Option<f32>,
    pub shade: Option<f32>,
    /// Hue offset in 60,000ths of a degree (SmartArt per-shape color variation)
    pub hue_off: Option<f32>,
    /// Saturation offset in 1/1000ths of a percent
    pub sat_off: Option<f32>,
}

/// The transform children of a colour element (`a:schemeClr`, `a:prstClr`, …).
pub fn parse_color_transforms(color: roxmltree::Node) -> ColorTransforms {
    let mut t = ColorTransforms::default();
    for child in color
        .children()
        .filter(|n| n.tag_name().namespace() == Some(DML_NS))
    {
        let val = frac_attr(child, "val");
        // hueOff/satOff use raw integer units, not the /100_000 scaling
        let raw_val = f32_attr(child, "val");
        match child.tag_name().name() {
            "lumMod" => t.lum_mod = val,
            "lumOff" => t.lum_off = val,
            "satMod" => t.sat_mod = val,
            "tint" => t.tint = val,
            "shade" => t.shade = val,
            "hueOff" => t.hue_off = raw_val,
            "satOff" => t.sat_off = raw_val,
            _ => {}
        }
    }
    t
}

pub fn apply_color_transforms(base: [u8; 3], t: &ColorTransforms) -> [u8; 3] {
    let mut color = base;
    // tint and shade work in linear RGB: Excel's TintAndShade 0.4 and -0.25
    // on accent1 156082 export AAB6C1 and 115472 (docs/MEASUREMENTS.md);
    // per sRGB channel they would be 729FB4 and 0F4861.
    if let Some(tint) = t.tint {
        color = map_linear(color, |c| c * tint + (1.0 - tint));
    }
    if let Some(shade) = t.shade {
        color = map_linear(color, |c| c * shade);
    }
    if let Some(sat_mod) = t.sat_mod
        && (sat_mod - 1.0).abs() > 0.001
    {
        let (h, s, l) = rgb_to_hsl(color);
        color = hsl_to_rgb(h, (s * f64::from(sat_mod)).clamp(0.0, 1.0), l);
    }
    // lumMod/lumOff act on HSL luminance (ECMA-376 20.1.2.3.20/21): Office's
    // "Accent 1, Darker 25%" of 4472C4 is 2F5597, not the per-channel 335593.
    if t.lum_mod.is_some() || t.lum_off.is_some() {
        let m = f64::from(t.lum_mod.unwrap_or(1.0));
        let o = f64::from(t.lum_off.unwrap_or(0.0));
        let (h, s, l) = rgb_to_hsl(color);
        color = hsl_to_rgb(h, s, (l * m + o).clamp(0.0, 1.0));
    }
    // HSL offsets (used by SmartArt for per-shape color variation)
    if t.hue_off.is_some() || t.sat_off.is_some() {
        let (h, s, l) = rgb_to_hsl(color);
        // hueOff is in 60,000ths of a degree; convert to 0..1 range
        let h2 = if let Some(ho) = t.hue_off {
            (h + f64::from(ho) / (360.0 * 60_000.0)).rem_euclid(1.0)
        } else {
            h
        };
        // satOff is in 1/1000ths of a percent; convert to 0..1 range
        let s2 = if let Some(so) = t.sat_off {
            (s + f64::from(so) / 100_000.0).clamp(0.0, 1.0)
        } else {
            s
        };
        color = hsl_to_rgb(h2, s2, l);
    }
    color
}

fn srgb_to_linear(c: u8) -> f32 {
    let s = f32::from(c) / 255.0;
    if s <= 0.04045 {
        s / 12.92
    } else {
        ((s + 0.055) / 1.055).powf(2.4)
    }
}

fn linear_to_srgb(l: f32) -> u8 {
    let l = l.clamp(0.0, 1.0);
    let s = if l <= 0.003_130_8 {
        l * 12.92
    } else {
        1.055 * l.powf(1.0 / 2.4) - 0.055
    };
    (s * 255.0).round().clamp(0.0, 255.0) as u8
}

/// Apply `f` to each channel in linear RGB.
fn map_linear(color: [u8; 3], f: impl Fn(f32) -> f32) -> [u8; 3] {
    color.map(|c| linear_to_srgb(f(srgb_to_linear(c))))
}

/// The colour-scheme slot a `schemeClr @val` names: the text/background
/// aliases map to the dark/light slots.
pub fn resolve_theme_color_key(scheme_name: &str) -> &str {
    match scheme_name {
        "tx1" => "dk1",
        "tx2" => "dk2",
        "bg1" => "lt1",
        "bg2" => "lt2",
        other => other,
    }
}

/// Resolve a DrawingML color child (srgbClr or schemeClr with transforms).
pub fn resolve_dml_color(parent: roxmltree::Node, theme: &Theme) -> Option<[u8; 3]> {
    if let Some(srgb) = dml(parent, "srgbClr") {
        return srgb.attribute("val").and_then(parse_hex_color);
    }
    if let Some(scheme) = dml(parent, "schemeClr") {
        let val = scheme.attribute("val")?;
        let theme_key = resolve_theme_color_key(val);
        let base = *theme.colors.get(theme_key)?;
        let transforms = parse_color_transforms(scheme);
        return Some(apply_color_transforms(base, &transforms));
    }
    if let Some(prst) = dml(parent, "prstClr") {
        let base = preset_color_rgb(prst.attribute("val")?)?;
        let transforms = parse_color_transforms(prst);
        return Some(apply_color_transforms(base, &transforms));
    }
    None
}

/// Map an OOXML `ST_PresetColorVal` name to an RGB triple. Covers the common
/// presets. Unknown names return None so the caller can fall back rather than
/// guess.
pub fn preset_color_rgb(name: &str) -> Option<[u8; 3]> {
    Some(match name {
        "black" => [0, 0, 0],
        "white" => [255, 255, 255],
        "red" => [255, 0, 0],
        "green" => [0, 128, 0],
        "blue" => [0, 0, 255],
        "yellow" => [255, 255, 0],
        "cyan" | "aqua" => [0, 255, 255],
        "magenta" | "fuchsia" => [255, 0, 255],
        "gray" | "grey" => [128, 128, 128],
        "ltGray" | "lightGray" | "lightGrey" => [211, 211, 211],
        "dkGray" | "darkGray" | "darkGrey" => [169, 169, 169],
        "silver" => [192, 192, 192],
        "orange" => [255, 165, 0],
        "purple" => [128, 0, 128],
        "brown" => [165, 42, 42],
        "pink" => [255, 192, 203],
        "gold" => [255, 215, 0],
        "navy" => [0, 0, 128],
        "teal" => [0, 128, 128],
        "lime" => [0, 255, 0],
        "maroon" => [128, 0, 0],
        "olive" => [128, 128, 0],
        "darkRed" => [139, 0, 0],
        "darkGreen" => [0, 100, 0],
        "darkBlue" => [0, 0, 139],
        _ => return None,
    })
}

/// Extract solid fill color from a shape/text properties node.
pub fn parse_solid_fill(sp_pr: roxmltree::Node, theme: &Theme) -> Option<[u8; 3]> {
    let fill = dml(sp_pr, "solidFill")?;
    resolve_dml_color(fill, theme)
}

/// Parse an `a:ln` stroke node into (color, width-in-points). `a:noFill` → None;
/// width defaults to 0.75pt when the `w` attribute is absent.
pub fn parse_line_stroke(ln: roxmltree::Node, theme: &Theme) -> Option<([u8; 3], f32)> {
    if dml(ln, "noFill").is_some() {
        return None;
    }
    let color = parse_solid_fill(ln, theme)?;
    let width = emu_attr_opt(ln, "w").unwrap_or(0.75);
    Some((color, width))
}

// HSL in f64: Office rounds exact halves up (lumMod 50% of 156082 has a red
// of exactly 10.5 and exports 0B), which f32 noise turns into 10.4999.
fn rgb_to_hsl(c: [u8; 3]) -> (f64, f64, f64) {
    let r = f64::from(c[0]) / 255.0;
    let g = f64::from(c[1]) / 255.0;
    let b = f64::from(c[2]) / 255.0;
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let l = (max + min) / 2.0;
    if (max - min).abs() < f64::EPSILON {
        return (0.0, 0.0, l);
    }
    let d = max - min;
    let s = if l > 0.5 {
        d / (2.0 - max - min)
    } else {
        d / (max + min)
    };
    let h = if (max - r).abs() < f64::EPSILON {
        ((g - b) / d + if g < b { 6.0 } else { 0.0 }) / 6.0
    } else if (max - g).abs() < f64::EPSILON {
        ((b - r) / d + 2.0) / 6.0
    } else {
        ((r - g) / d + 4.0) / 6.0
    };
    (h, s, l)
}

fn hsl_to_rgb(h: f64, s: f64, l: f64) -> [u8; 3] {
    // The tiny bias keeps an exact half that lost an ulp rounding up.
    let byte = |v: f64| (v * 255.0 + 1e-9).round().clamp(0.0, 255.0) as u8;
    if s.abs() < f64::EPSILON {
        let v = byte(l);
        return [v, v, v];
    }
    let q = if l < 0.5 {
        l * (1.0 + s)
    } else {
        l + s - l * s
    };
    let p = 2.0 * l - q;
    let hue_to_rgb = |t: f64| -> f64 {
        let t = ((t % 1.0) + 1.0) % 1.0;
        if t < 1.0 / 6.0 {
            p + (q - p) * 6.0 * t
        } else if t < 1.0 / 2.0 {
            q
        } else if t < 2.0 / 3.0 {
            p + (q - p) * (2.0 / 3.0 - t) * 6.0
        } else {
            p
        }
    };
    [
        byte(hue_to_rgb(h + 1.0 / 3.0)),
        byte(hue_to_rgb(h)),
        byte(hue_to_rgb(h - 1.0 / 3.0)),
    ]
}

#[cfg(test)]
mod tests {
    use super::*;

    fn theme() -> Theme {
        let mut t = Theme::default();
        t.colors.insert("dk1".into(), [0, 0, 0]);
        t.colors.insert("lt1".into(), [255, 255, 255]);
        t.colors.insert("accent1".into(), [0x44, 0x72, 0xC4]);
        t
    }

    fn color(fill_xml: &str) -> Option<[u8; 3]> {
        let xml = format!(
            r#"<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">{fill_xml}</a:solidFill>"#
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        resolve_dml_color(doc.root_element(), &theme())
    }

    #[test]
    fn scheme_aliases_and_srgb() {
        assert_eq!(color(r#"<a:schemeClr val="tx1"/>"#), Some([0, 0, 0]));
        assert_eq!(color(r#"<a:schemeClr val="bg1"/>"#), Some([255, 255, 255]));
        assert_eq!(color(r#"<a:srgbClr val="FF0000"/>"#), Some([255, 0, 0]));
        assert_eq!(color(r#"<a:schemeClr val="accent6"/>"#), None);
        assert_eq!(color(r#"<a:prstClr val="navy"/>"#), Some([0, 0, 128]));
    }

    #[test]
    fn office_palette_variants() {
        // The Office colour picker's variants of accent1 4472C4 (Office
        // 2013-2022 theme), as Excel and PowerPoint show them.
        let variant = |lum_mod: u32, lum_off: u32| {
            color(&format!(
                r#"<a:schemeClr val="accent1"><a:lumMod val="{lum_mod}"/><a:lumOff val="{lum_off}"/></a:schemeClr>"#
            ))
        };
        assert_eq!(variant(75000, 0), Some([0x2F, 0x55, 0x97])); // darker 25%
        assert_eq!(variant(50000, 0), Some([0x20, 0x38, 0x64])); // darker 50%
        assert_eq!(variant(60000, 40000), Some([0x8F, 0xAA, 0xDC])); // lighter 40%
        assert_eq!(variant(40000, 60000), Some([0xB4, 0xC7, 0xE7])); // lighter 60%
        assert_eq!(variant(20000, 80000), Some([0xDA, 0xE3, 0xF3])); // lighter 80%
    }

    #[test]
    fn tint_and_shade_in_linear_rgb() {
        // Excel 16.0.17932, accent1 156082 (xlsx/probe-theme-colors).
        let accent1 = [0x15, 0x60, 0x82];
        let shade = ColorTransforms {
            shade: Some(0.75),
            ..Default::default()
        };
        assert_eq!(apply_color_transforms(accent1, &shade), [0x11, 0x54, 0x72]);
        let tint = ColorTransforms {
            tint: Some(0.6),
            ..Default::default()
        };
        assert_eq!(apply_color_transforms(accent1, &tint), [0xAA, 0xB6, 0xC1]);
        // The ends: tint 0 is white, shade 0 black.
        let white = ColorTransforms {
            tint: Some(0.0),
            ..Default::default()
        };
        assert_eq!(apply_color_transforms(accent1, &white), [255; 3]);
    }

    #[test]
    fn brightness_of_the_2023_theme() {
        // Excel's Brightness on accent1 156082 (xlsx/probe-theme-colors).
        let accent1 = [0x15, 0x60, 0x82];
        let lum = |m: f32, o: Option<f32>| {
            apply_color_transforms(
                accent1,
                &ColorTransforms {
                    lum_mod: Some(m),
                    lum_off: o,
                    ..Default::default()
                },
            )
        };
        assert_eq!(lum(0.5, None), [0x0B, 0x30, 0x41]);
        assert_eq!(lum(0.75, None), [0x10, 0x48, 0x62]);
        assert_eq!(lum(0.6, Some(0.4)), [0x46, 0xB1, 0xE1]);
        assert_eq!(lum(0.4, Some(0.6)), [0x83, 0xCB, 0xEB]);
        assert_eq!(lum(0.2, Some(0.8)), [0xC1, 0xE5, 0xF5]);
    }

    #[test]
    fn line_stroke() {
        let xml = r#"<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" w="25400"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:ln>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        assert_eq!(
            parse_line_stroke(doc.root_element(), &theme()),
            Some(([0x44, 0x72, 0xC4], 2.0))
        );
        let none = r#"<a:ln xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:noFill/></a:ln>"#;
        let doc = roxmltree::Document::parse(none).unwrap();
        assert_eq!(parse_line_stroke(doc.root_element(), &theme()), None);
    }
}
