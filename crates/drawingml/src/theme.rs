//! The DrawingML theme (`a:theme`): font scheme, colour scheme, fill and line
//! styles. Copied from docxide-pdf `src/docx/theme.rs`, without the WML part
//! (`w:rFonts` theme slots), and reading the theme part's XML instead of the ZIP.
//!
//! Where the part lives: `xl/theme/theme1.xml` from the workbook's `theme`
//! relationship; in a PPTX each slide master has its own theme.

use std::collections::HashMap;

use crate::color::{ColorTransforms, parse_color_transforms};
use crate::xml::{DML_NS, angle_attr, dml, emu_attr, frac_attr, parse_hex_color};

#[derive(Clone, Debug, PartialEq)]
pub struct ThemeGradientStop {
    pub position: f32,
    pub transforms: ColorTransforms,
}

#[derive(Clone, Debug, PartialEq)]
pub enum ThemeFillStyle {
    Solid,
    Gradient {
        stops: Vec<ThemeGradientStop>,
        angle_deg: f32,
    },
}

#[derive(Clone, Debug)]
pub struct Theme {
    /// `a:majorFont/a:latin` (headings).
    pub major: String,
    /// `a:minorFont/a:latin` (body).
    pub minor: String,
    pub major_east_asia: String,
    pub minor_east_asia: String,
    /// Complex-script fonts (`a:cs`).
    pub major_cs: String,
    pub minor_cs: String,
    /// Each group's own `a:ea` (empty when it defers to a script font) and
    /// its `a:font` typefaces by script (`Jpan`, `Hang`, …), for
    /// [`Theme::east_asian_typeface`].
    pub major_ea_own: String,
    pub minor_ea_own: String,
    pub major_scripts: HashMap<String, String>,
    pub minor_scripts: HashMap<String, String>,
    /// `a:clrScheme` by slot name (`dk1`, `lt1`, `accent1`, `hlink`, …).
    pub colors: HashMap<String, [u8; 3]>,
    /// `a:fillStyleLst`, which a shape's `fillRef idx` (1-3) picks.
    pub fill_styles: Vec<ThemeFillStyle>,
    /// `a:lnStyleLst` widths in points, which a shape's `lnRef idx` (1-3) picks.
    pub line_widths: Vec<f32>,
}

impl Default for Theme {
    /// The fonts Office uses when a package has no theme; no colours.
    fn default() -> Self {
        Self {
            major: "Aptos Display".into(),
            minor: "Aptos".into(),
            major_east_asia: String::new(),
            minor_east_asia: String::new(),
            major_cs: String::new(),
            minor_cs: String::new(),
            major_ea_own: String::new(),
            minor_ea_own: String::new(),
            major_scripts: HashMap::new(),
            minor_scripts: HashMap::new(),
            colors: HashMap::new(),
            fill_styles: Vec::new(),
            line_widths: Vec::new(),
        }
    }
}

impl Theme {
    /// Parse a theme part. `east_asia_lang` and `bidi_lang` (e.g. `ja-JP`,
    /// `ar-SA`) choose the `a:font @script` used when `a:ea`/`a:cs` is empty.
    /// Malformed XML gives the default theme.
    pub fn parse(xml: &str, east_asia_lang: Option<&str>, bidi_lang: Option<&str>) -> Self {
        let mut theme = Self::default();
        let Ok(doc) = roxmltree::Document::parse(xml) else {
            log::warn!("theme: malformed XML, using defaults");
            return theme;
        };

        let script = east_asia_lang.and_then(lang_to_script).unwrap_or("Jpan");
        // No bidi language: Office's default complex-script language is Arabic.
        let bidi_script = bidi_lang.and_then(lang_to_script).or(Some("Arab"));

        for node in doc.descendants() {
            if node.tag_name().namespace() != Some(DML_NS) {
                continue;
            }
            match node.tag_name().name() {
                "majorFont" => {
                    if let Some(tf) = dml_typeface(node, "latin") {
                        theme.major = tf.to_string();
                    }
                    theme.major_east_asia = group_typeface(node, "ea", Some(script));
                    theme.major_cs = group_typeface(node, "cs", bidi_script);
                    theme.major_ea_own = group_typeface(node, "ea", None);
                    theme.major_scripts = script_fonts(node);
                }
                "minorFont" => {
                    if let Some(tf) = dml_typeface(node, "latin") {
                        theme.minor = tf.to_string();
                    }
                    theme.minor_east_asia = group_typeface(node, "ea", Some(script));
                    theme.minor_cs = group_typeface(node, "cs", bidi_script);
                    theme.minor_ea_own = group_typeface(node, "ea", None);
                    theme.minor_scripts = script_fonts(node);
                }
                "clrScheme" => {
                    for child in node
                        .children()
                        .filter(|n| n.tag_name().namespace() == Some(DML_NS))
                    {
                        let rgb = dml(child, "srgbClr")
                            .and_then(|n| n.attribute("val"))
                            .or_else(|| dml(child, "sysClr").and_then(|n| n.attribute("lastClr")))
                            .and_then(parse_hex_color);
                        if let Some(rgb) = rgb {
                            theme
                                .colors
                                .insert(child.tag_name().name().to_string(), rgb);
                        }
                    }
                }
                "fillStyleLst" => {
                    for child in node
                        .children()
                        .filter(|n| n.tag_name().namespace() == Some(DML_NS))
                    {
                        match child.tag_name().name() {
                            "solidFill" => theme.fill_styles.push(ThemeFillStyle::Solid),
                            "gradFill" => {
                                if let Some(gs_lst) = dml(child, "gsLst") {
                                    let stops = parse_theme_gradient_stops(gs_lst);
                                    let angle_deg = dml(child, "lin")
                                        .and_then(|lin| angle_attr(lin, "ang"))
                                        .unwrap_or(0.0);
                                    theme
                                        .fill_styles
                                        .push(ThemeFillStyle::Gradient { stops, angle_deg });
                                }
                            }
                            _ => {}
                        }
                    }
                }
                "lnStyleLst" => {
                    theme.line_widths = node
                        .children()
                        .filter(|n| n.has_tag_name((DML_NS, "ln")))
                        .map(|ln| emu_attr(ln, "w"))
                        .collect();
                }
                _ => {}
            }
        }
        theme
    }

    /// The font a theme slot (`minorHAnsi`, `majorEastAsia`, `minorBidi`, …)
    /// names; None when unknown or empty.
    pub fn font_slot(&self, name: &str) -> Option<&str> {
        let font = match name {
            "majorHAnsi" => &self.major,
            "minorHAnsi" => &self.minor,
            "majorEastAsia" => &self.major_east_asia,
            "minorEastAsia" => &self.minor_east_asia,
            "majorBidi" => &self.major_cs,
            "minorBidi" => &self.minor_cs,
            _ => return None,
        };
        Some(font.as_str()).filter(|f| !f.is_empty())
    }

    /// A DrawingML `typeface`: the theme references `+mj-lt`, `+mn-ea`, … map
    /// to the theme fonts; any other name is returned as is. None for an empty
    /// name or a reference to an empty theme font.
    pub fn typeface<'a>(&'a self, typeface: &'a str) -> Option<&'a str> {
        let font = match typeface {
            "+mj-lt" => &self.major,
            "+mn-lt" => &self.minor,
            "+mj-ea" => &self.major_east_asia,
            "+mn-ea" => &self.minor_east_asia,
            "+mj-cs" => &self.major_cs,
            "+mn-cs" => &self.minor_cs,
            other => other,
        };
        Some(font).filter(|f| !f.is_empty())
    }

    /// The East Asian typeface of a run in `lang`: a theme reference
    /// (`+mn-ea`, `+mj-ea`) names the group's `a:ea`, or when that is empty
    /// its `a:font` for the script of `lang` (PowerPoint:
    /// docs/MEASUREMENTS.md "Fonte para o que falta"). None for an empty
    /// result or a language with no script font.
    pub fn east_asian_typeface<'a>(
        &'a self,
        typeface: &'a str,
        lang: Option<&str>,
    ) -> Option<&'a str> {
        let (own, scripts) = match typeface {
            "+mj-ea" => (&self.major_ea_own, &self.major_scripts),
            "+mn-ea" => (&self.minor_ea_own, &self.minor_scripts),
            other => return self.typeface(other),
        };
        Some(own.as_str())
            .filter(|f| !f.is_empty())
            .or_else(|| {
                let script = lang.and_then(lang_to_script)?;
                scripts.get(script).map(String::as_str)
            })
            .filter(|f| !f.is_empty())
    }
}

fn dml_typeface<'a>(node: roxmltree::Node<'a, 'a>, element: &str) -> Option<&'a str> {
    dml(node, element)
        .and_then(|n| n.attribute("typeface"))
        .filter(|tf| !tf.is_empty())
}

/// A theme font group's `ea`/`cs` typeface; an empty one defers to the
/// group's font for `script`.
fn group_typeface<'a>(
    font_group: roxmltree::Node<'a, 'a>,
    element: &str,
    script: Option<&str>,
) -> String {
    dml_typeface(font_group, element)
        .or_else(|| script.and_then(|s| script_font_typeface(font_group, s)))
        .unwrap_or("")
        .to_string()
}

/// A theme font group's `a:font` typefaces by script.
fn script_fonts(font_group: roxmltree::Node) -> HashMap<String, String> {
    font_group
        .children()
        .filter(|n| n.has_tag_name((DML_NS, "font")))
        .filter_map(|n| {
            Some((
                n.attribute("script")?.to_string(),
                n.attribute("typeface")?.to_string(),
            ))
        })
        .collect()
}

fn script_font_typeface<'a>(font_group: roxmltree::Node<'a, 'a>, script: &str) -> Option<&'a str> {
    font_group
        .children()
        .find(|n| n.has_tag_name((DML_NS, "font")) && n.attribute("script") == Some(script))
        .and_then(|n| n.attribute("typeface"))
        .filter(|tf| !tf.is_empty())
}

/// The theme `a:font @script` for a language.
// ponytail: CJK and right-to-left scripts only; add Indic/Thai languages when
// a document uses one
pub fn lang_to_script(lang: &str) -> Option<&'static str> {
    Some(match lang.split('-').next()? {
        "ja" => "Jpan",
        "zh" if lang.contains("TW") => "Hant",
        "zh" => "Hans",
        "ko" => "Hang",
        "ar" | "fa" | "ur" | "ps" | "sd" | "ug" => "Arab",
        "he" | "yi" => "Hebr",
        _ => return None,
    })
}

fn parse_theme_gradient_stops(gs_lst: roxmltree::Node) -> Vec<ThemeGradientStop> {
    gs_lst
        .children()
        .filter(|n| n.has_tag_name((DML_NS, "gs")))
        .map(|gs| {
            let position = frac_attr(gs, "pos").unwrap_or(0.0);
            let transforms = gs
                .descendants()
                .find(|n| n.has_tag_name((DML_NS, "schemeClr")))
                .map(parse_color_transforms)
                .unwrap_or_default();
            ThemeGradientStop {
                position,
                transforms,
            }
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Trimmed from the Office 2013-2022 theme that Excel writes.
    const THEME: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont>
        <a:latin typeface="Calibri Light" panose="020F0302020204030204"/>
        <a:ea typeface=""/><a:cs typeface=""/>
        <a:font script="Jpan" typeface="游ゴシック Light"/>
        <a:font script="Hang" typeface="맑은 고딕"/>
        <a:font script="Arab" typeface="Times New Roman"/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Calibri" panose="020F0502020204030204"/>
        <a:ea typeface=""/><a:cs typeface=""/>
        <a:font script="Jpan" typeface="游ゴシック"/>
        <a:font script="Hang" typeface="맑은 고딕"/>
        <a:font script="Arab" typeface="Arial"/>
      </a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:gradFill rotWithShape="1">
          <a:gsLst>
            <a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs>
            <a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="94000"/></a:schemeClr></a:gs>
          </a:gsLst>
          <a:lin ang="5400000" scaled="0"/>
        </a:gradFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="6350"/><a:ln w="12700"/><a:ln w="19050"/>
      </a:lnStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"#;

    #[test]
    fn parses_office_theme() {
        let t = Theme::parse(THEME, None, None);
        assert_eq!(t.major, "Calibri Light");
        assert_eq!(t.minor, "Calibri");
        // Empty ea/cs fall back to the Jpan and Arab script fonts.
        assert_eq!(t.minor_east_asia, "游ゴシック");
        assert_eq!(t.major_cs, "Times New Roman");
        assert_eq!(t.minor_cs, "Arial");
        assert_eq!(t.colors["dk1"], [0, 0, 0]);
        assert_eq!(t.colors["accent1"], [0x44, 0x72, 0xC4]);
        assert_eq!(t.colors["hlink"], [0x05, 0x63, 0xC1]);
        assert_eq!(t.line_widths, vec![0.5, 1.0, 1.5]);
        assert_eq!(t.fill_styles.len(), 2);
        let ThemeFillStyle::Gradient { stops, angle_deg } = &t.fill_styles[1] else {
            panic!("second fill style should be a gradient");
        };
        assert_eq!(*angle_deg, 90.0);
        assert_eq!(stops.len(), 2);
        assert_eq!(stops[1].position, 1.0);
        assert_eq!(stops[1].transforms.tint, Some(0.94));
    }

    #[test]
    fn east_asian_language_picks_script_font() {
        let t = Theme::parse(THEME, Some("ko-KR"), None);
        assert_eq!(t.minor_east_asia, "맑은 고딕");
    }

    #[test]
    fn east_asian_typeface_follows_the_run_language() {
        let t = Theme::parse(THEME, None, None);
        assert_eq!(
            t.east_asian_typeface("+mn-ea", Some("ja-JP")),
            Some("游ゴシック")
        );
        assert_eq!(
            t.east_asian_typeface("+mn-ea", Some("ko-KR")),
            Some("맑은 고딕")
        );
        assert_eq!(
            t.east_asian_typeface("+mj-ea", Some("ja-JP")),
            Some("游ゴシック Light")
        );
        // No script font for the language: none (the theme has no Hans).
        assert_eq!(t.east_asian_typeface("+mn-ea", Some("zh-CN")), None);
        assert_eq!(t.east_asian_typeface("+mn-ea", Some("en-US")), None);
        assert_eq!(t.east_asian_typeface("+mn-ea", None), None);
        assert_eq!(
            t.east_asian_typeface("MS Mincho", Some("ko-KR")),
            Some("MS Mincho")
        );
    }

    #[test]
    fn typeface_references() {
        let t = Theme::parse(THEME, None, None);
        assert_eq!(t.typeface("+mn-lt"), Some("Calibri"));
        assert_eq!(t.typeface("+mj-lt"), Some("Calibri Light"));
        assert_eq!(t.typeface("+mj-cs"), Some("Times New Roman"));
        assert_eq!(t.typeface("Consolas"), Some("Consolas"));
        assert_eq!(t.typeface(""), None);
        assert_eq!(t.font_slot("minorBidi"), Some("Arial"));
        assert_eq!(t.font_slot("bogus"), None);
    }

    #[test]
    fn malformed_theme_gives_defaults() {
        let t = Theme::parse("<a:theme", None, None);
        assert_eq!(t.minor, "Aptos");
        assert!(t.colors.is_empty());
    }

    #[test]
    fn languages_map_to_theme_scripts() {
        assert_eq!(lang_to_script("ja-JP"), Some("Jpan"));
        assert_eq!(lang_to_script("zh-TW"), Some("Hant"));
        assert_eq!(lang_to_script("zh-CN"), Some("Hans"));
        assert_eq!(lang_to_script("ar-SA"), Some("Arab"));
        assert_eq!(lang_to_script("he-IL"), Some("Hebr"));
        assert_eq!(lang_to_script("th-TH"), None);
    }
}
