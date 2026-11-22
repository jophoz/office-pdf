//! Cell text: the shared string table (`xl/sharedStrings.xml`) and inline
//! strings (`<is>`), both `CT_Rst`: plain `<t>` or rich-text runs `<r>`.
//! Phonetic runs (`rPh`) are not drawn and are dropped.

use crate::styles::Font;
use crate::xml::{El, child, children, text};

/// A run of text with its own font properties; `font` `None` takes the
/// cell's font.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Run {
    pub text: String,
    pub font: Option<Font>,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct RichText {
    pub runs: Vec<Run>,
}

impl RichText {
    pub fn plain(text: impl Into<String>) -> Self {
        Self {
            runs: vec![Run {
                text: text.into(),
                font: None,
            }],
        }
    }

    /// `CT_Rst`: a `<t>`, or `<r>` runs (each `rPr` and `t`).
    pub(crate) fn parse(node: El) -> Self {
        let runs: Vec<Run> = children(node, "r")
            .map(|r| Run {
                text: child(r, "t").map(text).unwrap_or_default(),
                font: child(r, "rPr").map(Font::parse),
            })
            .collect();
        if !runs.is_empty() {
            return Self { runs };
        }
        Self::plain(child(node, "t").map(text).unwrap_or_default())
    }

    /// All the runs' text.
    pub fn text(&self) -> String {
        self.runs.iter().map(|r| r.text.as_str()).collect()
    }

    /// Whether any run carries its own formatting.
    pub fn is_rich(&self) -> bool {
        self.runs.iter().any(|r| r.font.is_some())
    }
}

/// The `si` entries of a shared string table, in order.
pub(crate) fn parse_shared_strings(root: El) -> Vec<RichText> {
    children(root, "si").map(RichText::parse).collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn plain_rich_and_phonetic() {
        let xml = r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <si><t xml:space="preserve"> a_x000A_b </t></si>
  <si><r><t>Total </t></r><r><rPr><b/><sz val="14"/><rFont val="Arial"/></rPr><t>geral</t></r></si>
  <si><t>漢字</t><rPh sb="0" eb="2"><t>カンジ</t></rPh></si>
  <si/>
</sst>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        let s = parse_shared_strings(doc.root_element());
        assert_eq!(s.len(), 4);
        assert_eq!(s[0].text(), " a\nb ");
        assert!(!s[0].is_rich());
        assert_eq!(s[1].text(), "Total geral");
        let bold = s[1].runs[1].font.as_ref().unwrap();
        assert!(bold.bold);
        assert_eq!(
            (bold.size, bold.name.as_deref()),
            (Some(14.0), Some("Arial"))
        );
        assert_eq!(s[1].runs[0].font, None);
        assert_eq!(s[2].text(), "漢字");
        assert_eq!(s[3].text(), "");
    }
}
