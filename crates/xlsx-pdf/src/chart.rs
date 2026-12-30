//! Charts on a sheet (`xlsx/probe-charts`): laid out and painted by
//! `drawingml_pdf::chart`, the code the PPTX converter draws its charts
//! with, and their text set in the workbook's fonts.

use office_fonts::fast_hash::FastSet;
use std::collections::HashSet;

use drawingml::Theme;
use drawingml::text::RunProps;
use drawingml_pdf::chart::{Label, TextHost};
use drawingml_pdf::colors::Scheme;
use pdf_out::canvas::Content;
use text_layout::{ParagraphStyle, Span, draw_paragraph, layout, powerpoint_kerns};

use crate::render::{FontKey, Fonts};

/// A workbook's scheme colours: its theme, through the fixed colour map
/// of a spreadsheet (`tx1` is `dk1`, `bg1` is `lt1` …).
pub(crate) struct WorkbookScheme<'a>(pub &'a Theme);

impl Scheme for WorkbookScheme<'_> {
    fn scheme(&self, name: &str) -> Option<[u8; 3]> {
        let slot = match name {
            "tx1" => "dk1",
            "bg1" => "lt1",
            "tx2" => "dk2",
            "bg2" => "lt2",
            other => other,
        };
        self.0.colors.get(slot).copied()
    }
}

/// The font a chart text names: its Latin typeface (theme references
/// resolved), else the theme's minor font.
pub(crate) fn font_key(props: &RunProps, theme: &Theme) -> FontKey {
    let name = props
        .latin
        .as_deref()
        .and_then(|t| theme.typeface(t))
        .unwrap_or(&theme.minor);
    FontKey {
        name: if name.is_empty() { "Calibri" } else { name }.to_string(),
        bold: props.bold.unwrap_or(false),
        italic: props.italic.unwrap_or(false),
    }
}

/// The fonts and characters of a chart's text.
pub(crate) fn collect(
    labels: &[&Label],
    theme: &Theme,
    keys: &mut HashSet<FontKey>,
    chars: &mut FastSet<char>,
) {
    for l in labels {
        keys.insert(font_key(&l.props, theme));
        chars.extend(l.text.chars());
    }
}

/// A chart's text in the workbook's fonts.
pub(crate) struct ChartText<'a> {
    pub fonts: &'a Fonts,
    pub theme: &'a Theme,
}

impl ChartText<'_> {
    fn text(label: &Label) -> String {
        match label.props.caps.as_deref() {
            Some("all") => label.text.to_uppercase(),
            _ => label.text.clone(),
        }
    }

    /// `text` laid out on one line, each piece in the face that draws it.
    fn spans<'t>(&'t self, text: &'t str, label: &Label) -> Vec<Span<'t>> {
        let key = font_key(&label.props, self.theme);
        let size = label.size();
        let color = match &label.props.fill {
            Some(drawingml::props::Fill::Solid(c)) => WorkbookScheme(self.theme)
                .resolve(c, None)
                .map_or([0, 0, 0], |(rgb, _)| rgb),
            _ => [0, 0, 0],
        };
        let kern = label.props.kern.is_some_and(|k| {
            powerpoint_kerns(
                (size * 100.0).round() as u32,
                (k.max(0.0) * 100.0).round() as u32,
            )
        });
        let Some(key) = self.fonts.known(&key) else {
            return Vec::new();
        };
        self.fonts
            .pieces(text, key)
            .into_iter()
            .map(|(t, r)| Span {
                color,
                kern,
                letter_spacing: label.props.spacing.unwrap_or(0.0),
                ..Span::new(t, self.fonts.face(key, r), size)
            })
            .collect()
    }
}

impl TextHost for ChartText<'_> {
    fn width(&self, label: &Label) -> f32 {
        let text = Self::text(label);
        let spans = self.spans(&text, label);
        layout(&spans, f32::MAX, false, &ParagraphStyle::default())
            .lines
            .first()
            .map_or(0.0, |l| l.width)
    }

    fn draw(&self, content: &mut Content, label: &Label, x: f32, y: f32) {
        let text = Self::text(label);
        if text.is_empty() || ![x, y].iter().all(|v| v.is_finite()) {
            return;
        }
        let spans = self.spans(&text, label);
        let para = layout(&spans, f32::MAX, false, &ParagraphStyle::default());
        let Some(line) = para.lines.first() else {
            return;
        };
        draw_paragraph(content, &para, &spans, x, y + line.baseline);
    }
}
