//! Vector pictures: EMF and WMF metafiles and SVG, read and drawn as PDF
//! Form XObjects on the unit square, placed like any raster picture. The
//! Office exports draw them as vectors too (`xlsx/probe-metafiles`,
//! `pptx/probe-metafiles`).
//!
//! Copied from docxide-pdf: `emf`, `wmf` and `svg` from `src/docx`, the
//! translators `emf_pdf` and `svg_pdf` from `src/pdf/emf.rs` and
//! `src/pdf/svg.rs`.

pub mod emf;
pub(crate) mod emf_pdf;
pub mod svg;
pub(crate) mod svg_pdf;
pub mod wmf;

pub use emf_pdf::emf_to_form_xobject;
pub use svg_pdf::svg_to_form_xobject;

use std::collections::HashMap;

use office_fonts::FontEntry;
use pdf_out::canvas::Content;
use pdf_writer::{Pdf, Ref};

use crate::picture::ImageFormat;

/// A metafile as a picture takes it: a WMF becomes the EMF it carries, its
/// bitmap or an EMF translation of its drawing; an EMF that only holds a
/// bitmap becomes that bitmap (BMP). Anything else is returned as is;
/// `None` for a WMF with nothing to draw.
pub(crate) fn prepare(data: Vec<u8>) -> Option<Vec<u8>> {
    let data = if wmf::is_wmf(&data) {
        wmf::embedded_emf(&data)
            .or_else(|| wmf::wmf_to_raster(&data))
            .or_else(|| wmf::wmf_to_emf(&data))?
    } else {
        data
    };
    Some(emf::emf_to_raster(&data).unwrap_or(data))
}

/// A vector picture's format and size in pixels (the EMF frame in device
/// pixels, the SVG viewBox), when `data` is one we can draw.
pub(crate) fn vector_size(data: &[u8]) -> Option<(ImageFormat, u32, u32)> {
    let size = |w: f64, h: f64| {
        let px = |v: f64| (v.round() as u32).max(1);
        (w.is_finite() && h.is_finite() && w > 0.0 && h > 0.0).then(|| (px(w), px(h)))
    };
    if let Some(header) = emf::parse_header(data) {
        let (bw, bh) = header.bounds_size();
        if bw == 0 || bh == 0 {
            return None;
        }
        let (l, t, r, b) = header.frame;
        let (w, h) = size(r - l, b - t)?;
        return Some((ImageFormat::Emf, w, h));
    }
    if svg::looks_like_svg(data) {
        let drawing = svg::parse(data)?;
        let [_, _, w, h] = drawing.view_box;
        let (w, h) = size(f64::from(w), f64::from(h))?;
        return Some((ImageFormat::Svg, w, h));
    }
    None
}

/// The size a metafile states, in points: the EMF frame (`rclFrame`, in
/// hundredths of a millimetre), or for a WMF that of the EMF it carries or
/// translates to (a placeable one states its units per inch). None when it
/// is neither or states no size.
pub fn stated_size(data: &[u8]) -> Option<(f32, f32)> {
    let translated = wmf::is_wmf(data)
        .then(|| wmf::embedded_emf(data).or_else(|| wmf::wmf_to_emf(data)))
        .flatten();
    let emf = translated.as_deref().unwrap_or(data);
    emf::parse_header(emf)?;
    let at = |offset| wmf::le_i32(emf, offset).map(i64::from);
    let side = |from, to| {
        let hundredths = at(to)? - at(from)?;
        (hundredths > 0).then(|| hundredths as f32 * 72.0 / 2540.0)
    };
    Some((side(24, 32)?, side(28, 36)?))
}

/// The text an EMF draws, with its font: `(face, bold, italic, text)`, for
/// registering those fonts before the picture is drawn.
pub(crate) fn emf_text(data: &[u8]) -> Vec<(String, bool, bool, String)> {
    emf::text_with_fonts(data)
}

/// A vector picture as a Form XObject on the unit square; `fonts` (by
/// `office_fonts::font_key_for`) draw an EMF's text, `lum` recolours it.
pub(crate) fn form_xobject(
    format: ImageFormat,
    data: &[u8],
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    fonts: &HashMap<String, FontEntry>,
    lum: Option<(f32, f32)>,
) -> Option<Ref> {
    let mut alloc = || alloc();
    match format {
        ImageFormat::Emf => emf_to_form_xobject(data, pdf, &mut alloc, fonts, &|mut c| {
            if let Some((bright, contrast)) = lum {
                crate::image_embed::apply_lum(&mut c, bright, contrast);
            }
            c
        }),
        ImageFormat::Svg => svg_to_form_xobject(data, pdf, &mut alloc),
        _ => None,
    }
}

fn fill_rgb(content: &mut Content, [r, g, b]: [u8; 3]) {
    content.set_fill_rgb(
        f32::from(r) / 255.0,
        f32::from(g) / 255.0,
        f32::from(b) / 255.0,
    );
}

fn stroke_rgb(content: &mut Content, [r, g, b]: [u8; 3]) {
    content.set_stroke_rgb(
        f32::from(r) / 255.0,
        f32::from(g) / 255.0,
        f32::from(b) / 255.0,
    );
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::picture::Picture;

    /// A placeable WMF, 4000 x 3000 units at 1000 per inch, that draws a
    /// rectangle and an ellipse with the stock brush.
    fn wmf() -> Vec<u8> {
        let mut v = Vec::new();
        let words = |v: &mut Vec<u8>, w: &[u16]| w.iter().for_each(|w| v.extend(w.to_le_bytes()));
        words(
            &mut v,
            &[0xCDD7, 0x9AC6, 0, 0, 0, 4000, 3000, 1000, 0, 0, 0],
        );
        // Standard header: type, size 9 words, version 0x300, total size,
        // objects, largest record, members.
        words(&mut v, &[1, 9, 0x300, 0, 0, 0, 7, 0, 0]);
        for func in [0x041B, 0x0418] {
            // bottom, right, top, left
            words(&mut v, &[7, 0, func, 1300, 1800, 200, 200]);
        }
        words(&mut v, &[3, 0, 0]);
        v
    }

    fn records(emf: &[u8]) -> Vec<EmfRecordKind> {
        let mut out = Vec::new();
        emf::for_each_record(emf, |r| {
            match r {
                emf::EmfRecord::Rectangle(..) => out.push(EmfRecordKind::Rectangle),
                emf::EmfRecord::Ellipse(..) => out.push(EmfRecordKind::Ellipse),
                _ => {}
            }
            true
        });
        out
    }

    #[derive(Debug, PartialEq)]
    enum EmfRecordKind {
        Rectangle,
        Ellipse,
    }

    #[test]
    fn a_wmf_rectangle_and_ellipse_become_emf_records() {
        let emf = prepare(wmf()).expect("a WMF that paints");
        assert_eq!(
            records(&emf),
            [EmfRecordKind::Rectangle, EmfRecordKind::Ellipse]
        );
        assert!(matches!(vector_size(&emf), Some((ImageFormat::Emf, w, h)) if w > 0 && h > 0));
    }

    #[test]
    fn an_svg_takes_its_view_box_size() {
        let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 300"><rect width="10" height="10"/></svg>"#;
        assert_eq!(vector_size(svg), Some((ImageFormat::Svg, 400, 300)));
        let pic = Picture::from_bytes(svg.to_vec()).expect("an SVG picture");
        assert_eq!(pic.format, ImageFormat::Svg);
    }

    #[test]
    fn a_deeply_nested_svg_is_refused() {
        // The reader recurses; 5000 groups overflowed a 1 MB stack.
        let svg = |n: usize| {
            format!(
                r#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 9 9">{}<rect width="5" height="5"/>{}</svg>"#,
                "<g>".repeat(n),
                "</g>".repeat(n)
            )
        };
        assert!(svg::parse(svg(100).as_bytes()).is_some());
        assert!(svg::parse(svg(100_000).as_bytes()).is_none());
    }

    #[test]
    fn cut_metafiles_never_panic() {
        let emf = prepare(wmf()).expect("a WMF that paints");
        let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 40 30"><path d="M0 0 C 10 20 30 40 5 5 Z"/><text x="1" y="2">ab</text></svg>"#;
        for data in [&emf[..], &wmf()[..], &svg[..]] {
            for end in 0..data.len() {
                let cut = data[..end].to_vec();
                let _ = emf_text(&cut);
                if let Some(pic) = Picture::from_bytes(cut) {
                    let mut pdf = Pdf::new();
                    let mut next = 1;
                    let mut alloc = || {
                        next += 1;
                        Ref::new(next)
                    };
                    let _ = form_xobject(
                        pic.format,
                        &pic.data,
                        &mut pdf,
                        &mut alloc,
                        &HashMap::new(),
                        None,
                    );
                }
            }
        }
    }
}
