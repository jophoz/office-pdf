//! End-to-end check of the shared crates: resolves and embeds a font
//! (office-fonts), lays out and wraps text (text-layout), draws two preset shapes
//! (drawingml) into a content stream (pdf-out), embeds a picture twice (whole,
//! and cropped in grayscale) and writes a one-page PDF (pdf-out's
//! DocumentWriter).
//!
//!     cargo run -p smoke -- [out.pdf] [font name]
//!
//! Extra font directories: OFFICE_PDF_FONTS (`;`-separated on Windows).

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};

use drawingml::color::{fill_rgb, stroke_rgb};
use drawingml::shape_path::{draw_shape_path, shape_text_rect};
use drawingml::{ImageEmbedder, Picture, ShapeGeometry, draw_image};
use office_fonts::table::FontTable;
use office_fonts::{FontContext, FontIndex, FontSetup, register_font};
use pdf_out::canvas::Content;
use pdf_out::document::{DocumentWriter, Metadata, PageResources};
use text_layout::{Align, ParagraphStyle, Span, draw_paragraph, layout};

const PAGE_W: f32 = 595.0; // A4
const PAGE_H: f32 = 842.0;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut args = std::env::args().skip(1);
    let out = args.next().unwrap_or_else(|| "smoke.pdf".into());
    let font_name = args.next().unwrap_or_else(|| "Calibri".into());

    let title = "Olá, office-pdf! Ação, coração, 123 €";
    let caption_lead = "Quebra de linha: ";
    let caption = "texto medido com a fonte embutida, quebrado nas oportunidades do UAX #14 e justificado dentro do retângulo de texto de uma forma predefinida do DrawingML.";
    let used: HashSet<char> = [title, caption_lead, caption]
        .iter()
        .flat_map(|t| t.chars())
        .collect();

    let mut doc = DocumentWriter::new();

    let font_index = FontIndex::for_setup(&FontSetup::from_env());
    let (embedded, table, files) = (HashMap::new(), FontTable::new(), RefCell::default());
    let ctx = FontContext {
        embedded_fonts: &embedded,
        font_table: &table,
        used_chars: &used,
        word_text: false,
        extra_glyphs: None,
        font_index,
        font_files: &files,
    };
    let font = doc.with_parts(|pdf, mut alloc| {
        register_font(pdf, &font_name, false, false, "F1".into(), &mut alloc, &ctx)
    });
    match &font.font_path {
        Some(path) => eprintln!(
            "{font_name} -> {}{}",
            path.display(),
            if font.is_substituted {
                " (substituted)"
            } else {
                ""
            }
        ),
        None => eprintln!("{font_name} -> no installed face; standard-14 font"),
    }

    let mut content = Content::new();

    // A rounded rectangle with the title centred in its text rectangle.
    let (bx, by_top, bw, bh) = (60.0, 120.0, 475.0, 90.0);
    let box_shape = ShapeGeometry::preset("roundRect");
    draw_shape(
        &mut content,
        &box_shape,
        (bx, by_top, bw, bh),
        [0xDD, 0xEB, 0xF7],
        [0x2F, 0x55, 0x97],
    );
    // The text rectangle is (from left, from bottom, w, h) inside the box.
    let (tl, tb, tw, th) = shape_text_rect(&box_shape, bw, bh).unwrap_or((0.0, 0.0, bw, bh));
    let centred = ParagraphStyle {
        align: Align::Center,
        ..Default::default()
    };
    let spans = [Span::new(title, &font, 24.0)];
    let para = layout(&spans, tw, true, &centred);
    // Centred vertically in the text rectangle.
    let text_top = PAGE_H - by_top - bh + tb + th - (th - para.height) / 2.0;
    draw_paragraph(&mut content, &para, &spans, bx + tl, text_top);

    // A callout whose tail points down-left with the default adjustments:
    // shows the geometry comes out the right way up. Its text wraps,
    // justified, in two sizes and colours.
    let callout = ShapeGeometry::preset("wedgeRoundRectCallout");
    let (cx, cy_top, cw, ch) = (60.0, 260.0, 300.0, 80.0);
    draw_shape(
        &mut content,
        &callout,
        (cx, cy_top, cw, ch),
        [0xFF, 0xF2, 0xCC],
        [0xBF, 0x90, 0x00],
    );
    let (tl, tb, tw, th) = shape_text_rect(&callout, cw, ch).unwrap_or((0.0, 0.0, cw, ch));
    let inset = 7.2; // a:bodyPr's default lIns/rIns, 0.1"
    let spans = [
        Span {
            color: [0x7F, 0x60, 0x00],
            ..Span::new(caption_lead, &font, 12.0)
        },
        Span::new(caption, &font, 9.0),
    ];
    let style = ParagraphStyle {
        align: Align::Justify,
        ..Default::default()
    };
    let para = layout(&spans, tw - 2.0 * inset, true, &style);
    let text_top = PAGE_H - cy_top - ch + tb + th - 3.6;
    draw_paragraph(&mut content, &para, &spans, cx + tl + inset, text_top);

    // A 1200x600 gradient shown at 240x120pt (360 ppi, so resampled to 192
    // ppi), then its right half again in grayscale (`a:srcRect l="50000"`).
    let picture = Picture::from_bytes(gradient_png(1200, 600)?).ok_or("bad picture")?;
    let cropped = Picture {
        src_rect: Some([0.5, 0.0, 0.0, 0.0]),
        recolor: Some(([0; 3], [255; 3])),
        ..picture.clone()
    };
    let mut images = ImageEmbedder::new(Some(192.0));
    let whole = doc.with_parts(|pdf, alloc| images.embed(pdf, alloc, &picture, (240.0, 120.0)));
    draw_image(&mut content, &whole, [60.0, PAGE_H - 520.0, 240.0, 120.0]);
    let half = doc.with_parts(|pdf, alloc| images.embed(pdf, alloc, &cropped, (120.0, 120.0)));
    draw_image(&mut content, &half, [320.0, PAGE_H - 520.0, 120.0, 120.0]);

    let resources = PageResources {
        fonts: vec![(font.pdf_name.clone(), font.font_ref)],
        xobjects: images.xobjects().to_vec(),
        ..Default::default()
    };
    doc.add_page([PAGE_W, PAGE_H], content, &resources);
    doc.with_parts(|pdf, _| images.flush(pdf, &|| false));
    let bytes = doc.finish(&Metadata {
        title: Some("office-pdf smoke".into()),
        lang: Some("pt-BR".into()),
        ..Default::default()
    });
    std::fs::write(&out, &bytes)?;
    eprintln!("{out}: {} bytes", bytes.len());
    Ok(())
}

/// A diagonal colour gradient as PNG bytes.
fn gradient_png(w: u32, h: u32) -> Result<Vec<u8>, image::ImageError> {
    let img = image::RgbImage::from_fn(w, h, |x, y| {
        let (u, v) = (x as f32 / w as f32, y as f32 / h as f32);
        image::Rgb([
            (255.0 * u) as u8,
            (160.0 * v) as u8,
            (255.0 * (1.0 - u)) as u8,
        ])
    });
    let mut png = Vec::new();
    img.write_to(&mut std::io::Cursor::new(&mut png), image::ImageFormat::Png)?;
    Ok(png)
}

/// Fill and stroke a shape whose box `(x, top, w, h)` is measured from the
/// page's top-left corner, as DrawingML positions shapes.
fn draw_shape(
    content: &mut Content,
    shape: &ShapeGeometry,
    (x, top, w, h): (f32, f32, f32, f32),
    fill: [u8; 3],
    stroke: [u8; 3],
) {
    content.save_state();
    fill_rgb(content, fill);
    stroke_rgb(content, stroke);
    content.set_line_width(1.5);
    // The geometry is already flipped to PDF's y-up space and drawn from the
    // box's bottom-left corner (drawingml::geometry::path::resolve_path).
    draw_shape_path(content, x, PAGE_H - top - h, w, h, shape);
    content.fill_nonzero_and_stroke();
    content.restore_state();
}
