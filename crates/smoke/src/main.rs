//! End-to-end check of the shared crates: resolves and embeds a font
//! (office-fonts), measures a line of text, draws two preset shapes
//! (drawingml) into a content stream (pdf-out), embeds a picture twice (whole,
//! and cropped in grayscale) and writes a one-page PDF.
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
use office_fonts::{FontContext, FontEntry, FontIndex, FontSetup, register_font};
use pdf_out::canvas::Content;
use pdf_writer::{Finish, Name, Pdf, Rect, Ref, Str};

const PAGE_W: f32 = 595.0; // A4
const PAGE_H: f32 = 842.0;

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut args = std::env::args().skip(1);
    let out = args.next().unwrap_or_else(|| "smoke.pdf".into());
    let font_name = args.next().unwrap_or_else(|| "Calibri".into());

    let title = "Olá, office-pdf! Ação, coração, 123 €";
    let caption = "Texto medido e embutido; formas predefinidas do DrawingML.";
    let used: HashSet<char> = title.chars().chain(caption.chars()).collect();

    let mut pdf = Pdf::new();
    let mut next_id = 1;
    let mut alloc = || {
        let r = Ref::new(next_id);
        next_id += 1;
        r
    };
    let catalog_id = alloc();
    let tree_id = alloc();
    let page_id = alloc();
    let content_id = alloc();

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
    let font = register_font(
        &mut pdf,
        &font_name,
        false,
        false,
        "F1".into(),
        &mut alloc,
        &ctx,
    );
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
    let size = 24.0;
    let width = font.word_width(title, size, true);
    // The text rectangle is (from left, from bottom, w, h) inside the box.
    let (tl, tb, tw, th) = shape_text_rect(&box_shape, bw, bh).unwrap_or((0.0, 0.0, bw, bh));
    let ascent = font.ascender_ratio.unwrap_or(0.9) * size;
    let line_h = font.line_h_ratio.unwrap_or(1.2) * size;
    let text_x = bx + tl + (tw - width) / 2.0;
    let text_top = PAGE_H - by_top - bh + tb + th;
    let baseline = text_top - (th - line_h) / 2.0 - ascent;
    draw_text(&mut content, &font, title, size, text_x, baseline);

    // A callout whose tail points down-left with the default adjustments:
    // shows the geometry comes out the right way up.
    let callout = ShapeGeometry::preset("wedgeRoundRectCallout");
    draw_shape(
        &mut content,
        &callout,
        (60.0, 260.0, 300.0, 80.0),
        [0xFF, 0xF2, 0xCC],
        [0xBF, 0x90, 0x00],
    );
    draw_text(&mut content, &font, caption, 9.0, 72.0, PAGE_H - 300.0);

    // A 1200x600 gradient shown at 240x120pt (360 ppi, so resampled to 192
    // ppi), then its right half again in grayscale (`a:srcRect l="50000"`).
    let picture = Picture::from_bytes(gradient_png(1200, 600)?).ok_or("bad picture")?;
    let cropped = Picture {
        src_rect: Some([0.5, 0.0, 0.0, 0.0]),
        recolor: Some(([0; 3], [255; 3])),
        ..picture.clone()
    };
    let mut images = ImageEmbedder::new(true);
    let whole = images.embed(&mut pdf, &mut alloc, &picture, (240.0, 120.0));
    draw_image(&mut content, &whole, [60.0, PAGE_H - 520.0, 240.0, 120.0]);
    let half = images.embed(&mut pdf, &mut alloc, &cropped, (120.0, 120.0));
    draw_image(&mut content, &half, [320.0, PAGE_H - 520.0, 120.0, 120.0]);

    pdf.catalog(catalog_id).pages(tree_id);
    pdf.pages(tree_id).kids([page_id]).count(1);
    let mut page = pdf.page(page_id);
    page.media_box(Rect::new(0.0, 0.0, PAGE_W, PAGE_H))
        .parent(tree_id)
        .contents(content_id);
    let mut resources = page.resources();
    resources.fonts().pair(Name(b"F1"), font.font_ref);
    let mut xobjects = resources.x_objects();
    for (name, xobj) in images.xobjects() {
        xobjects.pair(Name(name.as_bytes()), *xobj);
    }
    xobjects.finish();
    resources.finish();
    page.finish();
    pdf.stream(content_id, &content.finish());

    let bytes = pdf_out::objstm::pack(pdf.finish());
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

fn draw_text(
    content: &mut Content,
    font: &FontEntry,
    text: &str,
    size: f32,
    x: f32,
    baseline: f32,
) {
    content.set_fill_gray(0.1);
    content.begin_text();
    content.set_font(Name(font.pdf_name.as_bytes()), size);
    content.next_line(x, baseline);
    content.show(Str(&font.encode(text)));
    content.end_text();
}
