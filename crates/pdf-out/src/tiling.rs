//! Tiling patterns of one image, as PowerPoint's export writes picture
//! tiles and preset patterns. Written here.
//!
//! Like a shading pattern, a tiling pattern lives in the page's default
//! space: the caller passes the matrix that puts one tile's lower-left
//! corner, at its size in points, on the page.

use miniz_oxide::deflate::compress_to_vec_zlib;
use pdf_writer::types::{PaintType, TilingType};
use pdf_writer::{Content, Filter, Finish, Name, Pdf, Rect, Ref};

/// An RGB image of `width` x `height` pixels (`rgb` holds 3 bytes each,
/// rows top down; `alpha`, one), drawn without smoothing: a pattern's cells.
pub fn write_rgb_image(
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    (width, height): (u32, u32),
    rgb: &[u8],
    alpha: Option<&[u8]>,
) -> Ref {
    let mask = alpha.map(|alpha| {
        let r = alloc();
        let bytes = compress_to_vec_zlib(alpha, 6);
        let mut image = pdf.image_xobject(r, &bytes);
        image.filter(Filter::FlateDecode);
        image.width(width as i32);
        image.height(height as i32);
        image.color_space().device_gray();
        image.bits_per_component(8);
        image.interpolate(false);
        r
    });
    let r = alloc();
    let bytes = compress_to_vec_zlib(rgb, 6);
    let mut image = pdf.image_xobject(r, &bytes);
    image.filter(Filter::FlateDecode);
    if let Some(mask) = mask {
        image.s_mask(mask);
    }
    image.width(width as i32);
    image.height(height as i32);
    image.color_space().device_rgb();
    image.bits_per_component(8);
    image.interpolate(false);
    r
}

/// A pattern repeating `image` (an image or form XObject drawn over the
/// unit square) in tiles of `size` units of the pattern's space; `matrix`
/// maps that space to the page. None for a tile with no area.
pub fn write_image_tiling(
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    image: Ref,
    (w, h): (f32, f32),
    matrix: [f32; 6],
) -> Option<Ref> {
    if !(w > 0.0 && h > 0.0 && w.is_finite() && h.is_finite()) {
        return None;
    }
    let mut content = Content::new();
    content.save_state();
    content.transform([w, 0.0, 0.0, h, 0.0, 0.0]);
    content.x_object(Name(b"Im"));
    content.restore_state();
    let bytes = content.finish();
    let r = alloc();
    let mut pattern = pdf.tiling_pattern(r, &bytes);
    pattern
        .paint_type(PaintType::Colored)
        .tiling_type(TilingType::ConstantSpacing)
        .bbox(Rect::new(0.0, 0.0, w, h))
        .x_step(w)
        .y_step(h)
        .matrix(matrix);
    pattern.resources().x_objects().pair(Name(b"Im"), image);
    pattern.finish();
    Some(r)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_tile_names_its_image() {
        let mut pdf = Pdf::new();
        let mut next = 1;
        let mut alloc = || {
            next += 1;
            Ref::new(next)
        };
        let image = write_rgb_image(&mut pdf, &mut alloc, (1, 1), &[1, 2, 3], None);
        let tile = write_image_tiling(
            &mut pdf,
            &mut alloc,
            image,
            (6.0, 6.0),
            [1.0, 0.0, 0.0, 1.0, 0.0, 540.0],
        );
        assert!(tile.is_some());
        assert!(write_image_tiling(&mut pdf, &mut alloc, image, (0.0, 6.0), [1.0; 6]).is_none());
        let bytes = pdf.finish();
        let text = String::from_utf8_lossy(&bytes);
        assert!(text.contains("/PatternType 1"));
        assert!(text.contains("/Im 2 0 R"));
        assert!(text.contains("/Interpolate false"));
    }
}
