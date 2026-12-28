//! Cell pattern fills as Excel prints them: each pattern is an 8 × 8 bitmap
//! of one printer pixel (0.12 pt) a dot, tiled from the page's top-left
//! corner in the page's own space, at any print scale (`xlsx/probe-patterns`,
//! docs/MEASUREMENTS.md "Padrões nas células").

use pdf_out::tiling::{write_image_tiling, write_rgb_image};
use pdf_writer::{Pdf, Ref};
use xlsx::styles::Pattern;

/// One tile's side, in points: eight printer pixels.
pub const TILE: f32 = 0.96;

/// A pattern's rows, top down, the leftmost dot in the high bit; a set bit
/// takes the foreground colour. Read from Excel's export, which does not
/// follow the names: `darkGray` covers half the dots, `mediumGray` a
/// quarter, `lightGray` an eighth. None for `none` and `solid`.
pub fn bits(pattern: Pattern) -> Option<[u8; 8]> {
    Some(match pattern {
        Pattern::None | Pattern::Solid => return None,
        Pattern::DarkGray => [0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55, 0xAA, 0x55],
        Pattern::MediumGray => [0x88, 0x22, 0x88, 0x22, 0x88, 0x22, 0x88, 0x22],
        Pattern::LightGray => [0x88, 0x00, 0x22, 0x00, 0x88, 0x00, 0x22, 0x00],
        Pattern::Gray125 => [0x80, 0x00, 0x08, 0x00, 0x80, 0x00, 0x08, 0x00],
        Pattern::Gray0625 => [0x80, 0x00, 0x00, 0x00, 0x08, 0x00, 0x00, 0x00],
        Pattern::DarkHorizontal => [0xFF, 0xFF, 0xFF, 0xFF, 0x00, 0x00, 0x00, 0x00],
        Pattern::DarkVertical => [0xF0; 8],
        Pattern::DarkDown => [0xF0, 0x78, 0x3C, 0x1E, 0x0F, 0x87, 0xC3, 0xE1],
        Pattern::DarkUp => [0x3C, 0x78, 0xF0, 0xE1, 0xC3, 0x87, 0x0F, 0x1E],
        Pattern::DarkGrid => [0xF0, 0xF0, 0xF0, 0xF0, 0x0F, 0x0F, 0x0F, 0x0F],
        Pattern::DarkTrellis => [0xFF, 0x7E, 0x3C, 0x7E, 0xFF, 0xE7, 0xC3, 0xE7],
        Pattern::LightHorizontal => [0xFF, 0xFF, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00],
        Pattern::LightVertical => [0xC0; 8],
        Pattern::LightDown => [0xC0, 0x60, 0x30, 0x18, 0x0C, 0x06, 0x03, 0x81],
        Pattern::LightUp => [0x18, 0x30, 0x60, 0xC0, 0x81, 0x03, 0x06, 0x0C],
        Pattern::LightGrid => [0xFF, 0xFF, 0xC0, 0xC0, 0xC0, 0xC0, 0xC0, 0xC0],
        Pattern::LightTrellis => [0xD8, 0x70, 0x70, 0xD8, 0x8D, 0x07, 0x07, 0x8D],
    })
}

/// A pattern in its two colours: what one tiling pattern draws.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct Tile {
    pub bits: [u8; 8],
    pub fg: [u8; 3],
    pub bg: [u8; 3],
}

impl Tile {
    /// The tile's 8 × 8 RGB pixels, rows top down.
    pub fn rgb(&self) -> Vec<u8> {
        let mut out = Vec::with_capacity(8 * 8 * 3);
        for row in self.bits {
            for x in 0..8 {
                let on = row & (0x80 >> x) != 0;
                out.extend_from_slice(if on { &self.fg } else { &self.bg });
            }
        }
        out
    }

    /// Write the tiling pattern for a page `page_height` points tall: the
    /// tile's top-left corner on the page's. None if it cannot be written.
    pub fn write(
        &self,
        pdf: &mut Pdf,
        alloc: &mut dyn FnMut() -> Ref,
        page_height: f32,
    ) -> Option<Ref> {
        let image = write_rgb_image(pdf, alloc, (8, 8), &self.rgb(), None);
        // The tile spans 0..TILE up from its corner at the page's top.
        write_image_tiling(
            pdf,
            alloc,
            image,
            (TILE, TILE),
            [1.0, 0.0, 0.0, 1.0, 0.0, page_height],
        )
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn set_bits_take_the_foreground() {
        let tile = Tile {
            bits: bits(Pattern::Gray0625).unwrap_or_default(),
            fg: [1, 2, 3],
            bg: [9, 9, 9],
        };
        let rgb = tile.rgb();
        assert_eq!(&rgb[..6], &[1, 2, 3, 9, 9, 9]);
        // Row 4, dot 4.
        let at = (4 * 8 + 4) * 3;
        assert_eq!(&rgb[at..at + 3], &[1, 2, 3]);
        assert_eq!(rgb.iter().filter(|&&v| v == 1).count(), 2);
    }

    #[test]
    fn plain_fills_have_no_bitmap() {
        assert_eq!(bits(Pattern::Solid), None);
        assert_eq!(bits(Pattern::None), None);
    }
}
