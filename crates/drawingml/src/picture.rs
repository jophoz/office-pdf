//! Pictures: an image part's bytes, read and sized, with the `a:blip`
//! adjustments DrawingML puts on it (crop, brightness and contrast,
//! recolouring, transparency).
//!
//! Copied from docxide-pdf `src/docx/media.rs` and the blip parsing of
//! `src/docx/images.rs`; [`Picture`] replaces its `model::EmbeddedImage` and
//! keeps only what belongs to the image, not to the frame that shows it.

use std::sync::Arc;

use crate::xml::{DML_NS, dml, emu_attr_opt, frac_attr, parse_hex_color};

/// Relationships namespace (`r:embed`).
pub const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ASVG_NS: &str = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum ImageFormat {
    Jpeg,
    Png,
    Bmp,
    /// A vector picture, drawn as a Form XObject (`crate::metafile`): an
    /// EMF (WMF parts arrive translated to EMF) or an SVG.
    Emf,
    Svg,
}

#[derive(Clone, Debug)]
pub struct Picture {
    /// The encoded image; GIF and TIFF parts are already re-encoded as PNG.
    /// Pictures of one media part can share it.
    pub data: Arc<Vec<u8>>,
    pub format: ImageFormat,
    pub pixel_width: u32,
    pub pixel_height: u32,
    /// JPEG colour components (1 gray, 3 RGB, 4 CMYK); 3 for other formats.
    pub jpeg_components: u8,
    /// `a:srcRect` crop as (left, top, right, bottom) fractions of the source.
    /// None when uncropped. Negative values pad the frame with blank space.
    pub src_rect: Option<[f32; 4]>,
    /// `a:lum` as (brightness, contrast) fractions of ±1.0; None when both are
    /// zero. Applied to the decoded pixels.
    pub lum: Option<(f32, f32)>,
    /// `a:duotone` (or `a:grayscl`, black to white): each pixel's luminance
    /// picks a colour on the ramp from the first to the second.
    pub recolor: Option<([u8; 3], [u8; 3])>,
    /// `a:alphaModFix` below 1: the picture's opacity, baked into an SMask.
    pub alpha: Option<f32>,
    /// The resolution the file states (PNG `pHYs`, JPEG JFIF density), else
    /// 96 dpi: what a tile's size follows.
    pub dpi: (f32, f32),
    /// `a:tile`: the picture repeated over its frame instead of stretched.
    pub tile: Option<Tile>,
}

/// `a:tile` as PowerPoint's PDF export draws it (docs/MEASUREMENTS.md,
/// "Fundos"): tiles of the picture's size at its resolution times `sx`/`sy`,
/// the first one put at `algn` in the frame and moved by `tx`/`ty`. The
/// export ignores `flip`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Tile {
    /// `tx`, `ty`: the offset of the first tile, in points.
    pub offset: (f32, f32),
    /// `sx`, `sy`: the tile's scale.
    pub scale: (f32, f32),
    /// `algn` as fractions of the frame's free space: (0, 0) top left,
    /// (0.5, 0.5) centre, (1, 1) bottom right.
    pub align: (f32, f32),
}

impl Tile {
    pub fn parse(tile: roxmltree::Node) -> Self {
        let scale = |name| frac_attr(tile, name).filter(|s| s.is_finite() && *s > 0.0);
        let offset = |name| emu_attr_opt(tile, name).filter(|v| v.is_finite());
        let (h, v) = match tile.attribute("algn").unwrap_or("tl") {
            "t" => (0.5, 0.0),
            "tr" => (1.0, 0.0),
            "l" => (0.0, 0.5),
            "ctr" => (0.5, 0.5),
            "r" => (1.0, 0.5),
            "bl" => (0.0, 1.0),
            "b" => (0.5, 1.0),
            "br" => (1.0, 1.0),
            _ => (0.0, 0.0),
        };
        Self {
            offset: (offset("tx").unwrap_or(0.0), offset("ty").unwrap_or(0.0)),
            scale: (scale("sx").unwrap_or(1.0), scale("sy").unwrap_or(1.0)),
            align: (h, v),
        }
    }
}

impl Picture {
    /// Read an image part: JPEG, PNG and BMP as stored, GIF and TIFF
    /// re-encoded as PNG, EMF and SVG kept as vectors (a WMF as the EMF or
    /// bitmap it translates to). None for anything else or a header that
    /// does not parse.
    pub fn from_bytes(data: Vec<u8>) -> Option<Self> {
        let data = crate::metafile::prepare(data)?;
        let data = gif_or_tiff_to_png(&data).unwrap_or(data);
        let (pixel_width, pixel_height, format, jpeg_components) = image_dimensions(&data)
            .or_else(|| {
                let (format, w, h) = crate::metafile::vector_size(&data)?;
                Some((w, h, format, 3))
            })?;
        if pixel_width == 0 || pixel_height == 0 {
            return None;
        }
        Some(Self {
            format,
            pixel_width,
            pixel_height,
            jpeg_components,
            src_rect: None,
            lum: None,
            recolor: None,
            alpha: None,
            dpi: image_dpi(&data).unwrap_or((96.0, 96.0)),
            tile: None,
            data: Arc::new(data),
        })
    }

    /// This picture with the `a:blip` adjustments under `container` (a
    /// `pic:blipFill`/`a:blipFill`, or anything holding one).
    pub fn with_blip_props(mut self, container: roxmltree::Node) -> Self {
        self.src_rect = parse_src_rect(container);
        self.lum = parse_lum(container);
        let blip = find_blip(container);
        self.recolor = blip.and_then(parse_recolor);
        self.alpha = blip
            .and_then(|b| dml(b, "alphaModFix"))
            .and_then(|a| frac_attr(a, "amt"))
            .filter(|&amt| amt < 1.0);
        self.tile = container
            .descendants()
            .find(|n| n.has_tag_name((DML_NS, "tile")))
            .map(Tile::parse);
        self
    }

    /// The size of one tile of `tile`, in points.
    pub fn tile_size(&self, tile: &Tile) -> (f32, f32) {
        (
            self.pixel_width as f32 * 72.0 / self.dpi.0 * tile.scale.0,
            self.pixel_height as f32 * 72.0 / self.dpi.1 * tile.scale.1,
        )
    }

    /// Whether `lum` or `recolor` change the decoded colours.
    pub fn recolored(&self) -> bool {
        self.lum.is_some() || self.recolor.is_some()
    }
}

/// GIF and TIFF pictures are re-encoded as PNG for the PDF writer.
fn gif_or_tiff_to_png(data: &[u8]) -> Option<Vec<u8>> {
    let fmt = match image::guess_format(data).ok()? {
        f @ (image::ImageFormat::Gif | image::ImageFormat::Tiff) => f,
        _ => return None,
    };
    encode_png(image::load_from_memory_with_format(data, fmt).ok()?)
}

fn encode_png(img: image::DynamicImage) -> Option<Vec<u8>> {
    let mut png = Vec::new();
    img.write_to(&mut std::io::Cursor::new(&mut png), image::ImageFormat::Png)
        .ok()?;
    Some(png)
}

/// `a:tile`: the picture repeated at `sx`/`sy` of its size (96 dpi) from the
/// frame's top-left corner, offset by `tx`/`ty`, as a PNG of the frame (its
/// bytes and pixel size). None (the picture stretched instead) past 4096
/// pixels a side.
/// ponytail: `flip` and `algn` other than the top-left are ignored; Office
/// writes a tiling pattern, which would keep the tile's size in the file.
pub fn tile_picture(
    data: &[u8],
    tile: roxmltree::Node,
    frame_w: f32,
    frame_h: f32,
) -> Option<(Vec<u8>, u32, u32)> {
    const MAX_SIDE: f32 = 4096.0;
    let pic = image::load_from_memory(data).ok()?.into_rgba8();
    if pic.width() == 0 || pic.height() == 0 {
        return None;
    }
    // Pixels per point at the tile's size, so each tile keeps its pixels.
    let px = |axis| 96.0 / 72.0 / frac_attr(tile, axis).filter(|&s| s > 0.0).unwrap_or(1.0);
    let (w, h) = (frame_w * px("sx"), frame_h * px("sy"));
    if !(1.0..=MAX_SIDE).contains(&w) || !(1.0..=MAX_SIDE).contains(&h) {
        return None;
    }
    let offset = |attr, axis, size: u32| {
        let o = (emu_attr_opt(tile, attr).unwrap_or(0.0) * px(axis)) as i64;
        o.rem_euclid(size as i64) - size as i64
    };
    let mut canvas = image::RgbaImage::new(w.ceil() as u32, h.ceil() as u32);
    let (tw, th) = (pic.width() as usize, pic.height() as usize);
    for y in (offset("ty", "sy", pic.height())..canvas.height() as i64).step_by(th) {
        for x in (offset("tx", "sx", pic.width())..canvas.width() as i64).step_by(tw) {
            image::imageops::replace(&mut canvas, &pic, x, y);
        }
    }
    let (cw, ch) = canvas.dimensions();
    Some((encode_png(image::DynamicImage::ImageRgba8(canvas))?, cw, ch))
}

/// The resolution a PNG (`pHYs` in metres) or JPEG (JFIF density in inches
/// or centimetres) states, as dots per inch; None when it states none.
pub fn image_dpi(data: &[u8]) -> Option<(f32, f32)> {
    let be32 = |b: &[u8]| u32::from_be_bytes([b[0], b[1], b[2], b[3]]);
    let usable =
        |x: f32, y: f32| (x >= 1.0 && y >= 1.0 && x.is_finite() && y.is_finite()).then_some((x, y));
    if data.starts_with(&[0x89, b'P', b'N', b'G']) {
        let mut i = 8;
        while i + 8 <= data.len() {
            let len = be32(&data[i..]) as usize;
            let kind = &data[i + 4..i + 8];
            let body = data.get(i + 8..i + 8 + len)?;
            match kind {
                b"pHYs" if len >= 9 && body[8] == 1 => {
                    let per_inch = |v: u32| v as f32 * 0.0254;
                    return usable(per_inch(be32(body)), per_inch(be32(&body[4..])));
                }
                b"IDAT" | b"IEND" => return None,
                _ => {}
            }
            i = i.checked_add(12 + len)?;
        }
        return None;
    }
    if data.starts_with(&[0xFF, 0xD8]) {
        let mut i = 2;
        while i + 4 <= data.len() && data[i] == 0xFF {
            let marker = data[i + 1];
            let len = u16::from_be_bytes([data[i + 2], data[i + 3]]) as usize;
            let body = data.get(i + 4..i + 2 + len)?;
            if marker == 0xE0 && body.len() >= 12 && body.starts_with(b"JFIF\0") {
                let x = f32::from(u16::from_be_bytes([body[8], body[9]]));
                let y = f32::from(u16::from_be_bytes([body[10], body[11]]));
                return match body[7] {
                    1 => usable(x, y),
                    2 => usable(x * 2.54, y * 2.54),
                    _ => None,
                };
            }
            // The density comes before the scan.
            if marker == 0xDA {
                return None;
            }
            i += 2 + len;
        }
    }
    None
}

/// Pixel size, format and JPEG component count read from the header.
pub fn image_dimensions(data: &[u8]) -> Option<(u32, u32, ImageFormat, u8)> {
    if data.len() >= 2 && data[0] == 0xFF && data[1] == 0xD8 {
        return parse_jpeg_dimensions(data);
    }
    if data.len() >= 24 && data[0..4] == [0x89, 0x50, 0x4E, 0x47] {
        let width = u32::from_be_bytes([data[16], data[17], data[18], data[19]]);
        let height = u32::from_be_bytes([data[20], data[21], data[22], data[23]]);
        return Some((width, height, ImageFormat::Png, 3));
    }
    if data.len() >= 26 && data[0] == b'B' && data[1] == b'M' {
        let width = u32::from_le_bytes([data[18], data[19], data[20], data[21]]);
        // A negative height marks a top-down DIB (common in EMF-wrapped bitmaps).
        let height = i32::from_le_bytes([data[22], data[23], data[24], data[25]]).unsigned_abs();
        return Some((width, height, ImageFormat::Bmp, 3));
    }
    None
}

fn parse_jpeg_dimensions(data: &[u8]) -> Option<(u32, u32, ImageFormat, u8)> {
    let mut i = 2;
    while i + 4 < data.len() {
        if data[i] != 0xFF {
            return None;
        }
        let marker = data[i + 1];
        if marker == 0xD9 {
            break;
        }
        let len = u16::from_be_bytes([data[i + 2], data[i + 3]]) as usize;
        if matches!(marker, 0xC0..=0xC2) && i + 9 < data.len() {
            let height = u16::from_be_bytes([data[i + 5], data[i + 6]]) as u32;
            let width = u16::from_be_bytes([data[i + 7], data[i + 8]]) as u32;
            let components = data[i + 9];
            return Some((width, height, ImageFormat::Jpeg, components));
        }
        i += 2 + len;
    }
    None
}

pub fn find_blip<'a>(container: roxmltree::Node<'a, 'a>) -> Option<roxmltree::Node<'a, 'a>> {
    container
        .descendants()
        .find(|n| n.has_tag_name((DML_NS, "blip")))
}

pub fn find_blip_embed<'a>(container: roxmltree::Node<'a, 'a>) -> Option<&'a str> {
    find_blip(container)?.attribute((REL_NS, "embed"))
}

/// The picture's image parts, vector first: the `asvg:svgBlip` extension
/// (Office 2016+), then the `a:blip` raster that doubles as its fallback.
/// Readers try them in order, so an SVG we cannot draw still leaves the PNG.
pub fn find_blip_embeds<'a>(container: roxmltree::Node<'a, 'a>) -> impl Iterator<Item = &'a str> {
    let blip = find_blip(container);
    let svg = blip
        .and_then(|b| {
            b.descendants()
                .find(|n| n.has_tag_name((ASVG_NS, "svgBlip")))
        })
        .and_then(|n| n.attribute((REL_NS, "embed")));
    svg.into_iter()
        .chain(blip.and_then(|b| b.attribute((REL_NS, "embed"))))
}

/// Crop fractions (l, t, r, b) from the `a:srcRect` beside the picture's
/// `a:blip`, each stored as 1/100000 of the source dimension. None when
/// absent, all zero, or when the crop would leave nothing visible. Negative
/// values are an outward crop and are kept: they pad the frame with blank space.
fn parse_src_rect(container: roxmltree::Node) -> Option<[f32; 4]> {
    let rect = dml(find_blip(container)?.parent()?, "srcRect")?;
    let frac = |name| frac_attr(rect, name).unwrap_or(0.0);
    let r = [frac("l"), frac("t"), frac("r"), frac("b")];
    let visible_w = 1.0 - r[0] - r[2];
    let visible_h = 1.0 - r[1] - r[3];
    if r == [0.0; 4] || visible_w <= 0.0 || visible_h <= 0.0 {
        return None;
    }
    Some(r)
}

/// `a:lum` brightness/contrast on the picture's blip, each stored as 1/1000 of
/// a percent. None when absent or both zero.
fn parse_lum(container: roxmltree::Node) -> Option<(f32, f32)> {
    let lum = dml(find_blip(container)?, "lum")?;
    let (bright, contrast) = (
        frac_attr(lum, "bright").unwrap_or(0.0),
        frac_attr(lum, "contrast").unwrap_or(0.0),
    );
    (bright != 0.0 || contrast != 0.0).then_some((bright, contrast))
}

/// `a:grayscl` (black to white), or an `a:duotone` of two sRGB colours.
/// ponytail: a duotone in scheme or preset colours is left in full colour.
fn parse_recolor(blip: roxmltree::Node) -> Option<([u8; 3], [u8; 3])> {
    if dml(blip, "grayscl").is_some() {
        return Some(([0; 3], [255; 3]));
    }
    let colors: Vec<_> = dml(blip, "duotone")?
        .children()
        .filter(|n| n.is_element())
        .collect();
    let srgb = |n: &roxmltree::Node| {
        n.has_tag_name((DML_NS, "srgbClr"))
            .then(|| n.attribute("val").and_then(parse_hex_color))?
    };
    let [dark, light] = colors.as_slice() else {
        return None;
    };
    Some((srgb(dark)?, srgb(light)?))
}

#[cfg(test)]
pub(crate) mod tests {
    use super::*;

    pub(crate) fn png_bytes(w: u32, h: u32) -> Vec<u8> {
        let mut png = Vec::new();
        image::RgbImage::from_fn(w, h, |x, y| {
            image::Rgb([(x * 30) as u8, (y * 30) as u8, 90])
        })
        .write_to(&mut std::io::Cursor::new(&mut png), image::ImageFormat::Png)
        .unwrap();
        png
    }

    fn blip_fill(inner: &str) -> String {
        format!(
            r#"<p:blipFill xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">{inner}</p:blipFill>"#
        )
    }

    #[test]
    fn reads_png_and_gif_headers() {
        let p = Picture::from_bytes(png_bytes(8, 5)).unwrap();
        assert_eq!(
            (p.pixel_width, p.pixel_height, p.format),
            (8, 5, ImageFormat::Png)
        );
        let mut gif = Vec::new();
        image::RgbImage::new(3, 2)
            .write_to(&mut std::io::Cursor::new(&mut gif), image::ImageFormat::Gif)
            .unwrap();
        let g = Picture::from_bytes(gif).unwrap();
        assert_eq!(
            (g.pixel_width, g.pixel_height, g.format),
            (3, 2, ImageFormat::Png)
        );
        assert!(Picture::from_bytes(b"not an image".to_vec()).is_none());
        assert!(Picture::from_bytes(vec![0xFF, 0xD8, 0xFF]).is_none());
    }

    #[test]
    fn blip_props() {
        let xml = blip_fill(
            r#"<a:blip r:embed="rId2"><a:alphaModFix amt="40000"/><a:lum bright="30000" contrast="-20000"/><a:grayscl/></a:blip><a:srcRect l="10000" b="25000"/><a:stretch/>"#,
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let p = Picture::from_bytes(png_bytes(2, 2))
            .unwrap()
            .with_blip_props(doc.root_element());
        assert_eq!(p.src_rect, Some([0.1, 0.0, 0.0, 0.25]));
        assert_eq!(p.lum, Some((0.3, -0.2)));
        assert_eq!(p.recolor, Some(([0; 3], [255; 3])));
        assert_eq!(p.alpha, Some(0.4));
        assert_eq!(find_blip_embed(doc.root_element()), Some("rId2"));
    }

    #[test]
    fn crop_leaving_nothing_is_ignored() {
        let xml = blip_fill(r#"<a:blip r:embed="rId2"/><a:srcRect l="60000" r="40000"/>"#);
        let doc = roxmltree::Document::parse(&xml).unwrap();
        assert_eq!(parse_src_rect(doc.root_element()), None);
    }

    #[test]
    fn svg_blip_comes_before_its_png_fallback() {
        let xml = blip_fill(
            r#"<a:blip r:embed="rIdPng"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/></a:ext></a:extLst></a:blip>"#,
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let ids: Vec<_> = find_blip_embeds(doc.root_element()).collect();
        assert_eq!(ids, ["rIdSvg", "rIdPng"]);
    }

    #[test]
    fn tiles_fill_the_frame() {
        let xml = r#"<a:tile xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" sx="100000" sy="100000"/>"#;
        let doc = roxmltree::Document::parse(xml).unwrap();
        // 36pt at 96 dpi is 48 pixels.
        let (png, w, h) = tile_picture(&png_bytes(5, 5), doc.root_element(), 36.0, 18.0).unwrap();
        assert_eq!((w, h), (48, 24));
        assert_eq!(image_dimensions(&png).map(|d| (d.0, d.1)), Some((48, 24)));
        assert!(tile_picture(&png_bytes(5, 5), doc.root_element(), 10_000.0, 10.0).is_none());
    }

    /// A PNG with a `pHYs` chunk of `ppm` pixels per metre, before `IDAT`.
    fn png_at(ppm: u32) -> Vec<u8> {
        let png = png_bytes(64, 48);
        let mut body = Vec::new();
        body.extend(ppm.to_be_bytes());
        body.extend(ppm.to_be_bytes());
        body.push(1);
        let mut chunk = 9u32.to_be_bytes().to_vec();
        chunk.extend(b"pHYs");
        chunk.extend(&body);
        chunk.extend([0; 4]); // the CRC is not checked here
        // After the signature and IHDR (8 + 25 bytes).
        [&png[..33], &chunk, &png[33..]].concat()
    }

    #[test]
    fn tiles_follow_the_stated_resolution() {
        let plain = Picture::from_bytes(png_bytes(64, 48)).unwrap();
        assert_eq!(plain.dpi, (96.0, 96.0));
        let fine = Picture::from_bytes(png_at(7559)).unwrap();
        assert!((fine.dpi.0 - 192.0).abs() < 0.01);
        let xml = blip_fill(
            r#"<a:blip r:embed="rId2"/><a:tile tx="127000" sx="150000" sy="150000" flip="x" algn="ctr"/>"#,
        );
        let doc = roxmltree::Document::parse(&xml).unwrap();
        let pic = fine.with_blip_props(doc.root_element());
        let tile = pic.tile.unwrap();
        assert_eq!(tile.offset, (10.0, 0.0));
        assert_eq!(tile.align, (0.5, 0.5));
        let (w, h) = pic.tile_size(&tile);
        // probe-backgrounds slide 11: 64 x 48 px at 192 dpi, 150 %.
        assert!((w - 36.0).abs() < 0.01 && (h - 27.0).abs() < 0.01);
        let jfif = [
            0xFF, 0xD8, 0xFF, 0xE0, 0, 16, b'J', b'F', b'I', b'F', 0, 1, 1, 1, 0, 150, 0, 150, 0, 0,
        ];
        assert_eq!(image_dpi(&jfif), Some((150.0, 150.0)));
        assert_eq!(image_dpi(&jfif[..10]), None);
    }
}
