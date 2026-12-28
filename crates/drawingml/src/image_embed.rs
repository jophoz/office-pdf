//! Writing [`Picture`]s as PDF image XObjects: re-encoding, optional
//! resampling to a target ppi, `a:lum`/duotone/alpha baked into the pixels,
//! crop through a Form XObject, and one XObject per distinct source.
//!
//! Copied from docxide-pdf `src/pdf/images.rs` without the effects (shadow,
//! glow, soft edge, reflection), EMF/SVG forms and the per-story name maps of
//! the Word layout: [`ImageEmbedder::embed`] just returns the XObject's name.

use std::collections::HashMap;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::sync::{Arc, Condvar, Mutex, PoisonError};

use pdf_out::canvas::{self, Content};
use pdf_out::deflate;
use pdf_out::display::{Image, ImageColorSpace, ImageFilter};
use pdf_writer::{Chunk, Filter, Name, Pdf, Rect, Ref};

use crate::picture::{ImageFormat, Picture};

// Excel and PowerPoint write every JPEG at libjpeg quality 75, re-encoding
// even untouched ones (xlsx/probe-images, pptx/probe-line-spacing; Word does
// the same, per docxide).
const JPEG_QUALITY: u8 = 75;

#[derive(Hash, PartialEq, Eq)]
struct ImageKey {
    data: Arc<Vec<u8>>,
    target: Option<(u32, u32)>,
    lum: Option<(u32, u32)>,
    recolor: Option<([u8; 3], [u8; 3])>,
    alpha: Option<u32>,
}

impl ImageKey {
    fn new(pic: &Picture, (display_width, display_height): (f32, f32), ppi: Option<f32>) -> Self {
        Self {
            data: Arc::clone(&pic.data),
            target: ppi.and_then(|ppi| {
                downscale_target(
                    pic.pixel_width,
                    pic.pixel_height,
                    display_width,
                    display_height,
                    ppi,
                )
            }),
            lum: pic.lum.map(|(b, c)| (b.to_bits(), c.to_bits())),
            recolor: pic.recolor,
            alpha: pic.alpha.map(f32::to_bits),
        }
    }
}

/// Writes pictures into one PDF, sharing the XObject of identical sources.
pub struct ImageEmbedder {
    target_ppi: Option<f32>,
    /// Image XObject per distinct source and processing.
    shared: HashMap<ImageKey, Ref>,
    /// Resource name per drawn XObject (an image, or a crop form around one).
    names: HashMap<Ref, String>,
    /// Crop forms by source XObject and `src_rect` bits.
    crops: HashMap<(Ref, [u32; 4]), Ref>,
    named: Vec<(String, Ref)>,
    /// The installed fonts an EMF's text is drawn with; without them the
    /// text is left out.
    font_index: Option<&'static office_fonts::FontIndex>,
    /// Fonts registered for EMF text so far.
    font_count: usize,
    /// Pictures named but not written yet ([`ImageEmbedder::flush`]).
    pending: Vec<Job>,
}

/// A picture to encode, with the references its objects take.
struct Job {
    pic: Picture,
    target: Option<(u32, u32)>,
    refs: ImageRefs,
}

#[derive(Clone, Copy)]
struct ImageRefs {
    image: Ref,
    /// Its soft mask or its palette, when it has one.
    extra: Ref,
}

impl Job {
    /// What it weighs against [`MAX_PIXELS`] while it is decoded.
    fn pixels(&self) -> u64 {
        (u64::from(self.pic.pixel_width) * u64::from(self.pic.pixel_height)).clamp(1, MAX_PIXELS)
    }

    fn run(&self) -> Chunk {
        let mut chunk = Chunk::new();
        embed_image_xobject(&mut chunk, self.refs, &self.pic, self.target);
        chunk
    }
}

/// The pixels that may be decoded at once: all the pictures in the works
/// take no more memory than the largest single one may.
struct Budget {
    free: Mutex<u64>,
    freed: Condvar,
}

/// Part of a [`Budget`], given back when dropped.
struct Share<'a>(&'a Budget, u64);

impl Budget {
    /// Wait for `pixels`, at most the whole budget.
    fn take(&self, pixels: u64) -> Share<'_> {
        let free = self.free.lock().unwrap_or_else(PoisonError::into_inner);
        let mut free = self
            .freed
            .wait_while(free, |free| *free < pixels)
            .unwrap_or_else(PoisonError::into_inner);
        *free -= pixels;
        Share(self, pixels)
    }
}

impl Drop for Share<'_> {
    fn drop(&mut self) {
        *self.0.free.lock().unwrap_or_else(PoisonError::into_inner) += self.1;
        self.0.freed.notify_all();
    }
}

/// Run `jobs` over the machine's cores; their chunks in order. None once
/// `expired` says so.
fn run_jobs(jobs: &[Job], expired: &(dyn Fn() -> bool + Sync)) -> Option<Vec<Chunk>> {
    let cores = std::thread::available_parallelism().map_or(1, usize::from);
    let next = AtomicUsize::new(0);
    let budget = Budget {
        free: Mutex::new(MAX_PIXELS),
        freed: Condvar::new(),
    };
    let work = || {
        let mut done = Vec::new();
        loop {
            let i = next.fetch_add(1, Ordering::Relaxed);
            let Some(job) = jobs.get(i) else {
                return done;
            };
            let _share = budget.take(job.pixels());
            if expired() {
                return done;
            }
            done.push((i, job.run()));
        }
    };
    let mut done = std::thread::scope(|scope| {
        // This thread works too, alone if no other can be made.
        let helpers: Vec<_> = (1..cores.min(jobs.len()))
            .map_while(|_| std::thread::Builder::new().spawn_scoped(scope, work).ok())
            .collect();
        let mut done = work();
        for helper in helpers {
            match helper.join() {
                Ok(more) => done.extend(more),
                // To whoever guards the conversion, as if it were here.
                Err(panic) => std::panic::resume_unwind(panic),
            }
        }
        done
    });
    if done.len() < jobs.len() {
        return None;
    }
    done.sort_by_key(|(i, _)| *i);
    Some(done.into_iter().map(|(_, chunk)| chunk).collect())
}

impl ImageEmbedder {
    /// `target_ppi`: downscale pictures shown above it to it. None keeps the
    /// stored pixels, as Excel's export does: Excel already reduced them to
    /// 220 ppi when it saved the file. PowerPoint keeps the original in the
    /// file and exports about 200 ppi (one measurement so far:
    /// docs/MEASUREMENTS.md); Word's online export uses 192.
    pub fn new(target_ppi: Option<f32>) -> Self {
        Self {
            target_ppi,
            shared: HashMap::new(),
            names: HashMap::new(),
            crops: HashMap::new(),
            named: Vec::new(),
            font_index: None,
            font_count: 0,
            pending: Vec::new(),
        }
    }

    /// Draw the text of EMF pictures with the installed fonts of `index`.
    /// Each picture registers the faces its text uses, subset to its
    /// characters, in its own form's resources.
    pub fn with_fonts(mut self, index: &'static office_fonts::FontIndex) -> Self {
        self.font_index = Some(index);
        self
    }

    /// The faces an EMF's text draws with, registered for it, by
    /// `office_fonts::font_key_for`.
    fn emf_fonts(
        &mut self,
        pdf: &mut Pdf,
        alloc: &mut dyn FnMut() -> Ref,
        data: &[u8],
    ) -> HashMap<String, office_fonts::FontEntry> {
        let mut out = HashMap::new();
        let Some(index) = self.font_index else {
            return out;
        };
        let mut faces: HashMap<(String, bool, bool), std::collections::HashSet<char>> =
            HashMap::new();
        for (face, bold, italic, text) in crate::metafile::emf_text(data) {
            faces
                .entry((face, bold, italic))
                .or_default()
                .extend(text.chars());
        }
        let mut faces: Vec<_> = faces.into_iter().collect();
        faces.sort_by(|a, b| a.0.cmp(&b.0));
        let embedded = office_fonts::EmbeddedFonts::new();
        let table = office_fonts::table::FontTable::new();
        let files = office_fonts::FontFiles::default();
        for ((face, bold, italic), chars) in faces {
            let ctx = office_fonts::FontContext {
                embedded_fonts: &embedded,
                font_table: &table,
                used_chars: &chars,
                word_text: false,
                extra_glyphs: None,
                font_index: index,
                font_files: &files,
            };
            self.font_count += 1;
            let name = format!("Mf{}", self.font_count);
            let entry =
                office_fonts::register_font(pdf, &face, bold, italic, name, &mut || alloc(), &ctx);
            out.insert(office_fonts::font_key_for(&face, bold, italic), entry);
        }
        out
    }

    /// Encode and write the pictures embedded so far, several at a time:
    /// call it before finishing the document, or they are missing from it.
    /// `expired` is asked before each one; false when it stopped the work.
    #[must_use]
    pub fn flush(&mut self, pdf: &mut Pdf, expired: &(dyn Fn() -> bool + Sync)) -> bool {
        let jobs = std::mem::take(&mut self.pending);
        let Some(chunks) = run_jobs(&jobs, expired) else {
            return false;
        };
        for chunk in &chunks {
            pdf.extend(chunk);
        }
        true
    }

    /// Every XObject handed out so far with its resource name (`Im1`, …), to
    /// list in the resources of the pages that draw them.
    pub fn xobjects(&self) -> &[(String, Ref)] {
        &self.named
    }

    /// Embed `pic`, shown in a frame of `display` points (width, height), and
    /// return its resource name. Draw it with [`draw_image`]. A cropped
    /// picture (`a:srcRect`) is wrapped in a Form XObject whose unit-square
    /// BBox clips the scaled and offset source, so the draw stays the same.
    /// The pixels are only written by [`ImageEmbedder::flush`].
    pub fn embed(
        &mut self,
        pdf: &mut Pdf,
        alloc: &mut dyn FnMut() -> Ref,
        pic: &Picture,
        display: (f32, f32),
    ) -> String {
        // The frame shows only the crop window, so the whole source is drawn at
        // frame / visible fraction; downscaling must see that extent.
        let source_size = match pic.src_rect {
            Some([l, t, r, b]) => (display.0 / (1.0 - l - r), display.1 / (1.0 - t - b)),
            None => display,
        };
        let key = ImageKey::new(pic, source_size, self.target_ppi);
        let target = key.target;
        let inner_ref = match self.shared.get(&key) {
            Some(&r) => r,
            None => {
                let r = match pic.format {
                    ImageFormat::Emf | ImageFormat::Svg => {
                        let fonts = match pic.format {
                            ImageFormat::Emf => self.emf_fonts(pdf, alloc, &pic.data),
                            _ => HashMap::new(),
                        };
                        crate::metafile::form_xobject(
                            pic.format, &pic.data, pdf, alloc, &fonts, pic.lum,
                        )
                        .unwrap_or_else(|| {
                            let r = alloc();
                            write_placeholder(pdf, r);
                            r
                        })
                    }
                    _ => {
                        let refs = ImageRefs {
                            image: alloc(),
                            extra: alloc(),
                        };
                        let job = Job {
                            pic: pic.clone(),
                            target,
                            refs,
                        };
                        // A recording belongs to this thread.
                        if canvas::recording() {
                            pdf.extend(&job.run());
                        } else {
                            self.pending.push(job);
                        }
                        refs.image
                    }
                };
                self.shared.insert(key, r);
                r
            }
        };
        let Some(src_rect) = pic.src_rect else {
            return self.name(inner_ref);
        };
        let crop_key = (inner_ref, src_rect.map(f32::to_bits));
        if let Some(&form_ref) = self.crops.get(&crop_key) {
            return self.name(form_ref);
        }
        let mut content = Content::new();
        content.transform(crop_matrix(src_rect));
        content.x_object(Name(b"Src"));
        let form_ref = alloc();
        canvas::capture_form(
            form_ref,
            [0.0, 0.0, 1.0, 1.0],
            content.take_recording(),
            &[("Src", inner_ref)],
        );
        let bytes = content.finish();
        let mut form = pdf.form_xobject(form_ref, &bytes);
        form.bbox(Rect::new(0.0, 0.0, 1.0, 1.0));
        form.resources().x_objects().pair(Name(b"Src"), inner_ref);
        drop(form);
        self.crops.insert(crop_key, form_ref);
        self.name(form_ref)
    }

    /// The `Im{n}` resource name of an XObject, assigned on first use.
    pub fn name(&mut self, xobj_ref: Ref) -> String {
        if let Some(name) = self.names.get(&xobj_ref) {
            return name.clone();
        }
        let name = format!("Im{}", self.named.len() + 1);
        self.named.push((name.clone(), xobj_ref));
        self.names.insert(xobj_ref, name.clone());
        name
    }
}

/// Draw an embedded picture into the box (x, y, w, h), in PDF space (y up,
/// origin at the bottom-left of the box).
pub fn draw_image(content: &mut Content, name: &str, [x, y, w, h]: [f32; 4]) {
    content.save_state();
    content.transform([w, 0.0, 0.0, h, x, y]);
    content.x_object(Name(name.as_bytes()));
    content.restore_state();
}

/// The pixel size to downscale to when the picture is shown above `ppi`;
/// None when it is not, or the result would not be smaller.
fn downscale_target(
    pixel_w: u32,
    pixel_h: u32,
    display_w: f32,
    display_h: f32,
    ppi: f32,
) -> Option<(u32, u32)> {
    if !(display_w > 0.0 && display_h > 0.0 && display_w.is_finite() && display_h.is_finite())
        || !(ppi > 0.0 && ppi.is_finite())
    {
        return None;
    }
    let eff_dpi_x = pixel_w as f32 / (display_w / 72.0);
    let eff_dpi_y = pixel_h as f32 / (display_h / 72.0);
    let eff_dpi = eff_dpi_x.max(eff_dpi_y);

    if eff_dpi <= ppi {
        return None;
    }

    let target_w = ((display_w / 72.0) * ppi).round() as u32;
    let target_h = ((display_h / 72.0) * ppi).round() as u32;

    if target_w >= pixel_w || target_h >= pixel_h || target_w < 4 || target_h < 4 {
        return None;
    }

    Some((target_w, target_h))
}

/// Office picture brightness/contrast (`a:lum`, fractions of ±1.0) on 8-bit
/// samples: contrast scales about mid-grey, brightness offsets, then clamp.
/// Same mapping LibreOffice uses for its DrawingML import; Office's exact
/// curve is undocumented.
pub fn apply_lum(samples: &mut [u8], bright: f32, contrast: f32) {
    let c = contrast.clamp(-1.0, 1.0) * 127.0;
    let scale = if c >= 0.0 {
        128.0 / (128.0 - c)
    } else {
        (128.0 + c) / 128.0
    };
    let offset = bright.clamp(-1.0, 1.0) * 255.0;
    let lut: [u8; 256] = std::array::from_fn(|v| {
        ((v as f32 - 128.0) * scale + 128.0 + offset)
            .round()
            .clamp(0.0, 255.0) as u8
    });
    for s in samples {
        *s = lut[*s as usize];
    }
}

/// A picture's `lum` and `recolor` on packed RGB samples: the duotone maps
/// each pixel's luminance to a point on the ramp between its two colours.
fn apply_blip_colors(pic: &Picture, rgb: &mut [u8]) {
    if let Some((bright, contrast)) = pic.lum {
        apply_lum(rgb, bright, contrast);
    }
    let Some((dark, light)) = pic.recolor else {
        return;
    };
    let ramp: [[u8; 3]; 256] = std::array::from_fn(|l| {
        std::array::from_fn(|i| {
            (dark[i] as f32 + (light[i] as f32 - dark[i] as f32) * l as f32 / 255.0).round() as u8
        })
    });
    for px in rgb.as_chunks_mut::<3>().0 {
        let luma = (299 * px[0] as u32 + 587 * px[1] as u32 + 114 * px[2] as u32 + 500) / 1000;
        px.copy_from_slice(&ramp[luma as usize]);
    }
}

/// Encode an RGB image as JPEG, returning the bytes. Returns `None` on failure.
fn encode_jpeg(rgb: &image::RgbImage) -> Option<Vec<u8>> {
    let mut buf = Vec::new();
    let mut encoder = image::codecs::jpeg::JpegEncoder::new_with_quality(&mut buf, JPEG_QUALITY);
    match encoder.encode_image(rgb) {
        Ok(()) => Some(buf),
        Err(e) => {
            log::warn!("JPEG encode failed: {e}");
            None
        }
    }
}

/// A PNG or BMP stored at 1 bit per pixel. Word keeps the stored depth: such a
/// source stays 1 bit per sample, while an 8-bit RGB source drawn in black and
/// white only stays RGB.
fn stored_one_bit(data: &[u8]) -> bool {
    if data.starts_with(b"\x89PNG\r\n\x1a\n") {
        return data.get(24) == Some(&1);
    }
    if data.starts_with(b"BM") && data.len() >= 30 {
        // Bit count sits after the 14-byte file header and the info header's
        // size, width and height fields (BITMAPCOREHEADER packs them shorter).
        let core = u32::from_le_bytes([data[14], data[15], data[16], data[17]]) == 12;
        let at = if core { 24 } else { 28 };
        return u16::from_le_bytes([data[at], data[at + 1]]) == 1;
    }
    false
}

/// Every pixel pure black or pure white and opaque: the only content a 1-bit
/// gray sample can carry (a two-colour palette may hold other colours).
fn is_bilevel(img: &image::DynamicImage) -> bool {
    use image::GenericImageView;
    img.pixels()
        .all(|(_, _, p)| p[3] == 255 && p[0] == p[1] && p[1] == p[2] && (p[0] == 0 || p[0] == 255))
}

/// Pack RGB samples into 1-bit DeviceGray rows (MSB first, rows byte-aligned),
/// thresholding resampled greys back to black and white.
fn pack_bilevel(rgb: &[u8], w: u32, h: u32) -> Vec<u8> {
    let stride = (w as usize).div_ceil(8);
    let mut out = vec![0u8; stride * h as usize];
    for (i, px) in rgb.as_chunks::<3>().0.iter().enumerate() {
        if px[0] >= 128 {
            let (x, y) = (i % w as usize, i / w as usize);
            out[y * stride + x / 8] |= 0x80 >> (x % 8);
        }
    }
    out
}

/// Fallback PNG decoder using the `png` crate directly. The `image` crate's
/// format-pinned reader can fail on interlaced or unusual PNGs; this handles
/// those cases by decoding to 8-bit gray or color.
///
/// A non-interlaced PNG whose image data ends early keeps the rows that
/// decode, and the rest of the image stays zero (black, or transparent with
/// alpha), as in Word.
fn decode_png_raw(data: &[u8]) -> Option<image::DynamicImage> {
    use image::{DynamicImage, ImageBuffer};
    let mut decoder = png::Decoder::new(std::io::Cursor::new(data));
    decoder.set_transformations(png::Transformations::normalize_to_color8());
    let mut reader = decoder.read_info().ok()?;
    let (w, h) = (reader.info().width, reader.info().height);
    let size = reader
        .output_buffer_size()
        .filter(|&n| n as u64 <= MAX_DECODED_BYTES)?;
    let mut buf = vec![0u8; size];
    let decoded = reader.next_frame(&mut buf);
    if reader.info().interlaced {
        decoded.ok()?;
    }
    Some(match reader.output_color_type().0 {
        png::ColorType::Rgba => DynamicImage::ImageRgba8(ImageBuffer::from_raw(w, h, buf)?),
        png::ColorType::Rgb => DynamicImage::ImageRgb8(ImageBuffer::from_raw(w, h, buf)?),
        png::ColorType::GrayscaleAlpha => {
            DynamicImage::ImageLumaA8(ImageBuffer::from_raw(w, h, buf)?)
        }
        png::ColorType::Grayscale => DynamicImage::ImageLuma8(ImageBuffer::from_raw(w, h, buf)?),
        png::ColorType::Indexed => return None,
    })
}

/// An opaque palette PNG of 2 to 8 bits as stored: its RGB palette and its
/// packed index rows (byte-aligned, as PDF reads them).
struct PaletteImage {
    palette: Vec<u8>,
    bits: u8,
    rows: Vec<u8>,
    width: u32,
    height: u32,
}

/// Word keeps an opaque palette PNG it does not resample as an Indexed image
/// at the stored depth; one with tRNS becomes RGB plus an SMask, and 1-bit
/// black-and-white ones go DeviceGray (`stored_one_bit`).
fn palette_png(data: &[u8]) -> Option<PaletteImage> {
    let mut reader = png::Decoder::new(std::io::Cursor::new(data))
        .read_info()
        .ok()?;
    let info = reader.info();
    if info.color_type != png::ColorType::Indexed
        || info.trns.is_some()
        || info.bit_depth == png::BitDepth::One
    {
        return None;
    }
    let palette = info.palette.as_deref()?.to_vec();
    let bits = info.bit_depth as u8;
    let (width, height) = (info.width, info.height);
    let size = reader
        .output_buffer_size()
        .filter(|&n| n as u64 <= MAX_DECODED_BYTES)?;
    let mut rows = vec![0u8; size];
    reader.next_frame(&mut rows).ok()?;
    Some(PaletteImage {
        palette,
        bits,
        rows,
        width,
        height,
    })
}

/// Write an 8-bit image XObject, its color space picked from the component
/// count (1=gray, 4=cmyk, else rgb), with an optional soft mask.
fn write_image_xobject(
    pdf: &mut Chunk,
    xobj_ref: Ref,
    data: &[u8],
    filter: Filter,
    (w, h): (u32, u32),
    components: u8,
    smask: Option<Ref>,
) {
    canvas::capture_image(
        xobj_ref,
        || {
            Image::new(
                (w, h),
                match components {
                    1 => ImageColorSpace::Gray,
                    4 => ImageColorSpace::Cmyk,
                    _ => ImageColorSpace::Rgb,
                },
                8,
                match filter {
                    Filter::DctDecode => ImageFilter::Jpeg,
                    _ => ImageFilter::Flate,
                },
                data.to_vec(),
                matches!(filter, Filter::DctDecode),
            )
        },
        smask,
    );
    let mut xobj = pdf.image_xobject(xobj_ref, data);
    xobj.filter(filter);
    xobj.width(w as i32);
    xobj.height(h as i32);
    match components {
        1 => xobj.color_space().device_gray(),
        4 => xobj.color_space().device_cmyk(),
        _ => xobj.color_space().device_rgb(),
    };
    xobj.bits_per_component(8);
    // Word smooths only its JPEGs.
    if matches!(filter, Filter::DctDecode) {
        xobj.interpolate(true);
    }
    if let Some(mask_ref) = smask {
        xobj.s_mask(mask_ref);
    }
}

/// Embed a DeviceGray SMask image XObject from deflate-compressed pixel data.
fn write_gray_mask_xobject(pdf: &mut Chunk, mask_ref: Ref, compressed: &[u8], w: u32, h: u32) {
    canvas::capture_image(
        mask_ref,
        || {
            Image::new(
                (w, h),
                ImageColorSpace::Gray,
                8,
                ImageFilter::Flate,
                compressed.to_vec(),
                false,
            )
        },
        None,
    );
    let mut mask = pdf.image_xobject(mask_ref, compressed);
    mask.filter(Filter::FlateDecode);
    mask.width(w as i32);
    mask.height(h as i32);
    mask.color_space().device_gray();
    mask.bits_per_component(8);
}

/// A 1×1 white image, for a picture that does not decode.
fn write_placeholder(pdf: &mut Chunk, xobj_ref: Ref) {
    canvas::capture_image(
        xobj_ref,
        || {
            Image::new(
                (1, 1),
                ImageColorSpace::Rgb,
                8,
                ImageFilter::None,
                vec![255, 255, 255],
                false,
            )
        },
        None,
    );
    let mut xobj = pdf.image_xobject(xobj_ref, &[255, 255, 255]);
    xobj.width(1);
    xobj.height(1);
    xobj.color_space().device_rgb();
    xobj.bits_per_component(8);
}

/// Matrix mapping the visible crop window of a unit-square image onto the unit square.
/// `src_rect` is (l, t, r, b) as fractions of the source. Image space is y-up, so the
/// bottom crop is the vertical offset.
fn crop_matrix([l, t, r, b]: [f32; 4]) -> [f32; 6] {
    let sx = 1.0 / (1.0 - l - r);
    let sy = 1.0 / (1.0 - t - b);
    [sx, 0.0, 0.0, sy, -l * sx, -b * sy]
}

/// How opaque each part of `pic`'s frame is, crop and opacity applied: width,
/// height and one byte a pixel, rows top down, at most [`MAX_MASK_SIDE`] a
/// side; None when it is opaque all over.
///
/// ponytail: a vector picture (EMF, SVG) gives an empty mask, so it casts no
/// shadow; its form would have to be rasterised.
pub fn opacity_mask(pic: &Picture) -> Option<(u32, u32, Vec<u8>)> {
    let opacity = pic.alpha.unwrap_or(1.0).clamp(0.0, 1.0);
    let whole = |v: f32| Some((1, 1, vec![(v * 255.0).round() as u8]));
    let crop = pic.src_rect.unwrap_or([0.0; 4]);
    let padded = crop.iter().any(|&v| v < 0.0);
    let decoded = match pic.format {
        ImageFormat::Emf | ImageFormat::Svg => return whole(0.0),
        _ if u64::from(pic.pixel_width) * u64::from(pic.pixel_height) > MAX_PIXELS => {
            return whole(0.0);
        }
        ImageFormat::Png => {
            let reader = image::ImageReader::with_format(
                std::io::Cursor::new(pic.data.as_slice()),
                image::ImageFormat::Png,
            );
            reader.decode().ok().or_else(|| decode_png_raw(&pic.data))
        }
        ImageFormat::Jpeg | ImageFormat::Bmp => None,
    }
    .filter(|d| d.color().has_alpha());
    if decoded.is_none() && !padded {
        return if opacity < 1.0 { whole(opacity) } else { None };
    }
    let alpha = decoded.map(|d| {
        let d = if d.width().max(d.height()) > MAX_MASK_SIDE {
            d.thumbnail(MAX_MASK_SIDE, MAX_MASK_SIDE)
        } else {
            d
        };
        d.into_rgba8()
    });
    let (sw, sh) = alpha
        .as_ref()
        .map_or((MAX_MASK_SIDE, MAX_MASK_SIDE), |a| a.dimensions());
    let [l, t, r, b] = crop;
    let side =
        |n: u32, visible: f32| ((n as f32 * visible).round().max(1.0) as u32).min(MAX_MASK_SIDE);
    let (w, h) = (side(sw, 1.0 - l - r), side(sh, 1.0 - t - b));
    let mut out = Vec::with_capacity((w * h) as usize);
    for y in 0..h {
        let v = t + (y as f32 + 0.5) / h as f32 * (1.0 - t - b);
        for x in 0..w {
            let u = l + (x as f32 + 0.5) / w as f32 * (1.0 - l - r);
            let inside = (0.0..1.0).contains(&u) && (0.0..1.0).contains(&v);
            let a = match &alpha {
                _ if !inside => 0,
                Some(a) => {
                    let (px, py) = ((u * sw as f32) as u32, (v * sh as f32) as u32);
                    a.get_pixel(px.min(sw - 1), py.min(sh - 1))[3]
                }
                None => 255,
            };
            out.push((f32::from(a) * opacity).round() as u8);
        }
    }
    Some((w, h, out))
}

/// The largest side of an [`opacity_mask`], in pixels.
const MAX_MASK_SIDE: u32 = 1024;

/// The most bytes a decoded picture may take: the `image` crate's default
/// allocation limit, which its own readers already apply.
const MAX_DECODED_BYTES: u64 = 512 * 1024 * 1024;

/// The most pixels a picture may have to be decoded: [`MAX_DECODED_BYTES`]
/// at 8-bit RGBA. A larger one is never decoded (its buffers would not fit
/// in memory) and is drawn as the 1×1 placeholder.
const MAX_PIXELS: u64 = MAX_DECODED_BYTES / 4;

/// Write the image XObject, downscaled to `target`.
fn embed_image_xobject(
    pdf: &mut Chunk,
    refs: ImageRefs,
    pic: &Picture,
    target: Option<(u32, u32)>,
) {
    let xobj_ref = refs.image;
    if u64::from(pic.pixel_width) * u64::from(pic.pixel_height) > MAX_PIXELS {
        log::warn!(
            "picture of {}x{} pixels is too large to decode: writing a 1x1 placeholder",
            pic.pixel_width,
            pic.pixel_height
        );
        write_placeholder(pdf, xobj_ref);
        return;
    }
    match pic.format {
        ImageFormat::Jpeg => embed_jpeg(pdf, xobj_ref, pic, target),
        ImageFormat::Png | ImageFormat::Bmp => embed_raster(pdf, refs, pic, target),
        ImageFormat::Emf | ImageFormat::Svg => write_placeholder(pdf, xobj_ref),
    }
}

/// Decode -> resize / recolour -> re-encode as JPEG. Word always re-encodes at
/// the picture's own pixel size, so take this path even when no resize is
/// needed; `target` only decides the size. A decode failure embeds the
/// original bytes.
fn embed_jpeg(pdf: &mut Chunk, xobj_ref: Ref, pic: &Picture, target: Option<(u32, u32)>) {
    let reader = image::ImageReader::with_format(
        std::io::Cursor::new(pic.data.as_slice()),
        image::ImageFormat::Jpeg,
    );
    if let Ok(decoded) = reader.decode() {
        let resized = match target {
            Some((tw, th)) => decoded.resize_exact(tw, th, image::imageops::FilterType::Lanczos3),
            None => decoded,
        };
        let mut rgb = resized.into_rgb8();
        // ponytail: a JPEG's alphaModFix is not applied.
        apply_blip_colors(pic, &mut rgb);
        let (tw, th) = rgb.dimensions();
        if let Some(jpeg_buf) = encode_jpeg(&rgb) {
            log::debug!(
                "Re-encoded JPEG {}x{} -> {tw}x{th} ({} -> {} bytes)",
                pic.pixel_width,
                pic.pixel_height,
                pic.data.len(),
                jpeg_buf.len()
            );
            write_image_xobject(
                pdf,
                xobj_ref,
                &jpeg_buf,
                Filter::DctDecode,
                (tw, th),
                3,
                None,
            );
            return;
        }
    }
    write_image_xobject(
        pdf,
        xobj_ref,
        &pic.data,
        Filter::DctDecode,
        (pic.pixel_width, pic.pixel_height),
        pic.jpeg_components,
        None,
    );
}

fn embed_raster(
    pdf: &mut Chunk,
    ImageRefs {
        image: xobj_ref,
        extra: extra_ref,
    }: ImageRefs,
    pic: &Picture,
    target: Option<(u32, u32)>,
) {
    let untouched = target.is_none() && !pic.recolored() && pic.alpha.is_none();
    if let Some(p) = untouched.then(|| palette_png(&pic.data)).flatten() {
        // The palette goes in its own Flate stream, as in Word's files.
        let lookup = deflate(&p.palette, 6);
        pdf.stream(extra_ref, &lookup).filter(Filter::FlateDecode);
        let data = deflate(&p.rows, 6);
        canvas::capture_image(
            xobj_ref,
            || {
                Image::new(
                    (p.width, p.height),
                    ImageColorSpace::IndexedRgb {
                        palette: p.palette.clone(),
                    },
                    p.bits,
                    ImageFilter::Flate,
                    data.clone(),
                    false,
                )
            },
            None,
        );
        let mut xobj = pdf.image_xobject(xobj_ref, &data);
        xobj.filter(Filter::FlateDecode);
        xobj.width(p.width as i32);
        xobj.height(p.height as i32);
        xobj.insert(Name(b"ColorSpace"))
            .array()
            .item(Name(b"Indexed"))
            .item(Name(b"DeviceRGB"))
            .item((p.palette.len() / 3) as i32 - 1)
            .item(extra_ref);
        xobj.bits_per_component(p.bits as i32);
        return;
    }
    let img_fmt = match pic.format {
        ImageFormat::Bmp => image::ImageFormat::Bmp,
        _ => image::ImageFormat::Png,
    };
    let reader =
        image::ImageReader::with_format(std::io::Cursor::new(pic.data.as_slice()), img_fmt);
    // The `png` crate directly, for PNGs the image crate's reader can't decode.
    let Some(decoded) = reader.decode().ok().or_else(|| decode_png_raw(&pic.data)) else {
        log::warn!("picture decode failed: writing a 1x1 placeholder");
        write_placeholder(pdf, xobj_ref);
        return;
    };

    let bilevel = stored_one_bit(&pic.data) && is_bilevel(&decoded);
    let decoded = match target {
        Some((tw, th)) => {
            log::debug!(
                "Downscaling PNG/BMP {}x{} -> {tw}x{th}",
                decoded.width(),
                decoded.height()
            );
            decoded.resize_exact(tw, th, image::imageops::FilterType::Lanczos3)
        }
        None => decoded,
    };

    let rgba: image::RgbaImage = decoded.to_rgba8();
    let (w, h) = (rgba.width(), rgba.height());
    let pixel_count = (w as usize) * (h as usize);

    // Single pass: split RGBA into RGB + alpha, detect transparency
    let mut rgb_data = Vec::with_capacity(pixel_count * 3);
    let mut alpha_data = Vec::with_capacity(pixel_count);
    let mut has_alpha = false;
    for p in rgba.pixels() {
        rgb_data.extend_from_slice(&p.0[..3]);
        alpha_data.push(p.0[3]);
        has_alpha |= p.0[3] < 255;
    }
    apply_blip_colors(pic, &mut rgb_data);
    if let Some(opacity) = pic.alpha {
        for a in &mut alpha_data {
            *a = (*a as f32 * opacity).round() as u8;
        }
        has_alpha = true;
    }

    // Word keeps a black-and-white source at 1 bit per sample (DeviceGray,
    // Flate, no Interpolate) even after downsampling.
    if bilevel && !has_alpha && !pic.recolored() {
        let packed = pack_bilevel(&rgb_data, w, h);
        let data = deflate(&packed, 6);
        canvas::capture_image(
            xobj_ref,
            || {
                Image::new(
                    (w, h),
                    ImageColorSpace::Gray,
                    1,
                    ImageFilter::Flate,
                    data.clone(),
                    false,
                )
            },
            None,
        );
        let mut xobj = pdf.image_xobject(xobj_ref, &data);
        xobj.filter(Filter::FlateDecode);
        xobj.width(w as i32);
        xobj.height(h as i32);
        xobj.color_space().device_gray();
        xobj.bits_per_component(1);
        return;
    }

    let smask_ref = has_alpha.then(|| {
        let compressed_alpha = deflate(&alpha_data, 6);
        write_gray_mask_xobject(pdf, extra_ref, &compressed_alpha, w, h);
        extra_ref
    });

    // Try both JPEG and Flate, pick whichever is smaller.
    // JPEG wins for photographic content; Flate wins for synthetic/chart images.
    let compressed_rgb = deflate(&rgb_data, 6);
    let jpeg_buf = image::RgbImage::from_raw(w, h, rgb_data)
        .and_then(|rgb| encode_jpeg(&rgb))
        .filter(|j| j.len() < compressed_rgb.len());
    let (filter, data) = match jpeg_buf {
        Some(jpeg) => (Filter::DctDecode, jpeg),
        None => (Filter::FlateDecode, compressed_rgb),
    };
    write_image_xobject(pdf, xobj_ref, &data, filter, (w, h), 3, smask_ref);
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::picture::tests::png_bytes;

    fn embed_all(pics: &[(&Picture, (f32, f32))]) -> (Vec<String>, ImageEmbedder, Vec<u8>) {
        embed_all_at(pics, Some(192.0))
    }

    fn embed_all_at(
        pics: &[(&Picture, (f32, f32))],
        ppi: Option<f32>,
    ) -> (Vec<String>, ImageEmbedder, Vec<u8>) {
        let mut pdf = Pdf::new();
        let mut next = 0;
        let mut alloc = || {
            next += 1;
            Ref::new(next)
        };
        let mut embedder = ImageEmbedder::new(ppi);
        let names = pics
            .iter()
            .map(|(p, size)| embedder.embed(&mut pdf, &mut alloc, p, *size))
            .collect();
        assert!(embedder.flush(&mut pdf, &|| false));
        (names, embedder, pdf.finish())
    }

    fn count(haystack: &[u8], needle: &[u8]) -> usize {
        haystack
            .windows(needle.len())
            .filter(|w| *w == needle)
            .count()
    }

    #[test]
    fn identical_pictures_share_their_image_xobject() {
        let data = Arc::new(png_bytes(8, 8));
        let base = Picture::from_bytes(data.to_vec()).unwrap();
        let plain = Picture {
            data: Arc::clone(&data),
            ..base.clone()
        };
        let left = Picture {
            src_rect: Some([0.0, 0.0, 0.5, 0.0]),
            ..plain.clone()
        };
        let right = Picture {
            src_rect: Some([0.5, 0.0, 0.0, 0.0]),
            ..plain.clone()
        };
        let gray = Picture {
            recolor: Some(([0; 3], [255; 3])),
            ..plain.clone()
        };
        let size = (36.0, 36.0);
        let (names, embedder, pdf) = embed_all(&[
            (&plain, size),
            (&plain, size),
            (&left, size),
            (&right, size),
            (&left, size),
            (&gray, size),
        ]);
        assert_eq!(names[0], names[1], "same picture, same name");
        assert_eq!(names[2], names[4], "same crop, same form");
        assert_ne!(names[2], names[3], "each crop keeps its own form");
        assert_eq!(
            count(&pdf, b"/Subtype /Image"),
            2,
            "plain and cropped share one source; the grayscale one is its own"
        );
        assert_eq!(embedder.xobjects().len(), 4);
    }

    #[test]
    fn large_pictures_resample_to_the_target_ppi() {
        // 800 px shown at 72pt is 800 ppi: resampled to 192 px at 192 ppi.
        assert_eq!(
            downscale_target(800, 400, 72.0, 36.0, 192.0),
            Some((192, 96))
        );
        assert_eq!(
            downscale_target(800, 400, 72.0, 36.0, 200.0),
            Some((200, 100))
        );
        assert_eq!(downscale_target(100, 100, 72.0, 72.0, 192.0), None);
        assert_eq!(downscale_target(800, 400, 0.0, 36.0, 192.0), None);
        assert_eq!(downscale_target(800, 400, 72.0, 36.0, f32::NAN), None);
        let pic = Picture::from_bytes(png_bytes(800, 400)).unwrap();
        let (_, _, pdf) = embed_all(&[(&pic, (72.0, 36.0))]);
        assert_eq!(count(&pdf, b"/Width 192"), 1);
    }

    #[test]
    fn excel_keeps_the_stored_pixels() {
        // Excel exports the 220 ppi pixels it saved: no target.
        let pic = Picture::from_bytes(png_bytes(800, 400)).unwrap();
        let (_, _, pdf) = embed_all_at(&[(&pic, (72.0, 36.0))], None);
        assert_eq!(count(&pdf, b"/Width 800"), 1);
    }

    #[test]
    fn undecodable_picture_becomes_placeholder() {
        let mut data = png_bytes(4, 4);
        data.truncate(40);
        let pic = Picture::from_bytes(data).unwrap();
        let (names, _, pdf) = embed_all(&[(&pic, (10.0, 10.0))]);
        assert_eq!(names, ["Im1"]);
        assert_eq!(count(&pdf, b"/Width 1"), 1);
    }

    #[test]
    fn alpha_mod_fix_adds_a_soft_mask() {
        let pic = Picture {
            alpha: Some(0.5),
            ..Picture::from_bytes(png_bytes(4, 4)).unwrap()
        };
        let (_, _, pdf) = embed_all(&[(&pic, (10.0, 10.0))]);
        assert_eq!(count(&pdf, b"/SMask"), 1);
    }

    #[test]
    fn draw_image_scales_unit_square_into_box() {
        let mut c = Content::new();
        draw_image(&mut c, "Im1", [10.0, 20.0, 30.0, 40.0]);
        let s = String::from_utf8(c.finish().to_vec()).unwrap();
        assert!(s.contains("30 0 0 40 10 20 cm"), "{s}");
        assert!(s.contains("/Im1 Do"), "{s}");
    }

    #[test]
    fn bilevel_sources_pack_to_one_bit_rows() {
        let luma = |w, h, px: Vec<u8>| {
            image::DynamicImage::ImageLuma8(image::GrayImage::from_raw(w, h, px).unwrap())
        };
        assert!(is_bilevel(&luma(3, 2, vec![0, 255, 0, 255, 255, 0])));
        assert!(!is_bilevel(&luma(1, 1, vec![128])));
        // Three pixels per row: one byte per row, MSB first, zero-padded.
        let rgb: Vec<u8> = [0u8, 255, 0, 255, 255, 0]
            .iter()
            .flat_map(|&v| [v, v, v])
            .collect();
        assert_eq!(pack_bilevel(&rgb, 3, 2), vec![0b0100_0000, 0b1100_0000]);
    }

    #[test]
    fn stored_depth_is_read_from_png_and_bmp_headers() {
        let png = |depth: u8| {
            let mut d = b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x03\0\0\0\x02".to_vec();
            d.extend_from_slice(&[depth, 0, 0, 0, 0]);
            d
        };
        assert!(stored_one_bit(&png(1)));
        assert!(!stored_one_bit(&png(8)));
        let bmp = |header_size: u32, bits: u16| {
            let mut d = b"BM".to_vec();
            d.resize(14, 0);
            d.extend_from_slice(&header_size.to_le_bytes());
            d.resize(if header_size == 12 { 24 } else { 28 }, 0);
            d.extend_from_slice(&bits.to_le_bytes());
            d.resize(40, 0);
            d
        };
        assert!(stored_one_bit(&bmp(40, 1)));
        assert!(stored_one_bit(&bmp(12, 1)));
        assert!(!stored_one_bit(&bmp(40, 24)));
        assert!(!stored_one_bit(b"GIF89a"));
    }

    #[test]
    fn opaque_palette_pngs_keep_their_indices() {
        let encode = |depth: png::BitDepth, trns: Option<Vec<u8>>, rows: &[u8]| {
            let mut out = Vec::new();
            let mut enc = png::Encoder::new(&mut out, 3, 2);
            enc.set_color(png::ColorType::Indexed);
            enc.set_depth(depth);
            enc.set_palette(vec![255, 0, 0, 0, 0, 255, 9, 9, 9]);
            if let Some(t) = trns {
                enc.set_trns(t);
            }
            enc.write_header().unwrap().write_image_data(rows).unwrap();
            out
        };
        // Three 4-bit pixels per row pack into two bytes.
        let p = palette_png(&encode(
            png::BitDepth::Four,
            None,
            &[0x01, 0x20, 0x21, 0x00],
        ))
        .unwrap();
        assert_eq!((p.bits, p.width, p.height), (4, 3, 2));
        assert_eq!(p.rows, [0x01, 0x20, 0x21, 0x00]);
        assert_eq!(p.palette.len(), 9);
        assert!(palette_png(&encode(png::BitDepth::Eight, Some(vec![0]), &[0; 6])).is_none());
        assert!(palette_png(&encode(png::BitDepth::One, None, &[0, 0])).is_none());
    }

    #[test]
    fn lum_washes_out_faint_ink_but_keeps_dark_ink() {
        let mut px = [200u8, 190, 220, 60, 60, 150, 128, 0, 255];
        apply_lum(&mut px, 0.3, 0.3);
        assert_eq!(&px[..3], &[255, 255, 255]);
        assert!(px[3] < 140 && px[5] < 240, "{px:?}");
        assert_eq!(px[6], 205); // mid-grey: unchanged by contrast, +76.5 brightness
        assert_eq!(px[7], 22); // (0-128)*1.424+128+76.5
        assert_eq!(px[8], 255);
    }

    #[test]
    fn lum_zero_is_identity_and_negative_contrast_flattens() {
        let mut px: Vec<u8> = (0..=255).step_by(51).map(|v| v as u8).collect();
        let orig = px.clone();
        apply_lum(&mut px, 0.0, 0.0);
        assert_eq!(px, orig);
        apply_lum(&mut px, 0.0, -1.0);
        assert!(px.iter().all(|&v| (v as i32 - 128).abs() <= 2), "{px:?}");
    }

    #[test]
    fn crop_matrix_maps_visible_window_onto_unit_square() {
        // Image space is y-up: a top crop needs no offset, a bottom crop shifts the
        // source down. A negative crop enlarges the window past the source (blank pad).
        let cases = [
            ([0.25, 0.0, 0.25, 0.0], [2.0, 0.0, 0.0, 1.0, -0.5, 0.0]),
            ([0.0, 0.5, 0.0, 0.0], [1.0, 0.0, 0.0, 2.0, 0.0, 0.0]),
            ([0.0, 0.0, 0.0, 0.5], [1.0, 0.0, 0.0, 2.0, 0.0, -1.0]),
            (
                [-0.2, 0.0, 0.0, 0.0],
                [1.0 / 1.2, 0.0, 0.0, 1.0, 0.2 / 1.2, 0.0],
            ),
        ];
        for (rect, want) in cases {
            let got = crop_matrix(rect);
            for (g, w) in got.iter().zip(want) {
                assert!((g - w).abs() < 1e-5, "{rect:?}: {got:?} != {want:?}");
            }
        }
    }

    #[test]
    fn many_pictures_come_out_in_order_and_stop_when_late() {
        let pics: Vec<Picture> = (1..40)
            .map(|i| Picture::from_bytes(png_bytes(i, 3)).unwrap())
            .collect();
        let all: Vec<_> = pics.iter().map(|p| (p, (10.0, 10.0))).collect();
        let (names, _, pdf) = embed_all(&all);
        assert_eq!(names.len(), 39);
        assert_eq!(pdf, embed_all(&all).2);
        let at = |i: usize| {
            let width = format!("/Width {i}\n");
            let found = pdf.windows(width.len()).position(|w| w == width.as_bytes());
            found.unwrap_or_else(|| panic!("no picture {i} wide"))
        };
        assert!((1..39).all(|i| at(i) < at(i + 1)));

        let mut pdf = Pdf::new();
        let mut next = 0;
        let mut alloc = || {
            next += 1;
            Ref::new(next)
        };
        let mut embedder = ImageEmbedder::new(None);
        embedder.embed(&mut pdf, &mut alloc, &pics[0], (10.0, 10.0));
        assert!(!embedder.flush(&mut pdf, &|| true));
    }
}
