//! Bounds on what a damaged or hostile file may cost: the memory and stack of
//! its parts, and the time of its conversion.

use std::cell::Cell;
use std::time::Duration;
#[cfg(not(target_arch = "wasm32"))]
use std::time::Instant;

/// Bytes one part, and all of them together, may decompress to: the limits
/// `opc` applies to spreadsheets and presentations.
pub(crate) const MAX_PART_BYTES: u64 = 256 << 20;
pub(crate) const MAX_PACKAGE_BYTES: u64 = 1 << 30;

/// Tags in one part, ten times the largest fixture's (300,000 one-word
/// paragraphs, 1.8 million tags in a 38 KB file, took 2.2 GB).
const MAX_TAGS: usize = 1_500_000;

/// Elements inside one another. The parser and the layout recurse, on a stack
/// of [`STACK_BYTES`].
const MAX_DEPTH: usize = 1_000;
#[cfg(not(target_arch = "wasm32"))]
const STACK_BYTES: usize = 256 << 20;

/// Pixels a picture may decode to: the 512 MiB ceiling of the `image` crate
/// in 8-bit RGBA.
pub(crate) const MAX_PIXEL_BYTES: usize = 512 << 20;

/// Pixels in the raster of a shadow, a glow or another effect.
const MAX_EFFECT_PIXELS: f32 = 16.0e6;

/// Whether `xml` has more tags, or deeper, than a document needs.
pub(crate) fn too_complex(xml: &str) -> bool {
    let bytes = xml.as_bytes();
    let (mut at, mut depth, mut tags) = (0, 0usize, 0usize);
    let past = |from: usize, end: &str| xml[from..].find(end).map(|i| from + i + end.len());
    while let Some(open) = bytes[at..].iter().position(|&b| b == b'<') {
        let start = at + open;
        let rest = &bytes[start..];
        let skipped = if rest.starts_with(b"<!--") {
            past(start, "-->")
        } else if rest.starts_with(b"<![CDATA[") {
            past(start, "]]>")
        } else if rest.starts_with(b"<?") {
            past(start, "?>")
        } else {
            let mut quote = None;
            let Some(len) = rest.iter().position(|&b| {
                match quote {
                    Some(q) if q == b => quote = None,
                    None if b == b'"' || b == b'\'' => quote = Some(b),
                    _ => {}
                }
                b == b'>' && quote.is_none()
            }) else {
                break;
            };
            tags += 1;
            if rest.starts_with(b"</") {
                depth = depth.saturating_sub(1);
            } else if rest[len - 1] != b'/' {
                depth += 1;
            }
            if depth > MAX_DEPTH || tags > MAX_TAGS {
                return true;
            }
            Some(start + len + 1)
        };
        // Cut short: the parser rejects it.
        let Some(next) = skipped else { break };
        at = next;
    }
    false
}

/// `scale` pixels a point, or as many as keep an effect over `w` × `h`
/// points within [`MAX_EFFECT_PIXELS`].
pub(crate) fn raster_scale(w: f32, h: f32, scale: f32) -> f32 {
    let most = (MAX_EFFECT_PIXELS / (w.max(1.0) * h.max(1.0))).sqrt();
    if most.is_finite() {
        scale.min(most)
    } else {
        scale
    }
}

#[cfg(not(target_arch = "wasm32"))]
thread_local! {
    static DEADLINE: Cell<Option<Instant>> = const { Cell::new(None) };
}

/// What [`check_time`] unwinds with.
struct Expired;

/// Leave the conversion when its time is over. Called where the layout and
/// the parser go around: each block, page and paragraph.
pub(crate) fn check_time() {
    #[cfg(not(target_arch = "wasm32"))]
    if DEADLINE.get().is_some_and(|end| Instant::now() >= end) {
        // Not a panic: no hook runs, and `run` catches it.
        std::panic::resume_unwind(Box::new(Expired));
    }
}

/// Run a conversion on a stack that holds [`MAX_DEPTH`] elements, for at most
/// `timeout`; None when it ran out. Its panics go on to the caller.
#[cfg(not(target_arch = "wasm32"))]
pub(crate) fn run<T: Send>(timeout: Option<Duration>, f: impl FnOnce() -> T + Send) -> Option<T> {
    let end = timeout.and_then(|t| Instant::now().checked_add(t));
    let result = std::thread::scope(|scope| {
        std::thread::Builder::new()
            .name("docxide".into())
            .stack_size(STACK_BYTES)
            .spawn_scoped(scope, || {
                DEADLINE.set(end);
                check_time();
                f()
            })
            .map(|thread| thread.join())
    });
    match result {
        Ok(Ok(value)) => Some(value),
        Ok(Err(payload)) if payload.is::<Expired>() => None,
        Ok(Err(payload)) => std::panic::resume_unwind(payload),
        Err(e) => panic!("no thread for the conversion: {e}"),
    }
}

/// Wasm has neither threads nor, on the bare target, a clock.
#[cfg(target_arch = "wasm32")]
pub(crate) fn run<T: Send>(_: Option<Duration>, f: impl FnOnce() -> T + Send) -> Option<T> {
    Some(f())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn depth_counts_open_elements_only() {
        let nested = |n: usize| format!("{}{}", "<a>".repeat(n), "</a>".repeat(n));
        assert!(!too_complex(&nested(MAX_DEPTH)));
        assert!(too_complex(&nested(MAX_DEPTH + 1)));
        let flat = "<?xml?><a><!-- <b> --><b x='>'/><![CDATA[<b>]]></a>".repeat(MAX_DEPTH * 2);
        assert!(!too_complex(&flat));
        assert!(!too_complex("<a><b"));
    }

    #[test]
    fn time_over_is_not_a_panic() {
        assert_eq!(run(Some(Duration::ZERO), || 1), None);
        assert_eq!(run(None, || 1), Some(1));
    }

    #[test]
    fn effects_keep_their_scale_until_they_are_huge() {
        assert_eq!(raster_scale(600.0, 800.0, 0.5), 0.5);
        let s = raster_scale(1.0e6, 1.0e6, 0.5);
        assert!(s * 1.0e6 * s * 1.0e6 <= MAX_EFFECT_PIXELS * 1.01);
    }

    /// A DOCX of one body.
    fn docx(body: &str) -> Vec<u8> {
        use std::io::Write;
        let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
        zip.start_file(
            "word/document.xml",
            zip::write::SimpleFileOptions::default(),
        )
        .unwrap();
        write!(
            zip,
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#
        )
        .unwrap();
        zip.finish().unwrap().into_inner()
    }

    fn convert(body: &str) -> Result<crate::Conversion, crate::Error> {
        let options = crate::ConvertOptions::new().font_cache(false);
        crate::convert(&docx(body), &options)
    }

    #[test]
    fn absurd_numbers_still_convert() {
        for v in [
            "-1e308",
            "1e308",
            "inf",
            "NaN",
            "999999999",
            "-2147483648",
            "9223372036854775807",
        ] {
            let body = format!(
                r#"<w:p><w:pPr><w:framePr w:w="{v}" w:h="{v}" w:y="{v}"/><w:pBdr><w:top w:val="single" w:sz="{v}" w:space="{v}"/></w:pBdr><w:spacing w:before="{v}" w:line="{v}"/><w:ind w:left="{v}"/></w:pPr><w:r><w:rPr><w:sz w:val="{v}"/></w:rPr><w:t>text</w:t></w:r></w:p><w:tbl><w:tr><w:trPr><w:gridBefore w:val="{v}"/><w:trHeight w:val="{v}"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="{v}"/><w:gridSpan w:val="65535"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl><w:sectPr><w:pgSz w:w="{v}" w:h="{v}"/><w:cols w:num="4294967295" w:space="{v}"/></w:sectPr>"#
            );
            assert!(convert(&body).is_ok(), "{v}");
        }
    }

    #[test]
    fn deep_tables_convert_or_are_refused() {
        let nested = |n: usize| {
            format!(
                "{}<w:p/>{}",
                "<w:tbl><w:tr><w:tc>".repeat(n),
                "</w:tc></w:tr></w:tbl>".repeat(n)
            )
        };
        assert!(convert(&nested(300)).is_ok());
        assert!(matches!(
            convert(&nested(20_000)),
            Err(crate::Error::InvalidDocx(_))
        ));
    }

    #[test]
    fn a_negative_line_is_a_height() {
        let converts = |rule: &str| {
            let body = format!(
                r#"<w:p><w:pPr><w:spacing w:line="-20000"{rule}/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>"#
            )
            .repeat(3);
            let pdf = convert(&body).unwrap().pdf;
            assert!(!pdf.is_empty());
        };
        converts("");
        converts(r#" w:lineRule="exact""#);
        converts(r#" w:lineRule="atLeast""#);
    }
}
