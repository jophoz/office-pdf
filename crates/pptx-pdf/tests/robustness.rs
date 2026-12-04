//! Damaged and hostile presentations must give a PDF or an error, never a
//! panic. The damage is made from the fixtures with a fixed seed, so a
//! failure reproduces (the same poor man's fuzzer as xlsx-pdf's).
//! `OFFICE_PDF_FUZZ_ROUNDS` raises the rounds per fixture.

use std::io::{Cursor, Read, Write};
use std::path::PathBuf;
use std::time::Duration;

use pptx_pdf::{Error, Options, convert};

/// Values that break arithmetic and indexing, put in place of attributes:
/// coordinates and sizes past their range, angles, odd colours and names.
const HOSTILE: &[&str] = &[
    "",
    "0",
    "-1",
    "1",
    "21600000",
    "-21600000",
    "2147483647",
    "-2147483648",
    "27273042316900",
    "-27273042316900",
    "99999999999999999999",
    "1e308",
    "NaN",
    "inf",
    "rect",
    "phClr",
    "FFFFFFFF",
    "é€𝄞",
];

struct Rng(u64);

impl Rng {
    fn below(&mut self, n: usize) -> usize {
        // xorshift64
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        (self.0 % n.max(1) as u64) as usize
    }
}

fn fixtures() -> Vec<PathBuf> {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures/pptx");
    let mut out: Vec<PathBuf> = std::fs::read_dir(root)
        .unwrap()
        .flatten()
        .map(|e| e.path().join("input.pptx"))
        .filter(|p| p.is_file())
        .collect();
    out.sort();
    out
}

fn parts(bytes: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..zip.len())
        .map(|i| {
            let mut f = zip.by_index(i).unwrap();
            let mut data = Vec::new();
            f.read_to_end(&mut data).unwrap();
            (f.name().unwrap().into_owned(), data)
        })
        .collect()
}

fn pack(parts: &[(String, Vec<u8>)]) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in parts {
        zip.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(data).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

/// Change one thing in an XML part.
fn mutate(data: &mut Vec<u8>, rng: &mut Rng) {
    if data.is_empty() {
        return;
    }
    // Spans between double quotes (attribute values) and between tags.
    let spans = |open: u8, close: u8| {
        let mut out = Vec::new();
        let mut start = None;
        for (i, &b) in data.iter().enumerate() {
            match start {
                Some(s) if b == close => {
                    out.push((s, i));
                    start = None;
                }
                None if b == open => start = Some(i + 1),
                _ => {}
            }
        }
        out
    };
    let target = match rng.below(8) {
        0 => {
            data.truncate(rng.below(data.len()));
            return;
        }
        1 => {
            let at = rng.below(data.len());
            data[at] = rng.below(256) as u8;
            return;
        }
        2 => spans(b'>', b'<'),
        _ => spans(b'"', b'"'),
    };
    if target.is_empty() {
        return;
    }
    let (a, b) = target[rng.below(target.len())];
    let value = HOSTILE[rng.below(HOSTILE.len())];
    data.splice(a..b, value.bytes());
}

fn options() -> Options {
    Options {
        max_pages: 50,
        timeout: Some(Duration::from_secs(10)),
    }
}

/// Every slide shape's inherited text and properties, which the renderer
/// does not draw yet (P4): resolving them must not panic either.
fn resolve_all_text(bytes: Vec<u8>) -> Result<(), String> {
    std::panic::catch_unwind(move || {
        let Ok(p) = pptx::Presentation::from_bytes(bytes, opc::Limits::default()) else {
            return;
        };
        for slide in &p.slides {
            for shape in pptx::shapes::flatten(&slide.shapes) {
                let _ = p.resolve_text(slide, shape);
                let _ = p.resolved_shape(slide, shape);
            }
        }
    })
    .map_err(|e| {
        e.downcast_ref::<String>()
            .cloned()
            .or_else(|| e.downcast_ref::<&str>().map(|s| s.to_string()))
            .unwrap_or_default()
    })
}

#[test]
fn damaged_fixtures_never_panic() {
    let rounds: u64 = std::env::var("OFFICE_PDF_FUZZ_ROUNDS")
        .ok()
        .and_then(|v| v.parse().ok())
        .unwrap_or(40);
    let options = options();
    let mut failures = Vec::new();
    for path in fixtures() {
        let original = parts(&std::fs::read(&path).unwrap());
        // Slides, layouts and masters are where the shape code reads.
        let xml: Vec<usize> = (0..original.len())
            .filter(|&i| {
                let name = &original[i].0;
                name.ends_with(".xml") || name.ends_with(".rels")
            })
            .collect();
        let shapes: Vec<usize> = xml
            .iter()
            .copied()
            .filter(|&i| {
                let name = &original[i].0;
                name.contains("/slides/")
                    || name.contains("slideLayout")
                    || name.contains("slideMaster")
            })
            .collect();
        for round in 0..rounds {
            let mut rng = Rng(0x9E37_79B9_7F4A_7C15 ^ (round + 1));
            let mut damaged = original.clone();
            let mut names = Vec::new();
            for _ in 0..=rng.below(4) {
                let pool = if rng.below(4) == 0 { &xml } else { &shapes };
                let i = pool[rng.below(pool.len())];
                mutate(&mut damaged[i].1, &mut rng);
                names.push(damaged[i].0.clone());
            }
            let bytes = pack(&damaged);
            let case = path.parent().unwrap().file_name().unwrap();
            if let Err(m) = resolve_all_text(bytes.clone()) {
                failures.push(format!("{case:?} round {round} {names:?}: text: {m}"));
            }
            if let Err(Error::Panic(m)) = convert(bytes, &options) {
                failures.push(format!("{case:?} round {round} {names:?}: {m}"));
            }
        }
    }
    assert!(
        failures.is_empty(),
        "{}",
        failures.join(
            "
"
        )
    );
}

#[test]
fn too_many_slides_are_refused() {
    let path = fixtures()
        .into_iter()
        .find(|p| p.to_string_lossy().contains("probe-shapes"))
        .unwrap();
    let options = Options {
        max_pages: 2,
        ..options()
    };
    let r = convert(std::fs::read(path).unwrap(), &options);
    assert!(matches!(r, Err(Error::TooManySlides(2))), "{:?}", r.err());
}

#[test]
fn not_a_package_is_a_read_error() {
    let r = convert(b"not a zip".to_vec(), &options());
    assert!(matches!(r, Err(Error::Read(_))));
}
