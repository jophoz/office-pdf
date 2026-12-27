//! Damaged and hostile workbooks must give a PDF or an error, never a
//! panic. The damage is made from the fixtures with a fixed seed, so a
//! failure reproduces: a poor man's fuzzer that runs in `cargo test` on
//! stable Rust. `OFFICE_PDF_FUZZ_ROUNDS` raises the rounds per fixture.

use std::io::{Cursor, Read, Write};
use std::path::PathBuf;
use std::time::Duration;

use xlsx_pdf::{Error, Options, convert};

/// Values that break arithmetic and indexing, put in place of attributes.
const HOSTILE: &[&str] = &[
    "",
    "0",
    "-1",
    "1",
    "65536",
    "1048576",
    "4294967295",
    "99999999999999999999",
    "1e308",
    "-1e308",
    "NaN",
    "inf",
    "A0",
    "XFD1048576",
    "A1:XFD1048576",
    "ZZZZZZ9999999999",
    "é€𝄞",
    "&amp;P&amp;&quot;",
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
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures/xlsx");
    let mut out: Vec<PathBuf> = std::fs::read_dir(root)
        .unwrap()
        .flatten()
        .map(|e| e.path().join("input.xlsx"))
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

fn options() -> Options<'static> {
    Options {
        max_pages: 50,
        timeout: Some(Duration::from_secs(10)),
        ..Options::default()
    }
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
        let xml: Vec<usize> = (0..original.len())
            .filter(|&i| original[i].0.ends_with(".xml") || original[i].0.ends_with(".rels"))
            .collect();
        for round in 0..rounds {
            let mut rng = Rng(0x9E37_79B9_7F4A_7C15 ^ (round + 1));
            let mut damaged = original.clone();
            let mut names = Vec::new();
            for _ in 0..=rng.below(4) {
                // Sheets and styles are where most of the code reads.
                let i = xml[rng.below(xml.len())];
                mutate(&mut damaged[i].1, &mut rng);
                names.push(damaged[i].0.clone());
            }
            if let Err(Error::Panic(m)) = convert(pack(&damaged), &options) {
                let case = path.parent().unwrap().file_name().unwrap();
                failures.push(format!("{case:?} round {round} {names:?}: {m}"));
            }
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn a_huge_print_area_is_refused() {
    let path = fixtures()
        .into_iter()
        .find(|p| p.to_string_lossy().contains("probe-pagination"))
        .unwrap();
    let mut parts = parts(&std::fs::read(path).unwrap());
    for (name, data) in &mut parts {
        if name == "xl/workbook.xml" {
            let xml = String::from_utf8(data.clone()).unwrap();
            *data = xml.replace("$B$2:$D$5", "$A$1:$XFD$1048576").into_bytes();
        }
    }
    let r = convert(pack(&parts), &options());
    assert!(matches!(r, Err(Error::TooManyPages(50))), "{:?}", r.err());
}

#[test]
fn a_table_over_the_whole_sheet_stays_small() {
    let path = fixtures()
        .into_iter()
        .find(|p| p.to_string_lossy().contains("probe-tables"))
        .unwrap();
    let mut parts = parts(&std::fs::read(path).unwrap());
    for (name, data) in &mut parts {
        if name == "xl/tables/table1.xml" {
            let xml = String::from_utf8(data.clone()).unwrap();
            *data = xml
                .replacen(
                    "ref=\"B2:E7\"",
                    "ref=\"A1:XFD1048576\" headerRowCount=\"4294967295\"",
                    1,
                )
                .into_bytes();
        }
    }
    let started = std::time::Instant::now();
    let r = convert(pack(&parts), &options());
    assert!(r.is_ok(), "{:?}", r.err());
    assert!(started.elapsed() < Duration::from_secs(10));
}

#[test]
fn not_a_package_is_a_read_error() {
    let r = convert(b"not a zip".to_vec(), &options());
    assert!(matches!(r, Err(Error::Read(_))));
}
