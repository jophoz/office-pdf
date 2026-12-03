//! Damaged documents through the single entry: a PDF or an error, never an
//! unwinding panic. The damage comes from the docxide fixtures with a fixed
//! seed, so a failure reproduces. `OFFICE_PDF_FUZZ_ROUNDS` sets the rounds
//! per document and `OFFICE_PDF_FUZZ_CASES` how many documents (spread over
//! the sorted list) are damaged; `OFFICE_PDF_FUZZ_TRACE=<file>` keeps the
//! document being converted there and names it on stderr (to catch a hang). Panics inside the docxide (`Error::Panic`)
//! are listed on stderr, not failed on: they are upstream bugs, fixed in
//! the docxide and brought in with `git subtree pull`.

use std::io::{Cursor, Read, Write};
use std::path::PathBuf;

use office_pdf::{Error, convert};

const HOSTILE: &[&str] = &[
    "",
    "0",
    "-1",
    "1",
    "65536",
    "4294967295",
    "99999999999999999999",
    "1e308",
    "-1e308",
    "NaN",
    "inf",
    "auto",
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

fn env_number(name: &str, default: usize) -> usize {
    std::env::var(name)
        .ok()
        .and_then(|v| v.parse().ok())
        .unwrap_or(default)
}

fn documents() -> Vec<PathBuf> {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../docx-pdf/tests/fixtures/cases");
    let Ok(dir) = std::fs::read_dir(root) else {
        return Vec::new();
    };
    let mut all: Vec<PathBuf> = dir
        .flatten()
        .map(|e| e.path().join("input.docx"))
        .filter(|p| p.is_file())
        .collect();
    all.sort();
    let want = env_number("OFFICE_PDF_FUZZ_CASES", 12).clamp(1, all.len().max(1));
    let step = (all.len() / want).max(1);
    all.into_iter().step_by(step).take(want).collect()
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

/// Change one thing in an XML part: truncate it, flip a byte, or replace
/// an attribute value or a text node with a hostile value.
fn mutate(data: &mut Vec<u8>, rng: &mut Rng) {
    if data.is_empty() {
        return;
    }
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

#[test]
fn damaged_documents_never_unwind() {
    let rounds = env_number("OFFICE_PDF_FUZZ_ROUNDS", 4) as u64;
    let documents = documents();
    if documents.is_empty() {
        eprintln!("damaged_documents_never_unwind: no docxide fixtures; skipped");
        return;
    }
    let mut panics = Vec::new();
    for path in documents {
        let original = parts(&std::fs::read(&path).unwrap());
        let xml: Vec<usize> = (0..original.len())
            .filter(|&i| original[i].0.ends_with(".xml") || original[i].0.ends_with(".rels"))
            .collect();
        if xml.is_empty() {
            continue;
        }
        for round in 0..rounds {
            let mut rng = Rng(0x9E37_79B9_7F4A_7C15 ^ (round + 1));
            let mut damaged = original.clone();
            let mut names = Vec::new();
            for _ in 0..=rng.below(4) {
                let i = xml[rng.below(xml.len())];
                mutate(&mut damaged[i].1, &mut rng);
                names.push(damaged[i].0.clone());
            }
            let bytes = pack(&damaged);
            let case = path.parent().unwrap().file_name().unwrap();
            // The docxide has no deadline: with a trace file, the document
            // being converted is kept there, so a hang can be reproduced.
            if let Some(trace) = std::env::var_os("OFFICE_PDF_FUZZ_TRACE") {
                std::fs::write(&trace, &bytes).unwrap();
                eprintln!("{case:?} round {round} {names:?}");
            }
            // Reaching the match at all is the test: an unwinding panic
            // would fail it.
            if let Err(Error::Panic(m)) = convert(bytes) {
                panics.push(format!("{case:?} round {round} {names:?}: {m}"));
            }
        }
    }
    if !panics.is_empty() {
        eprintln!(
            "docxide panics caught ({}):\n{}",
            panics.len(),
            panics.join("\n")
        );
    }
}

#[test]
fn a_damaged_docx_is_an_error_not_a_crash() {
    let Some(path) = documents().into_iter().next() else {
        return;
    };
    let mut parts = parts(&std::fs::read(path).unwrap());
    for (name, data) in &mut parts {
        if name == "word/document.xml" {
            data.truncate(data.len() / 2);
        }
    }
    // Either a PDF from what was read or an error: no unwinding.
    let _ = convert(pack(&parts));
}
