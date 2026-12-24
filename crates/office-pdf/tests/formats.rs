//! Every XLSX and PPTX fixture through the single entry: detected by its
//! package and converted to a PDF. (The pages themselves are compared with
//! the Office's by `visual-test`; the DOCX cases are the docxide's.)

use std::path::PathBuf;

use office_pdf::{Format, convert, detect};

fn inputs(kind: &str) -> Vec<PathBuf> {
    let root = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/fixtures")
        .join(kind);
    let mut out: Vec<PathBuf> = std::fs::read_dir(root)
        .unwrap()
        .flatten()
        .map(|e| e.path().join(format!("input.{kind}")))
        .filter(|p| p.is_file())
        .collect();
    out.sort();
    out
}

#[test]
fn spreadsheets_and_presentations_convert() {
    for (kind, format) in [("xlsx", Format::Xlsx), ("pptx", Format::Pptx)] {
        let inputs = inputs(kind);
        assert!(!inputs.is_empty(), "no {kind} fixtures");
        for path in inputs {
            let bytes = std::fs::read(&path).unwrap();
            assert_eq!(detect(&bytes).unwrap(), format, "{}", path.display());
            let pdf = convert(bytes).unwrap_or_else(|e| panic!("{}: {e}", path.display()));
            assert!(pdf.starts_with(b"%PDF-"), "{}", path.display());
        }
    }
}
