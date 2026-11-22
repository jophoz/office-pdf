//! Every XLSX fixture converts, and prints on as many pages as Excel's
//! reference.

use std::path::Path;

use xlsx_pdf::{Options, convert};

fn pages(pdf: &[u8]) -> usize {
    lopdf::Document::load_mem(pdf).unwrap().get_pages().len()
}

#[test]
fn fixtures_convert_to_the_reference_page_count() {
    let dir = Path::new(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures/xlsx");
    let mut checked = 0;
    let mut wrong = Vec::new();
    for entry in std::fs::read_dir(dir).unwrap() {
        let case = entry.unwrap().path();
        let input = case.join("input.xlsx");
        if !input.exists() {
            continue;
        }
        let pdf = convert(std::fs::read(&input).unwrap(), &Options::default()).unwrap();
        let reference = pages(&std::fs::read(case.join("reference.pdf")).unwrap());
        let generated = pages(&pdf);
        if generated != reference {
            wrong.push(format!(
                "{}: {generated} pages, Excel {reference}",
                case.file_name().unwrap().to_string_lossy()
            ));
        }
        checked += 1;
    }
    assert!(checked >= 10, "{checked}");
    assert!(wrong.is_empty(), "{}", wrong.join("\n"));
}

#[test]
fn damaged_input_is_an_error_not_a_panic() {
    assert!(convert(b"not a zip".to_vec(), &Options::default()).is_err());
}
