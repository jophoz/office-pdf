//! The number formatter against what Excel displays
//! (tests/fixtures/xlsx/probe-number-formats/expected.tsv, `Range.Text` of
//! every value cell).

use std::path::Path;

use xlsx::numfmt::{PT_BR, Part, format_cell};
use xlsx::{CellRef, Workbook};

/// Our text with each `*` fill widened to make up the difference, as Excel
/// widens it to the column.
fn expand_fills(parts: &[Part], width: usize) -> String {
    let fixed: usize = parts
        .iter()
        .map(|p| match p {
            Part::Text(t) => t.chars().count(),
            Part::Space(_) => 1,
            Part::Fill(_) => 0,
        })
        .sum();
    let mut out = String::new();
    let mut filled = false;
    for p in parts {
        match p {
            Part::Text(t) => out.push_str(t),
            Part::Space(_) => out.push(' '),
            Part::Fill(c) if !filled => {
                filled = true;
                out.extend(std::iter::repeat_n(*c, width.saturating_sub(fixed)));
            }
            Part::Fill(_) => {}
        }
    }
    out
}

#[test]
fn matches_excel_display() {
    let dir = Path::new(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/fixtures/xlsx/probe-number-formats");
    let wb = Workbook::from_bytes(
        std::fs::read(dir.join("input.xlsx")).unwrap(),
        Default::default(),
    )
    .unwrap();
    let sheet = &wb.sheets[0].data;
    let expected = std::fs::read_to_string(dir.join("expected.tsv")).unwrap();
    let mut failures = Vec::new();
    let mut checked = 0;
    for line in expected.lines() {
        let mut f = line.splitn(3, '\t');
        let (Some(r), Some(c), Some(want)) = (f.next(), f.next(), f.next()) else {
            continue;
        };
        let at = CellRef::new(r.parse::<u32>().unwrap() - 1, c.parse::<u32>().unwrap() - 1);
        let cell = sheet.cell(at).unwrap();
        let got = format_cell(cell, &wb.styles, wb.date1904, &PT_BR);
        let got = if got.hashes {
            "#".repeat(want.chars().count())
        } else {
            expand_fills(&got.parts, want.chars().count())
        };
        checked += 1;
        if got != want {
            let code = match &sheet.cell(CellRef::new(at.row, 0)).unwrap().value {
                xlsx::CellValue::Text(t) => t.text(),
                _ => String::new(),
            };
            failures.push(format!(
                "row {r} col {c} {code:?} {:?}: got {got:?}, Excel {want:?}",
                cell.value
            ));
        }
    }
    assert!(checked > 500, "{checked}");
    assert!(
        failures.is_empty(),
        "{} of {checked} differ:\n{}",
        failures.len(),
        failures.join("\n")
    );
}
