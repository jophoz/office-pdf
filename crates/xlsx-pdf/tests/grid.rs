//! The printed grid against Excel's PDFs. The printed sizes are 600 dpi
//! pixels read from the borders in each reference (docs/MEASUREMENTS.md,
//! "Grade impressa", has the command); the screen sizes come from the
//! cases' expected.tsv.

use std::path::{Path, PathBuf};

use office_fonts::{FontIndex, FontSetup};
use xlsx::Workbook;
use xlsx::sheet::SheetFormat;
use xlsx_pdf::grid::{FontMetrics, Grid, PRINT_DPI};

const SCREEN_DPI: f32 = 120.0;

fn fixtures() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures/xlsx")
}

fn index() -> &'static FontIndex {
    FontIndex::for_setup(&FontSetup::from_env())
}

fn px(pt: f32) -> f32 {
    pt * PRINT_DPI / 72.0
}

/// Font, size; printed column (10 characters), default row and 30 pt row.
const PRINT_SCALE: &[(&str, f32, f32, f32, f32)] = &[
    ("Aptos Narrow", 11.0, 507.0, 127.0, 264.0),
    ("Aptos Narrow", 8.0, 364.0, 95.0, 264.0),
    ("Aptos Narrow", 14.0, 624.0, 159.0, 265.0),
    ("Aptos Narrow", 20.0, 905.0, 225.0, 261.0),
    ("Calibri", 11.0, 507.0, 121.0, 252.0),
    ("Arial", 10.0, 496.0, 103.0, 234.0),
    ("Arial", 8.0, 396.0, 85.0, 250.0),
    ("Arial", 12.0, 596.0, 123.0, 246.0),
    ("Arial", 20.0, 987.0, 200.0, 244.0),
    ("Times New Roman", 12.0, 535.0, 126.0, 242.0),
    ("Courier New", 10.0, 535.0, 96.0, 208.0),
    ("Verdana", 10.0, 564.0, 108.0, 257.0),
    ("Aptos", 11.0, 524.0, 127.0, 264.0),
    ("Segoe UI", 9.0, 425.0, 114.0, 259.0),
    ("Consolas", 11.0, 546.0, 116.0, 241.0),
];

/// Fonts whose printed row the model misses by more than a pixel, and by
/// how much (printer pixels, model − Excel). With the VDMX heights, Arial,
/// Times New Roman, Courier New and Verdana are exact; Aptos Narrow (no
/// VDMX) is a pixel short at 8–14 pt and two at 20 pt.
const ROW_MISSES: &[(&str, f32, f32)] = &[("Segoe UI", 9.0, -6.0), ("Aptos Narrow", 20.0, -2.0)];

/// The screen default row (pt) and column (pt) Excel reported per font.
fn screen_sizes() -> Vec<(String, f32, f32, f32)> {
    std::fs::read_to_string(fixtures().join("probe-print-scale/expected.tsv"))
        .unwrap()
        .lines()
        .map(|l| {
            let f: Vec<&str> = l.split('\t').collect();
            (
                f[0].to_string(),
                f[1].parse().unwrap(),
                f[2].parse().unwrap(),
                f[3].parse().unwrap(),
            )
        })
        .collect()
}

#[test]
fn normal_fonts_scale_the_printed_grid() {
    let screen = screen_sizes();
    for &(name, size, col_px, row_px, row30_px) in PRINT_SCALE {
        let font = FontMetrics::find(name, size, index());
        let (_, _, default_row, screen_col) = screen
            .iter()
            .find(|(n, s, ..)| n == name && *s == size)
            .unwrap()
            .clone();
        let format = SheetFormat {
            default_row_height: Some(default_row),
            ..SheetFormat::default()
        };
        let grid = Grid::new(font.clone(), &format, SCREEN_DPI);

        // Excel stores 10 characters as 10 + padding / MDW, in 256ths.
        let mdw = font.max_digit_width(SCREEN_DPI);
        let pad = 2 * mdw.div_ceil(4) + 1;
        let width = 10.0 + (pad * 256 / mdw) as f32 / 256.0;
        let mut sheet = xlsx::SheetData::default();
        sheet.cols.push(xlsx::sheet::ColRange {
            first: 1,
            last: 1,
            width: Some(width),
            custom_width: true,
            hidden: false,
            style: None,
            best_fit: false,
            outline_level: 0,
        });
        assert_eq!(
            (10 * mdw + pad) as f32,
            (screen_col / 0.6).round(),
            "{name} {size}: screen column"
        );
        assert_eq!(
            px(grid.col_width(&sheet, 1)).round(),
            col_px,
            "{name} {size}: column"
        );

        sheet.rows.insert(
            2,
            xlsx::sheet::RowProps {
                height: Some(30.0),
                custom_height: true,
                ..Default::default()
            },
        );
        let miss = ROW_MISSES
            .iter()
            .find(|(n, s, _)| *n == name && *s == size)
            .map_or(0.0, |m| m.2);
        let row = px(grid.row_height(&sheet, 1, None)).round();
        let row30 = px(grid.row_height(&sheet, 2, None));
        if miss == 0.0 {
            assert!(
                (row - row_px).abs() <= 1.0,
                "{name} {size}: default row {row}, Excel {row_px}"
            );
        } else {
            assert_eq!(row - row_px, miss, "{name} {size}: default row");
        }
        // Every row scales by the default row's factor: with the model's
        // default row, the 30 pt row lands within a pixel of Excel's scaled
        // the same way.
        let want30 = row30_px * row / row_px;
        assert!(
            (row30 - want30).abs() <= 1.0,
            "{name} {size}: 30 pt row {row30}, Excel {row30_px} (scaled {want30})"
        );
    }
}

/// Printed columns B–K (I hidden) and rows 2–12 (8 hidden) of probe-grid.
const GRID_COLS: [f32; 10] = [
    84.0,
    131.0,
    272.0,
    418.0,
    507.0,
    742.0,
    977.0,
    0.0,
    42.0,
    f32::NAN,
];
const GRID_ROWS: [f32; 11] = [
    127.0, 264.0, 43.0, 227.0, 127.0, 381.0, 0.0, 418.0, 127.0, 882.0, 127.0,
];
const ARIAL_COLS: [f32; 10] = [
    82.0,
    128.0,
    266.0,
    409.0,
    496.0,
    726.0,
    956.0,
    0.0,
    41.0,
    f32::NAN,
];
const ARIAL_ROWS: [f32; 11] = [
    103.0, 234.0, 38.0, 192.0, 103.0, 309.0, 0.0, 346.0, 103.0, 780.0, 103.0,
];

/// Rows within a pixel plus 1%: the default row is modeled within a pixel,
/// and every row scales by it.
fn check_case(case: &str, cols: &[f32], rows: &[f32], row_slack: f32) {
    let wb = Workbook::from_bytes(
        std::fs::read(fixtures().join(case).join("input.xlsx")).unwrap(),
        Default::default(),
    )
    .unwrap();
    let normal = wb.styles.normal_font().unwrap();
    let font = FontMetrics::find(
        normal.name.as_deref().unwrap(),
        normal.size.unwrap(),
        index(),
    );
    let sheet = &wb.sheets[0].data;
    let grid = Grid::new(font, &sheet.format, SCREEN_DPI);
    for (i, &want) in cols.iter().enumerate() {
        if want.is_nan() {
            continue; // K prints on the next page
        }
        let got = px(grid.col_width(sheet, i as u32 + 1)).round();
        assert_eq!(got, want, "{case}: column {}", i + 2);
    }
    for (i, &want) in rows.iter().enumerate() {
        let got = px(grid.row_height(sheet, i as u32 + 1, None));
        assert!(
            (got - want).abs() <= row_slack + want * 0.01,
            "{case}: row {}: {got}, Excel {want}",
            i + 2
        );
    }
}

#[test]
fn probe_grid_columns_and_rows() {
    check_case("probe-grid", &GRID_COLS, &GRID_ROWS, 1.0);
    check_case("probe-grid-arial", &ARIAL_COLS, &ARIAL_ROWS, 1.0);
}

#[test]
fn autofit_matches_excels_stored_heights() {
    // probe-grid rows 5 and 9 autofit to 20 and 36 pt "Ag" (stored 25.8
    // and 47.4 pt), row 7 to three wrapped lines (43.2 pt).
    let normal = FontMetrics::find("Aptos Narrow", 11.0, index());
    let format = SheetFormat {
        default_row_height: Some(14.4),
        ..SheetFormat::default()
    };
    let grid = Grid::new(normal.clone(), &format, SCREEN_DPI);
    let at = |size: f32, lines| grid.content_height(&normal.with_size(size), lines);
    assert!((at(20.0, 1) - 25.8).abs() < 0.01, "{}", at(20.0, 1));
    assert!((at(36.0, 1) - 47.4).abs() <= 0.61, "{}", at(36.0, 1));
    assert!((at(11.0, 3) - 43.2).abs() < 0.01, "{}", at(11.0, 3));
    assert!(at(8.0, 1) < 14.4, "an 8 pt row needs less than the default");
}
