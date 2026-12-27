//! The reader against workbooks Excel wrote (tests/fixtures/xlsx), and
//! against damaged packages.

use std::io::Write;
use std::path::{Path, PathBuf};

use xlsx::sheet::{Orientation, PageOrder};
use xlsx::styles::{BorderStyle, Fill, HAlign, Pattern};
use xlsx::{CellRange, CellRef, CellValue, ColorKind, SheetKind, SheetState, Workbook};

fn fixtures() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("../../tests/fixtures/xlsx")
}

fn open(case: &str) -> Workbook {
    let bytes = std::fs::read(fixtures().join(case).join("input.xlsx")).unwrap();
    Workbook::from_bytes(bytes, Default::default()).unwrap()
}

fn at(s: &str) -> CellRef {
    CellRef::parse(s).unwrap()
}

#[test]
fn every_fixture_reads() {
    let mut read = 0;
    for entry in std::fs::read_dir(fixtures()).unwrap() {
        let dir = entry.unwrap().path();
        if !dir.join("input.xlsx").exists() {
            continue;
        }
        let case = dir.file_name().unwrap().to_string_lossy().into_owned();
        let wb = open(&case);
        assert!(!wb.sheets.is_empty(), "{case}");
        for s in &wb.sheets {
            assert_eq!(s.error, None, "{case}/{}", s.name);
        }
        assert!(!wb.styles.cell_xfs.is_empty(), "{case}");
        assert!(wb.styles.normal_font().is_some(), "{case}");
        assert!(!wb.theme.colors.is_empty(), "{case}");
        read += 1;
    }
    assert!(read >= 5, "{read} fixtures");
}

#[test]
fn parse_basics() {
    let wb = open("parse-basics");
    let names: Vec<_> = wb
        .sheets
        .iter()
        .map(|s| (s.name.as_str(), s.state))
        .collect();
    assert_eq!(
        names,
        [
            ("Dados", SheetState::Visible),
            ("Oculta", SheetState::Hidden),
            ("It's", SheetState::Visible),
        ]
    );
    assert!(wb.sheets.iter().all(|s| s.kind == SheetKind::Worksheet));
    assert!(!wb.date1904);

    let s = &wb.sheets[0].data;
    let value = |a| &s.cell(at(a)).unwrap().value;
    let text = |a| match value(a) {
        CellValue::Text(t) => t.text(),
        v => panic!("{a}: {v:?}"),
    };
    assert_eq!(text("A1"), "Produto");
    assert_eq!(text("C1"), "Preço");
    assert_eq!(value("B2"), &CellValue::Number(10.0));
    assert_eq!(value("C3"), &CellValue::Number(18.9));
    assert_eq!(value("D3"), &CellValue::Number(56.699999999999996));
    assert!(s.cell(at("D3")).unwrap().formula);
    assert_eq!(value("E2"), &CellValue::Number(45678.0));
    assert_eq!(value("E3"), &CellValue::Bool(true));
    assert_eq!(value("E4"), &CellValue::Error("#DIV/0!".into()));
    assert_eq!(value("B8"), &CellValue::Empty, "kept for its format");

    // Rich text: "Total " plain, "geral" bold red.
    let CellValue::Text(rich) = value("A6") else {
        panic!()
    };
    assert_eq!(rich.text(), "Total geral");
    let geral = rich.runs[1].font.as_ref().unwrap();
    assert!(geral.bold);
    assert_eq!(
        geral.color.unwrap().kind,
        ColorKind::Argb([0xFF, 0xFF, 0, 0])
    );

    // Styles: the header, the number formats, the merge's centring.
    let st = &wb.styles;
    let head = st.xf(s.cell(at("A1")).unwrap().style);
    assert!(st.font(head.font_id).unwrap().bold);
    let Fill::Pattern { pattern, fg, .. } = st.fill(head.fill_id) else {
        panic!("{:?}", st.fill(head.fill_id));
    };
    assert_eq!(*pattern, Pattern::Solid);
    assert_eq!(fg.unwrap().kind, ColorKind::Theme(4));
    let border = st.border(head.border_id).unwrap();
    assert!(
        [border.left, border.right, border.top, border.bottom]
            .iter()
            .all(|e| e.style == BorderStyle::Thin)
    );
    let money = st.xf(s.cell(at("C2")).unwrap().style).num_fmt_id;
    // "#,##0.00" is built-in 4: Excel writes no code for it.
    assert_eq!((money, st.num_fmt_code(money)), (4, None));
    let date = st.xf(s.cell(at("E2")).unwrap().style).num_fmt_id;
    assert_eq!(st.num_fmt_code(date), Some("dd/mm/yyyy"));
    let merged = st.xf(s.cell(at("A8")).unwrap().style);
    assert_eq!(merged.alignment.horizontal, HAlign::Center);

    // Grid.
    assert_eq!(s.merges, [CellRange::parse("A8:D9").unwrap()]);
    let b = s.col(1).unwrap();
    assert!(b.custom_width && (b.width.unwrap() - 15.78).abs() < 0.01);
    assert!(s.col(5).unwrap().hidden);
    assert!(s.col(6).is_none());
    assert_eq!(s.rows[&4].height, Some(30.0));
    assert!(s.rows[&4].custom_height);
    assert!(s.rows[&6].hidden);
    assert_eq!(s.format.default_row_height, Some(14.4));

    // Page.
    let p = &s.page_setup;
    assert_eq!(p.paper_size, Some(9));
    assert_eq!(p.orientation, Orientation::Landscape);
    assert!(p.fit_to_page);
    assert_eq!((p.fit_to_width, p.fit_to_height), (1, 0));
    assert_eq!(p.page_order, PageOrder::DownThenOver);
    assert!(s.print_options.horizontal_centered);
    assert_eq!(s.margins.left, 0.5);
    assert_eq!(s.header_footer.odd_header.as_deref(), Some("&C&A"));
    assert_eq!(
        s.header_footer.odd_footer.as_deref(),
        Some("&CPágina &P de &N")
    );
    assert_eq!(s.row_breaks.len(), 1);
    assert_eq!((s.row_breaks[0].id, s.row_breaks[0].manual), (5, true));

    // Defined names.
    assert_eq!(
        wb.print_area(0),
        Some(vec![CellRange::parse("A1:E9").unwrap()])
    );
    assert_eq!(wb.print_area(1), None);
    assert_eq!(
        wb.print_area(2),
        Some(vec![CellRange::parse("B2:C3").unwrap()])
    );
    let (rows, cols) = wb.print_titles(0);
    assert_eq!(rows, CellRange::parse("1:1"));
    assert_eq!(cols, None);
    assert_eq!(wb.defined_name("taxa", 0).unwrap().formula, "Dados!$C$2");

    let hidden = &wb.sheets[1].data;
    assert_eq!(hidden.cells.len(), 1);
}

#[test]
fn conditional_formatting() {
    use xlsx::conditional::{Condition, Operator, Threshold};
    let wb = open("probe-conditional");
    let rules = &wb.sheets[0].data.conditional;
    assert_eq!(rules[0].ranges, vec![CellRange::parse("B2:B11").unwrap()]);
    let first = &rules[0].rules[0];
    assert_eq!(
        first.condition,
        Condition::CellIs {
            operator: Operator::GreaterThan,
            formulas: vec!["5".into()],
        }
    );
    assert_eq!((first.priority, first.stop_if_true), (3, true));
    // A plain dxf fill is solid in its bgColor.
    let dxf = &wb.styles.dxfs[first.dxf.unwrap() as usize];
    let Some(Fill::Pattern { pattern, fg, .. }) = &dxf.fill else {
        panic!("{dxf:?}");
    };
    assert_eq!(*pattern, Pattern::Solid);
    assert_eq!(fg.unwrap().kind, ColorKind::Argb([0xFF, 0xFF, 0xC7, 0xCE]));
    let font = wb.styles.dxfs[22].font.clone().unwrap();
    assert_eq!((font.bold, font.italic), (Some(true), Some(false)));
    assert_eq!(
        rules[5].rules[0].condition,
        Condition::Top {
            rank: 20,
            percent: true,
            bottom: true,
        }
    );
    assert_eq!(
        rules[10].rules[0].condition,
        Condition::ContainsText("an".into())
    );
    let Condition::ColorScale(stops) = &wb.sheets[1].data.conditional[1].rules[0].condition else {
        panic!();
    };
    assert_eq!(stops[1].0, Threshold::Percentile("50".into()));
}

#[test]
fn data_bars() {
    use xlsx::conditional::{AxisPosition, Condition, DataBar, Threshold};
    let wb = open("probe-data-bars");
    let rules = &wb.sheets[0].data.conditional;
    let bar = |i: usize| -> &DataBar {
        match &rules[i].rules[0].condition {
            Condition::DataBar(b) => b,
            c => panic!("{c:?}"),
        }
    };
    // The ribbon's bar: what the x14 extension adds over min and max.
    let b = bar(0);
    assert_eq!((&b.min, &b.max), (&Threshold::AutoMin, &Threshold::AutoMax));
    assert_eq!((b.min_length, b.max_length, b.gradient), (0, 100, true));
    assert_eq!(
        b.border.unwrap().kind,
        ColorKind::Argb([0xFF, 0x63, 0x8E, 0xC6])
    );
    assert_eq!(
        b.negative_fill.unwrap().kind,
        ColorKind::Argb([0xFF, 0xFF, 0, 0])
    );
    assert_eq!(b.axis, AxisPosition::Automatic);
    // Solid, no border, no axis; numbers; the value hidden; right to left.
    assert_eq!((bar(1).gradient, bar(1).border), (false, None));
    assert_eq!(bar(1).axis, AxisPosition::None);
    assert_eq!(bar(3).min, Threshold::Number("3".into()));
    assert!(!bar(4).show_value);
    assert!(bar(5).right_to_left);
    assert_eq!(bar(7).axis, AxisPosition::Middle);
    assert_eq!(bar(7).negative_fill, None);
}

#[test]
fn header_pictures_by_section() {
    let wb = open("probe-header-pictures");
    let sheet = |name: &str| wb.sheets.iter().find(|s| s.name == name).unwrap();
    let sections = |name: &str| {
        let mut v: Vec<(String, f32, f32)> = sheet(name)
            .header_pictures
            .iter()
            .map(|p| (p.section.clone(), p.width, p.height))
            .collect();
        v.sort_by(|a, b| a.0.cmp(&b.0));
        v
    };
    assert_eq!(
        sections("Simples"),
        [
            ("CH".into(), 144.0, 72.0),
            ("LF".into(), 72.0, 36.0),
            ("RH".into(), 72.0, 36.0)
        ]
    );
    assert_eq!(sections("Primeira"), [("LHFIRST".into(), 72.0, 36.0)]);
    let emf = &sheet("Metafile").header_pictures[0];
    assert_eq!(emf.section, "CF");
    assert_eq!(emf.picture.format, drawingml::picture::ImageFormat::Emf);
}

fn zip(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, data) in parts {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(data.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

const ROOT_RELS: &str = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#;

#[test]
fn damaged_packages_do_not_panic() {
    let read = |parts: &[(&str, &str)]| Workbook::from_bytes(zip(parts), Default::default());
    assert!(Workbook::from_bytes(b"not a zip".to_vec(), Default::default()).is_err());
    assert!(
        read(&[("_rels/.rels", ROOT_RELS)]).is_err(),
        "no workbook part"
    );
    assert!(read(&[("_rels/.rels", ROOT_RELS), ("xl/workbook.xml", "<a>")]).is_err());
    assert!(
        read(&[
            ("_rels/.rels", ROOT_RELS),
            ("xl/workbook.xml", "<document/>")
        ])
        .is_err(),
        "not a workbook"
    );

    // A sheet with no relationship, one whose part is missing and one
    // whose part is not XML: the workbook still reads, each sheet says why.
    let wb = read(&[
        ("_rels/.rels", ROOT_RELS),
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="a" r:id="rId9"/><sheet name="b" r:id="rId1"/><sheet name="c" r:id="rId2"/></sheets>
<definedNames><definedName name="_xlnm.Print_Area" localSheetId="77">#REF!</definedName></definedNames></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/missing.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/bad.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#,
        ),
        ("xl/worksheets/bad.xml", "<worksheet><sheetData>"),
        ("xl/styles.xml", "<styleSheet><cellXfs><xf fontId='x'/></cellXfs></styleSheet>"),
    ])
    .unwrap();
    assert_eq!(wb.sheets.len(), 3);
    assert!(wb.sheets.iter().all(|s| s.error.is_some()));
    assert_eq!(wb.styles.xf(0).font_id, 0);
    assert_eq!(wb.defined_names[0].local_sheet, None);
    assert_eq!(wb.print_area(0), None);
}

#[test]
fn icon_sets() {
    use xlsx::conditional::{Condition, IconSet, Threshold};
    let wb = open("probe-icon-sets");
    let set = |sheet: usize, i: usize| -> IconSet {
        match &wb.sheets[sheet].data.conditional[i].rules[0].condition {
            Condition::IconSet(s) => (**s).clone(),
            c => panic!("{c:?}"),
        }
    };
    let arrows = set(0, 0);
    assert_eq!(arrows.name, "3Arrows");
    assert_eq!(
        arrows.thresholds[1],
        (Threshold::Percent("33".into()), true)
    );
    // No name: the traffic lights.
    assert_eq!(set(0, 1).name, "3TrafficLights1");
    assert!(!set(0, 4).show_value);
    assert!(set(0, 5).reverse);
    assert_eq!(
        set(0, 6).thresholds[2],
        (Threshold::Number("8".into()), false)
    );
    // The sets only Excel 2010 has come from the extension, with ranges.
    let all = &wb.sheets[1].data.conditional;
    assert_eq!(all.len(), 20);
    let boxes = all.iter().find_map(|cf| match &cf.rules[0].condition {
        Condition::IconSet(s) if s.name == "5Boxes" => Some((cf.ranges.clone(), s.clone())),
        _ => None,
    });
    let (ranges, boxes) = boxes.unwrap();
    assert_eq!(ranges, vec![CellRange::parse("U2:U6").unwrap()]);
    assert_eq!(boxes.thresholds[4], (Threshold::Percent("80".into()), true));
}

/// A workbook's cells as formulas read them, from one sheet.
struct Book<'w> {
    wb: &'w Workbook,
    sheet: usize,
}

impl Book<'_> {
    fn index(&self, sheet: Option<&str>) -> Option<usize> {
        match sheet {
            None => Some(self.sheet),
            Some(n) => self
                .wb
                .sheets
                .iter()
                .position(|s| s.name.eq_ignore_ascii_case(n)),
        }
    }
}

impl xlsx::formula::Cells for Book<'_> {
    fn value(&self, sheet: Option<&str>, at: CellRef) -> xlsx::formula::Value {
        use xlsx::formula::{ErrorKind, Value};
        let Some(i) = self.index(sheet) else {
            return Value::Error(ErrorKind::Ref);
        };
        self.wb.sheets[i]
            .data
            .cell(at)
            .map_or(Value::Blank, |c| Value::of(&c.value, self.wb.date1904))
    }

    fn extent(&self, sheet: Option<&str>) -> Option<CellRef> {
        let data = &self.wb.sheets[self.index(sheet)?].data;
        let last = data.cells.keys().next_back()?;
        let col = data.cells.keys().map(|c| c.col).max()?;
        Some(CellRef::new(last.row, col))
    }

    fn name(&self, name: &str) -> Option<String> {
        self.wb
            .defined_name(name, self.sheet)
            .map(|d| d.formula.clone())
    }
}

#[test]
fn formulas_evaluate_as_in_excel() {
    use xlsx::formula::{Env, Formula, Value};
    // probe-cf-formulas, "Conferência": each formula as text (A) and as
    // Excel worked it out (B); B1 is NOW() at the time.
    let wb = open("probe-cf-formulas");
    let sheet = wb
        .sheets
        .iter()
        .position(|s| s.name == "Conferência")
        .unwrap();
    let book = Book { wb: &wb, sheet };
    let data = &wb.sheets[sheet].data;
    let Some(CellValue::Number(now)) = data.cell(at("B1")).map(|c| c.value.clone()) else {
        panic!("B1 holds no time");
    };
    let mut checked = 0;
    let mut wrong = Vec::new();
    for row in 1.. {
        let Some(CellValue::Text(text)) = data.cell(CellRef::new(row, 0)).map(|c| &c.value) else {
            break;
        };
        let text: String = text.runs.iter().map(|r| r.text.as_str()).collect();
        let here = CellRef::new(row, 1);
        let excel = data
            .cell(here)
            .map_or(Value::Blank, |c| Value::of(&c.value, wb.date1904));
        let budget = std::cell::Cell::new(10_000_000);
        let env = Env {
            cells: &book,
            origin: here,
            at: here,
            now: Some(now),
            date1904: wb.date1904,
            locale: &xlsx::numfmt::PT_BR,
            budget: &budget,
        };
        let ours = Formula::parse(&text).map(|f| f.eval(&env));
        let same = match (&ours, &excel) {
            (Some(Value::Number(a)), Value::Number(b)) => (a - b).abs() <= 1e-9 * b.abs().max(1.0),
            (Some(a), b) => a == b,
            (None, _) => false,
        };
        if !same {
            wrong.push(format!("{text}: ours {ours:?}, Excel {excel:?}"));
        }
        checked += 1;
    }
    assert!(checked > 80, "{checked} formulas");
    assert!(wrong.is_empty(), "{}", wrong.join("\n"));
}
