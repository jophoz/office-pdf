use std::io::{Cursor, Write};
use std::path::PathBuf;

use super::*;

const P: &str = r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn rels(items: &[(&str, &str, &str)]) -> String {
    let mut s = String::from(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
    );
    for (id, kind, target) in items {
        s += &format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"/>"#);
    }
    s + "</Relationships>"
}

fn package(parts: &[(&str, String)]) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, xml) in parts {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(xml.as_bytes()).unwrap();
    }
    zip.finish().unwrap().into_inner()
}

const THEME: &str = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="t"><a:dk1><a:srgbClr val="111111"/></a:dk1><a:lt1><a:srgbClr val="EEEEEE"/></a:lt1></a:clrScheme><a:fontScheme name="f"><a:majorFont><a:latin typeface="Georgia"/></a:majorFont><a:minorFont><a:latin typeface="Verdana"/></a:minorFont></a:fontScheme></a:themeElements></a:theme>"#;

/// Three slides: the second hidden with its own colour map, the third's
/// part missing; one master with a swapped map, two layouts (the second
/// reached only from a slide).
fn sample() -> Vec<u8> {
    let presentation = format!(
        r#"<p:presentation {P}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rM"/></p:sldMasterIdLst>
<p:sldIdLst><p:sldId id="256" r:id="r1"/><p:sldId id="257" r:id="r2"/><p:sldId id="258" r:id="r3"/><p:sldId id="259" r:id="nope"/></p:sldIdLst>
<p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#
    );
    let master = format!(
        r#"<p:sldMaster {P}><p:cSld><p:spTree/></p:cSld><p:clrMap bg1="dk1" tx1="lt1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="bogus"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rL"/></p:sldLayoutIdLst></p:sldMaster>"#
    );
    let layout = |kind: &str, extra: &str| {
        format!(
            r#"<p:sldLayout {P} type="{kind}" showMasterSp="0"><p:cSld name="L {kind}"><p:spTree/></p:cSld>{extra}</p:sldLayout>"#
        )
    };
    let slide = |attrs: &str, extra: &str| {
        format!(r#"<p:sld {P} {attrs}><p:cSld><p:spTree/></p:cSld>{extra}</p:sld>"#)
    };
    package(&[
        (
            "_rels/.rels",
            rels(&[("rId1", "officeDocument", "ppt/presentation.xml")]),
        ),
        ("ppt/presentation.xml", presentation),
        (
            "ppt/_rels/presentation.xml.rels",
            rels(&[
                ("rM", "slideMaster", "slideMasters/slideMaster1.xml"),
                ("r1", "slide", "slides/slide1.xml"),
                ("r2", "slide", "slides/slide2.xml"),
                ("r3", "slide", "slides/slide3.xml"),
            ]),
        ),
        ("ppt/slideMasters/slideMaster1.xml", master),
        (
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            rels(&[
                ("rL", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                ("rT", "theme", "../theme/theme1.xml"),
            ]),
        ),
        ("ppt/theme/theme1.xml", THEME.to_string()),
        (
            "ppt/slideLayouts/slideLayout1.xml",
            layout("title", "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>"),
        ),
        (
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            rels(&[("r1", "slideMaster", "../slideMasters/slideMaster1.xml")]),
        ),
        ("ppt/slideLayouts/slideLayout2.xml", layout("blank", "")),
        (
            "ppt/slideLayouts/_rels/slideLayout2.xml.rels",
            rels(&[("r1", "slideMaster", "../slideMasters/slideMaster1.xml")]),
        ),
        ("ppt/slides/slide1.xml", slide("", "")),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            rels(&[("r1", "slideLayout", "../slideLayouts/slideLayout1.xml")]),
        ),
        (
            "ppt/slides/slide2.xml",
            slide(
                r#"show="0" showMasterSp="false""#,
                r#"<p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk1"/></p:clrMapOvr>"#,
            ),
        ),
        (
            "ppt/slides/_rels/slide2.xml.rels",
            rels(&[("r1", "slideLayout", "../slideLayouts/slideLayout2.xml")]),
        ),
    ])
}

#[test]
fn structure_and_inheritance() {
    let p = Presentation::from_bytes(sample(), Limits::default()).unwrap();
    assert_eq!(p.slide_size, (720.0, 540.0));
    assert_eq!(p.masters.len(), 1);
    assert_eq!(p.masters[0].layouts, vec![0, 1]);
    assert_eq!(p.masters[0].theme.minor, "Verdana");
    assert_eq!(p.layouts[0].kind.as_deref(), Some("title"));
    assert_eq!(p.layouts[0].name, "L title");
    assert!(!p.layouts[0].show_master_shapes);
    assert_eq!(p.layouts[1].master, Some(0));

    // The unresolvable `sldId` is skipped; the missing part is kept.
    assert_eq!(p.slides.len(), 3);
    let [s1, s2, s3] = [&p.slides[0], &p.slides[1], &p.slides[2]];
    assert!(!s1.hidden && s1.show_master_shapes && s1.error.is_none());
    let map = p.color_map(s1);
    assert_eq!((map.slot("bg1"), map.slot("tx1")), ("dk1", "lt1"));
    // An unknown target keeps the default; other names pass through.
    assert_eq!((map.slot("folHlink"), map.slot("dk2")), ("folHlink", "dk2"));
    assert!(s2.hidden && !s2.show_master_shapes);
    let map = p.color_map(s2);
    assert_eq!((map.slot("bg1"), map.slot("tx1")), ("lt1", "dk1"));
    assert_eq!(p.theme(s2).major, "Georgia");
    assert!(s3.error.is_some() && s3.layout.is_none());
    assert_eq!(p.theme(s3).minor, Theme::default().minor);
}

#[test]
fn not_a_presentation() {
    let bytes = package(&[
        (
            "_rels/.rels",
            rels(&[("rId1", "officeDocument", "ppt/presentation.xml")]),
        ),
        ("ppt/presentation.xml", "<workbook/>".into()),
    ]);
    assert!(matches!(
        Presentation::from_bytes(bytes, Limits::default()),
        Err(Error::NotAPresentation(_))
    ));
    assert!(Presentation::from_bytes(b"x".to_vec(), Limits::default()).is_err());
}

fn fixture(name: &str) -> Presentation {
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/fixtures/pptx")
        .join(name)
        .join("input.pptx");
    Presentation::from_bytes(std::fs::read(path).unwrap(), Limits::default()).unwrap()
}

#[test]
fn powerpoint_fixtures() {
    let p = fixture("corpus-features");
    assert_eq!(p.slide_size, (960.0, 540.0));
    assert_eq!(p.slides.len(), 10);
    assert_eq!(p.masters.len(), 1);
    assert_eq!(p.masters[0].layouts.len(), 11);
    assert_eq!(p.masters[0].theme.minor, "Calibri");
    let kinds: Vec<_> = p
        .slides
        .iter()
        .map(|s| p.layout_of(s).and_then(|l| l.kind.as_deref()))
        .collect();
    assert_eq!(&kinds[..3], &[Some("title"), Some("obj"), Some("blank")]);
    for s in &p.slides {
        assert!(s.error.is_none() && !s.hidden, "{}", s.part);
        assert_eq!(p.color_map(s).slot("tx1"), "dk1");
    }
    // The export leaves hidden slides out (probe-structure: 2 pages).
    let p = fixture("probe-structure");
    assert_eq!(p.slide_size, (720.0, 540.0));
    let hidden: Vec<bool> = p.slides.iter().map(|s| s.hidden).collect();
    assert_eq!(hidden, [false, true, false]);
    assert_eq!(
        p.layout_of(&p.slides[2]).and_then(|l| l.kind.as_deref()),
        Some("titleOnly")
    );
    for name in ["probe-kerning", "probe-line-spacing"] {
        let p = fixture(name);
        assert!(!p.slides.is_empty(), "{name}");
    }
}

/// Each part of a real deck truncated, emptied or made not-XML in turn:
/// an error or a presentation, never a panic.
#[test]
fn damaged_parts_do_not_panic() {
    use std::io::Read;
    let path = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/fixtures/pptx/corpus-features/input.pptx");
    let bytes = std::fs::read(path).unwrap();
    let mut zip = zip::ZipArchive::new(Cursor::new(&bytes)).unwrap();
    let parts: Vec<(String, Vec<u8>)> = (0..zip.len())
        .map(|i| {
            let mut f = zip.by_index(i).unwrap();
            let mut data = Vec::new();
            f.read_to_end(&mut data).unwrap();
            (f.name().unwrap().to_string(), data)
        })
        .collect();
    for i in 0..parts.len() {
        if !(parts[i].0.ends_with(".xml") || parts[i].0.ends_with(".rels")) {
            continue;
        }
        for damage in 0..3 {
            let mut damaged = parts.clone();
            let data = &mut damaged[i].1;
            match damage {
                0 => data.truncate(data.len() / 2),
                1 => data.clear(),
                _ => *data = b"<x a=\"1\" a=\"2\"/>".to_vec(),
            }
            let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
            for (name, data) in &damaged {
                out.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
                    .unwrap();
                out.write_all(data).unwrap();
            }
            let bytes = out.finish().unwrap().into_inner();
            let _ = Presentation::from_bytes(bytes, Limits::default());
        }
    }
}
