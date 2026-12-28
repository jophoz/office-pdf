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

fn package<T: AsRef<[u8]>>(parts: &[(&str, T)]) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, data) in parts {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(data.as_ref()).unwrap();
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

/// A 1x1 PNG.
const PNG: &[u8] = &[
    0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4,
    0x89, 0x00, 0x00, 0x00, 0x0A, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
    0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE,
    0x42, 0x60, 0x82,
];

/// One slide holding a group (with a connector and a nested group), a
/// cropped picture, a picture whose part is missing, a graphic frame and an
/// `mc:AlternateContent`, and groups nested past the limit.
fn shapes_sample() -> Vec<u8> {
    let sp = |id: u32, extra: &str| {
        format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="S{id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>{extra}</p:spPr></p:sp>"#
        )
    };
    let group = |id: u32, inner: &str| {
        format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{id}" name="G{id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="254000" cy="254000"/><a:chOff x="0" y="0"/><a:chExt cx="127000" cy="127000"/></a:xfrm><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:grpSpPr>{inner}</p:grpSp>"#
        )
    };
    let pic = |id: u32, rid: &str| {
        format!(
            r#"<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="P{id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid}"/><a:srcRect l="10000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm rot="5400000" flipH="1"><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#
        )
    };
    let cxn = r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="C3"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm flipV="1"><a:off x="0" y="0"/><a:ext cx="12700" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="25400"><a:tailEnd type="triangle"/></a:ln></p:spPr><p:style><a:lnRef idx="2"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="0"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="1"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef></p:style></p:cxnSp>"#;
    let mut deep = sp(99, "");
    for i in 0..40 {
        deep = group(100 + i, &deep);
    }
    let tree = [
        group(
            2,
            &format!("{cxn}{}", group(4, &sp(5, "<a:grpFill/>"))),
        ),
        pic(6, "rImg"),
        pic(7, "rMissing"),
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="8" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="12700" y="0"/><a:ext cx="12700" cy="12700"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"/></a:graphic></p:graphicFrame>"#.to_string(),
        format!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p14">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
            sp(9, ""),
            sp(10, "<a:noFill/>")
        ),
        r#"<p:sp><p:nvSpPr><p:cNvPr id="11" name="Title" hidden="1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>"#.to_string(),
        deep,
    ]
    .concat();
    let presentation = format!(
        r#"<p:presentation {P}><p:sldIdLst><p:sldId id="256" r:id="r1"/></p:sldIdLst><p:sldSz cx="9144000" cy="6858000"/></p:presentation>"#
    );
    let slide = format!(
        r#"<p:sld {P}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{tree}</p:spTree></p:cSld></p:sld>"#
    );
    package(&[
        (
            "_rels/.rels",
            rels(&[("rId1", "officeDocument", "ppt/presentation.xml")]).into_bytes(),
        ),
        ("ppt/presentation.xml", presentation.into_bytes()),
        (
            "ppt/_rels/presentation.xml.rels",
            rels(&[("r1", "slide", "slides/slide1.xml")]).into_bytes(),
        ),
        ("ppt/slides/slide1.xml", slide.into_bytes()),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            rels(&[
                ("rImg", "image", "../media/image1.png"),
                ("rMissing", "image", "../media/nothing.png"),
            ])
            .into_bytes(),
        ),
        ("ppt/media/image1.png", PNG.to_vec()),
    ])
}

#[test]
fn shape_tree() {
    use crate::shapes::{ShapeKind, flatten};
    use drawingml::props::{EndKind, Fill};

    let p = Presentation::from_bytes(shapes_sample(), Limits::default()).unwrap();
    let shapes = &p.slides[0].shapes;
    let ids: Vec<u32> = shapes.iter().map(|s| s.id).collect();
    // The fallback of the alternate content; of the 40 nested groups, the
    // levels past the limit are dropped (with the shape at the bottom).
    assert_eq!(ids, [2, 6, 7, 8, 10, 11, 139]);
    let deep = flatten(&shapes[6..]);
    assert_eq!(deep.len(), 32);
    assert!(deep.iter().all(|s| s.id != 99));

    let ShapeKind::Group { fill, children, .. } = &shapes[0].kind else {
        panic!("not a group")
    };
    assert!(matches!(fill, Some(Fill::Solid(_))));
    let x = shapes[0].xfrm.unwrap();
    assert_eq!(x.child, Some([0.0, 0.0, 10.0, 10.0]));
    assert_eq!((x.w, x.h), (20.0, 20.0));
    let ShapeKind::Connector { props } = &children[0].kind else {
        panic!("not a connector")
    };
    assert!(children[0].xfrm.unwrap().flip_v);
    let line = props.line.as_ref().unwrap();
    assert_eq!(line.width, Some(2.0));
    assert_eq!(line.tail.map(|t| t.kind), Some(EndKind::Triangle));
    assert_eq!(
        props
            .style
            .as_ref()
            .and_then(|s| s.line.as_ref())
            .map(|r| r.index),
        Some(2)
    );
    assert_eq!(
        props.geometry.as_ref().and_then(|g| g.preset.as_deref()),
        Some("line")
    );
    let ids: Vec<u32> = flatten(&shapes[..6]).iter().map(|s| s.id).collect();
    assert_eq!(ids, [2, 3, 4, 5, 6, 7, 8, 10, 11]);
    let inner = flatten(shapes)[3];
    assert!(matches!(
        &inner.kind,
        ShapeKind::Shape { props } if matches!(props.fill, Some(Fill::Group))
    ));

    let ShapeKind::Picture { picture, .. } = &shapes[1].kind else {
        panic!("not a picture")
    };
    let picture = picture.as_ref().unwrap();
    assert_eq!((picture.pixel_width, picture.pixel_height), (1, 1));
    assert_eq!(picture.src_rect, Some([0.1, 0.0, 0.0, 0.0]));
    let x = shapes[1].xfrm.unwrap();
    assert_eq!(x.rotation, 90.0);
    assert!(x.flip_h);
    assert!(matches!(
        &shapes[2].kind,
        ShapeKind::Picture { picture: None, .. }
    ));
    assert!(matches!(
        &shapes[3].kind,
        ShapeKind::GraphicFrame { uri, table: None, .. } if uri.ends_with("/table")
    ));
    assert_eq!(shapes[3].xfrm.map(|x| x.x), Some(1.0));
    assert!(matches!(
        &shapes[4].kind,
        ShapeKind::Shape { props } if matches!(props.fill, Some(Fill::None))
    ));
    let title = &shapes[5];
    assert!(title.hidden);
    assert_eq!(
        title.placeholder.as_ref().and_then(|p| p.kind.as_deref()),
        Some("title")
    );
    assert!(title.xfrm.is_none());
    assert!(matches!(&title.kind, ShapeKind::Shape { props } if props.geometry.is_none()));
}

#[test]
fn probe_shapes_tree() {
    use crate::shapes::{ShapeKind, flatten};

    let p = fixture("probe-shapes");
    assert_eq!(p.slides.len(), 5);
    let count = |i: usize| flatten(&p.slides[i].shapes).len();
    assert_eq!(count(0), 21);
    // Slide 2: 18 lines, 4 shapes and 2 connectors.
    assert_eq!(count(1), 24);
    // Slide 3: two groups (one nested), 3 pictures, the freeform.
    let top = &p.slides[2].shapes;
    assert_eq!(top.len(), 6);
    let pictures = top
        .iter()
        .filter(|s| {
            matches!(
                &s.kind,
                ShapeKind::Picture {
                    picture: Some(_),
                    ..
                }
            )
        })
        .count();
    assert_eq!(pictures, 3);
    // The master's band and the Blank layout's circle.
    let master = p.master_of(&p.slides[3]).unwrap();
    assert!(master.shapes.iter().any(|s| s.placeholder.is_none()));
    let layout = p.layout_of(&p.slides[3]).unwrap();
    assert_eq!(
        layout
            .shapes
            .iter()
            .filter(|s| s.placeholder.is_none())
            .count(),
        1
    );
    assert!(!p.slides[4].show_master_shapes);
    assert_eq!(p.styles(&p.slides[0]).lines.len(), 3);
}

/// Each run of probe-text-inheritance as PowerPoint exported it (font,
/// bold, italic, size, colour), from `pdf-probe ops` on reference.pdf.
#[test]
fn probe_text_inheritance_runs() {
    use drawingml::props::Fill;
    use drawingml::text::RunKind;

    let p = fixture("probe-text-inheritance");
    let run = |slide: usize, text: &str| {
        let s = &p.slides[slide];
        let theme = p.theme(s);
        let map = p.color_map(s);
        for shape in crate::shapes::flatten(&s.shapes) {
            let Some(t) = p.resolve_text(s, shape) else {
                continue;
            };
            for para in &t.paragraphs {
                for r in &para.runs {
                    let (RunKind::Text(t) | RunKind::Field { text: t, .. }) = &r.kind else {
                        continue;
                    };
                    if t != text {
                        continue;
                    }
                    let rgb = match &r.props.fill {
                        Some(Fill::Solid(c)) => {
                            c.resolve(&|n| theme.colors.get(map.slot(n)).copied())
                                .unwrap()
                                .rgb
                        }
                        other => panic!("{text}: fill {other:?}"),
                    };
                    return (
                        r.props.latin.clone().unwrap_or_default(),
                        r.props.bold.unwrap_or(false),
                        r.props.italic.unwrap_or(false),
                        r.props.size.unwrap_or(18.0),
                        rgb,
                    );
                }
            }
        }
        panic!("no run {text:?} on slide {}", slide + 1);
    };
    let check = |slide, text, font: &str, bold, italic, size: f32, rgb: u32| {
        let (f, b, i, s, c) = run(slide, text);
        assert_eq!((f.as_str(), b, i, s), (font, bold, italic, size), "{text}");
        let want = rgb.to_be_bytes();
        for k in 0..3 {
            assert!(
                c[k].abs_diff(want[k + 1]) <= 1,
                "{text}: {c:02X?} for {rgb:06X}"
            );
        }
    };
    // Slide 1: the layout's title lstStyle (36) over titleStyle's colour
    // and the theme's major font; the body's levels through the slide's,
    // layout's and master placeholder's lstStyles over bodyStyle.
    check(0, "Título herdado", "Cambria", false, false, 36.0, 0x004080);
    check(0, "Nível um", "Calibri", false, true, 26.0, 0x008000);
    check(0, "Nível dois", "Calibri", false, false, 23.0, 0x000000);
    check(0, "Nível três", "Calibri", false, false, 19.0, 0xFF6600);
    check(0, "Local", "Calibri", true, true, 30.0, 0x008000);
    // Footer and slide number: the master placeholder over
    // defaultTextStyle (italic), not otherStyle (bold) nor bodyStyle.
    check(0, "Rodapé", "Calibri", false, true, 12.0, 0x767676);
    check(0, "1", "Calibri", false, true, 12.0, 0x767676);
    // Slide 2: not placeholders: defaultTextStyle, the font reference over it.
    check(1, "Caixa um", "Calibri", false, true, 13.0, 0xC00000);
    check(1, "Caixa dois", "Calibri", false, false, 15.0, 0x000000);
    check(1, "Forma", "Calibri", false, true, 13.0, 0xFFFFFF);
    check(1, "Forma maior", "Cambria", false, true, 13.0, 0xFFFFFF);
    // Slide 3: the Title Slide layout's sizes; its subtitle is a body.
    check(2, "Capa", "Cambria", false, false, 60.0, 0x004080);
    check(2, "Subtítulo", "Calibri", false, false, 24.0, 0x008000);
    // Slide 4: titleStyle's own size.
    check(3, "Duas colunas", "Cambria", false, false, 40.0, 0x004080);
    check(3, "Direita", "Calibri", false, false, 26.0, 0x008000);
}

/// Placeholders land where the reference draws them: the layout's moved
/// and filled body, the master's footer, the second body of Two Content
/// by its idx, and a body moved on the slide.
#[test]
fn probe_text_inheritance_placeholders() {
    use crate::shapes::ShapeKind;
    use drawingml::props::Fill;

    let p = fixture("probe-text-inheritance");
    let placed = |slide: usize, name_has: &str| {
        let s = &p.slides[slide];
        let shape = s
            .shapes
            .iter()
            .find(|sh| {
                sh.text
                    .as_ref()
                    .is_some_and(|t| t.paragraphs.iter().any(|p| p.text().contains(name_has)))
            })
            .unwrap_or_else(|| panic!("no shape with {name_has:?}"));
        p.resolved_shape(s, shape)
    };
    let body = placed(0, "Nível um");
    let x = body.xfrm.unwrap();
    assert_eq!((x.x, x.w), (480.0, 420.0));
    let ShapeKind::Shape { props } = &body.kind else {
        panic!()
    };
    assert!(matches!(props.fill, Some(Fill::Solid(_))));
    assert!(props.geometry.is_some());
    let footer = placed(0, "Rodapé").xfrm.unwrap();
    assert_eq!((footer.x, footer.y, footer.w), (318.0, 500.5, 324.0));
    let left = placed(3, "Esquerda").xfrm.unwrap();
    assert_eq!(left.x, 120.0);
    let right = placed(3, "Direita").xfrm.unwrap();
    assert!((right.x - 486.0).abs() < 0.1, "{right:?}");
    // The layout placeholders are not the slide's: nothing else moved.
    let title = placed(3, "Duas colunas").xfrm.unwrap();
    assert!((title.x - 66.0).abs() < 0.1, "{title:?}");
}

#[test]
fn probe_backgrounds_inherit() {
    use crate::background::Background;
    use drawingml::props::{BaseColor, Fill};

    let p = fixture("probe-backgrounds");
    assert_eq!(p.slides.len(), 11);
    let solid = |i: usize| match p.background(&p.slides[i]) {
        Some(Background::Fill(Fill::Solid(c))) => match c.base {
            BaseColor::Rgb(rgb) => Some(rgb),
            _ => None,
        },
        _ => None,
    };
    // The master's grey, the "Title Only" layout's green, the slide's own.
    assert!(p.slides[0].background.is_none());
    assert_eq!(solid(0), Some([0xE8, 0xE8, 0xE8]));
    assert_eq!(solid(1), Some([0xD8, 0xF0, 0xD8]));
    assert_eq!(solid(2), Some([0xFF, 0xE0, 0xA0]));
    assert!(matches!(
        p.background(&p.slides[4]),
        Some(Background::Fill(Fill::Gradient(_)))
    ));
    let Some(Background::Fill(Fill::Picture(pic))) = p.background(&p.slides[6]) else {
        panic!("slide 7 has no picture")
    };
    assert!(pic.tile.is_some());
    let Some(Background::Fill(Fill::Picture(pic))) = p.background(&p.slides[5]) else {
        panic!("slide 6 has no picture")
    };
    assert!(pic.tile.is_none());
    assert!(matches!(
        p.background(&p.slides[7]),
        Some(Background::Fill(Fill::Pattern { .. }))
    ));
    let Some(Background::Reference(r)) = p.background(&p.slides[8]) else {
        panic!("slide 9 has no reference")
    };
    assert_eq!(r.index, 1003);
    // Hiding the master's graphics keeps the slide's background.
    assert!(!p.slides[9].show_master_shapes);
    assert_eq!(solid(9), Some([0xC0, 0xE0, 0xFF]));
}

#[test]
fn probe_smartart_drawing() {
    use drawingml::props::{BaseColor, Fill};
    use drawingml::text::RunKind;

    let p = fixture("probe-smartart");
    let diagram = |slide: usize, n: usize| -> &[crate::shapes::Shape] {
        let frames: Vec<_> = p.slides[slide]
            .shapes
            .iter()
            .filter_map(|s| match &s.kind {
                ShapeKind::GraphicFrame { uri, diagram, .. } if uri == DIAGRAM_URI => {
                    Some(diagram.as_slice())
                }
                _ => None,
            })
            .collect();
        frames[n]
    };
    // Basic Block List: five rectangles in the frame's space, each with its
    // text box.
    let blocks = diagram(0, 0);
    assert_eq!(blocks.len(), 5);
    assert!(blocks.iter().all(|s| s.diagram && s.text_box.is_some()));
    let first = blocks[0].xfrm.as_ref().unwrap();
    assert!(first.x.abs() < 1.0 && first.y > 0.0 && first.w < 840.0);

    // Text a font reference does not colour is tx1, and neither the
    // presentation's default text style (italic) nor the master's other
    // style (underlined) reaches a node.
    let s = &p.slides[2];
    let list = diagram(2, 1);
    let mut seen = 0;
    for shape in list {
        let Some(t) = p.resolve_text(s, shape) else {
            continue;
        };
        for r in t.paragraphs.iter().flat_map(|p| &p.runs) {
            let RunKind::Text(text) = &r.kind else {
                continue;
            };
            assert_eq!(r.props.italic, None, "{text}");
            assert_eq!(r.props.underline, None, "{text}");
            let Some(Fill::Solid(c)) = &r.props.fill else {
                panic!("{text}: {:?}", r.props.fill);
            };
            let want = if text == "Segundo item" { "tx1" } else { "lt1" };
            assert_eq!(c.base, BaseColor::Scheme(want.into()), "{text}");
            seen += 1;
        }
    }
    assert_eq!(seen, 3);
}

#[test]
fn broken_diagram_parts_draw_nothing() {
    let frame = |rel: &str| {
        format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="D"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></p:xfrm><a:graphic><a:graphicData uri="{DIAGRAM_URI}"><dgm:relIds xmlns:dgm="{DIAGRAM_URI}" r:dm="{rel}"/></a:graphicData></a:graphic></p:graphicFrame>"#
        )
    };
    let slide = format!(
        r#"<p:sld {P}><p:cSld><p:spTree>{}{}{}{}</p:spTree></p:cSld></p:sld>"#,
        frame("rData"),
        frame("rBadData"),
        frame("rNoExt"),
        frame("missing"),
    );
    let data = |rel: &str| {
        format!(
            r#"<dgm:dataModel xmlns:dgm="{DIAGRAM_URI}"><dgm:extLst><a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="{rel}"/></a:ext></dgm:extLst></dgm:dataModel>"#
        )
    };
    let bytes = package(&[
        (
            "_rels/.rels",
            rels(&[("rId1", "officeDocument", "ppt/presentation.xml")]),
        ),
        (
            "ppt/presentation.xml",
            format!(r#"<p:presentation {P}><p:sldIdLst><p:sldId id="256" r:id="r1"/></p:sldIdLst></p:presentation>"#),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            rels(&[("r1", "slide", "slides/slide1.xml")]),
        ),
        ("ppt/slides/slide1.xml", slide),
        (
            "ppt/slides/_rels/slide1.xml.rels",
            rels(&[
                ("rData", "diagramData", "../diagrams/data1.xml"),
                ("rBadData", "diagramData", "../diagrams/data2.xml"),
                ("rNoExt", "diagramData", "../diagrams/data3.xml"),
                ("rDrawing", "diagramDrawing", "../diagrams/drawing1.xml"),
                ("rGone", "diagramDrawing", "../diagrams/gone.xml"),
            ]),
        ),
        ("ppt/diagrams/data1.xml", data("rDrawing")),
        ("ppt/diagrams/data2.xml", data("rGone")),
        ("ppt/diagrams/data3.xml", "<not xml".to_string()),
        (
            "ppt/diagrams/drawing1.xml",
            r#"<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:sp><dsp:nvSpPr><dsp:cNvPr id="0" name=""/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm></dsp:spPr><dsp:txXfrm><a:off x="1270" y="0"/><a:ext cx="6350" cy="12700"/></dsp:txXfrm></dsp:sp></dsp:spTree></dsp:drawing>"#.to_string(),
        ),
    ]);
    let p = Presentation::from_bytes(bytes, Limits::default()).unwrap();
    let counts: Vec<usize> = p.slides[0]
        .shapes
        .iter()
        .map(|s| match &s.kind {
            ShapeKind::GraphicFrame { diagram, .. } => diagram.len(),
            _ => usize::MAX,
        })
        .collect();
    assert_eq!(counts, [1, 0, 0, 0]);
    let ShapeKind::GraphicFrame { diagram, .. } = &p.slides[0].shapes[0].kind else {
        unreachable!()
    };
    let text_box = diagram[0].text_box.as_ref().unwrap();
    assert_eq!((text_box.x, text_box.w), (0.1, 0.5));
}

#[test]
fn probe_charts_parts() {
    use drawingml::chart::{Grouping, LegendPos, PlotKind};

    let p = fixture("probe-charts");
    let charts: Vec<&ChartSpace> = p
        .slides
        .iter()
        .flat_map(|s| &s.shapes)
        .filter_map(|s| match &s.kind {
            ShapeKind::GraphicFrame {
                uri,
                chart: Some(c),
                ..
            } if uri == shapes::CHART_URI => Some(c.as_ref()),
            _ => None,
        })
        .collect();
    assert_eq!(charts.len(), 9);
    let kinds: Vec<&PlotKind> = charts.iter().map(|c| &c.plots[0].kind).collect();
    assert!(matches!(
        kinds[2],
        PlotKind::Bar {
            horizontal: true,
            ..
        }
    ));
    assert!(matches!(kinds[3], PlotKind::Line { markers: true }));
    assert!(matches!(kinds[4], PlotKind::Pie { .. }));
    assert!(matches!(kinds[7], PlotKind::Scatter));
    assert!(matches!(kinds[8], PlotKind::Doughnut { .. }));
    let first = &charts[0].plots[0];
    assert_eq!(first.series.len(), 3);
    assert_eq!(first.series[0].name.as_deref(), Some("Série 1"));
    assert_eq!(first.series[0].values.numbers[0], Some(4.3));
    assert_eq!(
        first.series[0].categories.text[3].as_deref(),
        Some("Categoria 4")
    );
    assert_eq!(charts[5].plots[0].grouping, Grouping::Stacked);
    assert!(charts[5].title.is_some());
    assert_eq!(
        charts[5].legend.as_ref().unwrap().position,
        LegendPos::Right
    );
    // The automatic title of a pie comes from its only series: no c:title.
    assert!(charts[4].title.is_none() && !charts[4].auto_title_deleted);
}
