//! Damaged and hostile presentations must give a PDF or an error, never a
//! panic. The damage is made from the fixtures with a fixed seed, so a
//! failure reproduces (the same poor man's fuzzer as xlsx-pdf's).
//! `OFFICE_PDF_FUZZ_ROUNDS` raises the rounds per fixture.

use std::io::{Cursor, Read, Write};
use std::path::PathBuf;
use std::sync::atomic::{AtomicUsize, Ordering};
use std::time::{Duration, Instant};

use pptx_pdf::{Error, Options, convert, render};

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
    "4294967295",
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
    let damage = |path: &std::path::Path| {
        let mut failures = Vec::new();
        let mut slowest = (Duration::ZERO, String::new());
        let original = parts(&std::fs::read(path).unwrap());
        // Slides, layouts and masters are where the shape code reads;
        // charts, diagrams, table styles and themes have readers of their
        // own.
        let xml: Vec<usize> = (0..original.len())
            .filter(|&i| {
                let name = &original[i].0;
                name.ends_with(".xml") || name.ends_with(".rels")
            })
            .collect();
        let pick = |test: fn(&str) -> bool| -> Vec<usize> {
            xml.iter()
                .copied()
                .filter(|&i| test(&original[i].0))
                .collect()
        };
        let shapes = pick(|n| {
            n.contains("/slides/") || n.contains("slideLayout") || n.contains("slideMaster")
        });
        let parts_of_their_own = pick(|n| {
            n.contains("/charts/")
                || n.contains("/diagrams/")
                || n.contains("tableStyles")
                || n.contains("/theme/")
        });
        for round in 0..rounds {
            let mut rng = Rng(0x9E37_79B9_7F4A_7C15 ^ (round + 1));
            let mut damaged = original.clone();
            let mut names = Vec::new();
            for _ in 0..=rng.below(4) {
                let pool = match rng.below(4) {
                    0 => &xml,
                    1 if !parts_of_their_own.is_empty() => &parts_of_their_own,
                    _ => &shapes,
                };
                let i = pool[rng.below(pool.len())];
                mutate(&mut damaged[i].1, &mut rng);
                names.push(damaged[i].0.clone());
            }
            let case = path.parent().unwrap().file_name().unwrap();
            let start = Instant::now();
            let result = convert(pack(&damaged), &options);
            let took = start.elapsed();
            if took > slowest.0 {
                slowest = (took, format!("{case:?} round {round} {names:?}"));
            }
            if let Err(Error::Panic(m)) = result {
                failures.push(format!("{case:?} round {round} {names:?}: {m}"));
            }
        }
        (slowest, failures)
    };
    // A few fixtures at a time.
    let (paths, next) = (fixtures(), AtomicUsize::new(0));
    let done: Vec<_> = std::thread::scope(|scope| {
        let threads: Vec<_> = (0..4)
            .map(|_| {
                scope.spawn(|| {
                    let mut own = Vec::new();
                    while let Some(p) = paths.get(next.fetch_add(1, Ordering::Relaxed)) {
                        own.push(damage(p));
                    }
                    own
                })
            })
            .collect();
        let join = |t: std::thread::ScopedJoinHandle<'_, Vec<_>>| t.join().unwrap();
        threads.into_iter().flat_map(join).collect()
    });
    assert_eq!(done.len(), paths.len());
    let slowest = done.iter().map(|(s, _)| s).max().unwrap();
    let failures: Vec<&String> = done.iter().flat_map(|(_, f)| f).collect();
    eprintln!("slowest conversion: {:?} ({})", slowest.0, slowest.1);
    assert!(failures.is_empty(), "{failures:#?}");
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

/// A fixture with `edit` applied to every part whose name passes `which`.
fn edited(case: &str, which: impl Fn(&str) -> bool, edit: impl Fn(String) -> String) -> Vec<u8> {
    let path = fixtures()
        .into_iter()
        .find(|p| p.parent().unwrap().ends_with(case))
        .unwrap();
    let mut parts = parts(&std::fs::read(path).unwrap());
    for (name, data) in &mut parts {
        if which(name) {
            *data = edit(String::from_utf8(data.clone()).unwrap()).into_bytes();
        }
    }
    pack(&parts)
}

/// The conversion gives a PDF or an error that is not a panic (an abort
/// ends the test binary).
fn survives(bytes: Vec<u8>) {
    let start = Instant::now();
    let r = convert(bytes, &options());
    assert!(!matches!(r, Err(Error::Panic(_))), "{:?}", r.err());
    eprintln!(
        "{:?}: {:?}",
        start.elapsed(),
        r.as_ref().map(Vec::len).map_err(|e| e.to_string())
    );
}

fn crc32(bytes: &[u8]) -> u32 {
    let mut crc = !0u32;
    for &b in bytes {
        crc ^= u32::from(b);
        for _ in 0..8 {
            crc = (crc >> 1) ^ (0xEDB8_8320 & 0u32.wrapping_sub(crc & 1));
        }
    }
    !crc
}

/// A PNG that declares `w`×`h` RGBA pixels and stores none.
fn hollow_png(w: u32, h: u32) -> Vec<u8> {
    let mut out = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut chunk = |kind: &[u8], data: &[u8]| {
        out.extend((data.len() as u32).to_be_bytes());
        let mut body = kind.to_vec();
        body.extend(data);
        out.extend(&body);
        out.extend(crc32(&body).to_be_bytes());
    };
    let mut ihdr = w.to_be_bytes().to_vec();
    ihdr.extend(h.to_be_bytes());
    ihdr.extend([8, 6, 0, 0, 0]);
    chunk(b"IHDR", &ihdr);
    // An empty zlib stream.
    chunk(b"IDAT", &[0x78, 0x9C, 0x03, 0x00, 0x00, 0x00, 0x00, 0x01]);
    chunk(b"IEND", &[]);
    out
}

#[test]
fn pictures_that_declare_a_huge_size() {
    for (w, h) in [
        (60_000, 60_000),
        (0x7FFF_FFFF, 0x7FFF_FFFF),
        (1, 0x7FFF_FFFF),
    ] {
        for case in ["probe-shapes", "probe-backgrounds"] {
            let png = hollow_png(w, h);
            let path = fixtures()
                .into_iter()
                .find(|p| p.parent().unwrap().ends_with(case))
                .unwrap();
            let mut parts = parts(&std::fs::read(path).unwrap());
            for (name, data) in &mut parts {
                if name.starts_with("ppt/media/") {
                    *data = png.clone();
                }
            }
            survives(pack(&parts));
        }
    }
}

#[test]
fn automatic_numbers_past_the_counter() {
    survives(edited(
        "probe-text-box",
        |n| n.contains("/slides/"),
        |xml| {
            xml.replace(r#"startAt="3""#, r#"startAt="4294967295""#)
                .replace(
                    r#"type="alphaLcParenR"/>"#,
                    r#"type="romanUcPeriod" startAt="4294967295"/>"#,
                )
        },
    ));
}

#[test]
fn text_past_every_range() {
    for (size, inset, spacing) in [
        ("400000", "2147483647", "2147483647"),
        ("100", "-2147483648", "-2147483648"),
        ("1", "0", "0"),
    ] {
        survives(edited(
            "probe-text-box",
            |n| n.contains("/slides/") || n.contains("slideMaster"),
            |xml| {
                xml.replace(
                    "<a:rPr lang=\"pt-BR\"",
                    &format!("<a:rPr sz=\"{size}\" spc=\"{spacing}\" baseline=\"{spacing}\" lang=\"pt-BR\""),
                )
                .replace(
                    "<a:bodyPr ",
                    &format!("<a:bodyPr lIns=\"{inset}\" tIns=\"{inset}\" rIns=\"{inset}\" bIns=\"{inset}\" "),
                )
                .replace(
                    "<a:pPr>",
                    &format!(
                        "<a:pPr indent=\"{inset}\" marL=\"{inset}\"><a:lnSpc><a:spcPct val=\"{spacing}\"/></a:lnSpc><a:spcBef><a:spcPts val=\"{spacing}\"/></a:spcBef>"
                    ),
                )
            },
        ));
    }
}

/// Every cached chart number replaced by `value`.
fn chart_numbers(xml: String, value: &str) -> String {
    let mut out = String::new();
    let mut rest = xml.as_str();
    while let Some(at) = rest.find("<c:v>") {
        let (head, tail) = rest.split_at(at + 5);
        out.push_str(head);
        let end = tail.find("</c:v>").unwrap_or(tail.len());
        let v = &tail[..end];
        out.push_str(if v.parse::<f64>().is_ok() { value } else { v });
        rest = &tail[end..];
    }
    out.push_str(rest);
    out
}

#[test]
fn charts_past_every_range() {
    let charts = |n: &str| n.contains("/charts/chart");
    for value in ["1e308", "-1e308", "5e-324", "0", "-0.000001"] {
        survives(edited("probe-charts", charts, |xml| {
            chart_numbers(xml, value)
        }));
    }
    survives(edited("probe-charts", charts, |xml| {
        xml.replace(
            r#"<c:orientation val="minMax"/>"#,
            r#"<c:orientation val="maxMin"/><c:max val="1e300"/><c:min val="-1e300"/>"#,
        )
        .replace(
            r#"<c:crossBetween val="between"/>"#,
            r#"<c:crossBetween val="between"/><c:majorUnit val="1e-300"/>"#,
        )
    }));
    survives(edited("probe-charts", charts, |xml| {
        xml.replace(
            r#"<c:crossBetween val="between"/>"#,
            r#"<c:crossBetween val="between"/><c:majorUnit val="0.000000001"/>"#,
        )
    }));
    // The most points and series a chart is read with, on every chart.
    survives(edited("probe-charts", charts, |xml| {
        let Some(a) = xml.find("<c:ser>") else {
            return xml;
        };
        let Some(b) = xml[a..].find("</c:ser>").map(|b| a + b + 8) else {
            return xml;
        };
        let points: String = (0..10_000)
            .map(|i| format!("<c:pt idx=\"{i}\"><c:v>{}</c:v></c:pt>", (i * 7919) % 1000))
            .collect();
        let ser = xml[a..b].replace(
            r#"<c:ptCount val="4"/>"#,
            &format!(r#"<c:ptCount val="4294967295"/>{points}"#),
        );
        format!("{}{}{}", &xml[..a], ser.repeat(256), &xml[b..])
    }));
}

#[test]
fn effects_past_every_range() {
    for value in ["2147483647", "-2147483648", "9e99", "NaN", "1"] {
        survives(edited(
            "probe-effects-more",
            |n| n.contains("/slides/slide"),
            |xml| {
                [
                    "blurRad", "dist", "dir", "rad", "stA", "endA", "stPos", "endPos", "sy", "kx",
                ]
                .iter()
                .fold(xml, |xml, name| {
                    let start = format!(" {name}=\"");
                    let mut parts = xml.split(start.as_str());
                    let mut out = parts.next().unwrap_or_default().to_string();
                    for part in parts {
                        let rest = part.split_once('"').map_or("", |(_, r)| r);
                        out.push_str(&format!(" {name}=\"{value}\"{rest}"));
                    }
                    out
                })
            },
        ));
    }
}

#[test]
fn the_deadline_stops_a_heavy_slide() {
    // One slide with its first shape 20 000 times: drawing it takes far
    // longer than the deadline, which is checked before each shape.
    let bytes = edited(
        "probe-shapes",
        |n| n == "ppt/slides/slide1.xml",
        |xml| {
            let Some(a) = xml.find("<p:sp>") else {
                return xml;
            };
            let Some(b) = xml[a..].find("</p:sp>").map(|b| a + b + 7) else {
                return xml;
            };
            format!("{}{}{}", &xml[..a], xml[a..b].repeat(20_000), &xml[b..])
        },
    );
    // Drawing only: reading is not under the deadline.
    let p = pptx::Presentation::from_bytes(bytes, opc::Limits::default()).unwrap();
    let start = Instant::now();
    let unbounded = Options {
        timeout: None,
        ..options()
    };
    assert!(render(&p, &unbounded).is_ok());
    let whole = start.elapsed();
    let start = Instant::now();
    let r = render(
        &p,
        &Options {
            timeout: Some(Duration::from_millis(1)),
            ..options()
        },
    );
    let stopped = start.elapsed();
    assert!(matches!(r, Err(Error::Timeout)), "{:?}", r.err());
    // Checked only between slides, it would stop after the pass that
    // collects the fonts (about a quarter of the drawing).
    assert!(stopped * 20 < whole, "{stopped:?} of {whole:?}");
}
