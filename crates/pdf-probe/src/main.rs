//! Inspects PDFs exported by Excel and PowerPoint, for the measurements in
//! docs/MEASUREMENTS.md.
//!
//!     pdf-probe images <pdf>          image XObjects, their filters and effective ppi
//!     pdf-probe ops <pdf> [page]      colours, rectangles and text with page positions
//!
//! Positions are in points, PDF space (origin bottom-left), after the CTM.

use std::collections::BTreeMap;

use lopdf::content::Content;
use lopdf::{Dictionary, Document, Encoding, Object, ObjectId};

type Matrix = [f32; 6];
const IDENTITY: Matrix = [1.0, 0.0, 0.0, 1.0, 0.0, 0.0];

/// `a` then `b`.
fn concat(a: Matrix, b: Matrix) -> Matrix {
    [
        a[0] * b[0] + a[1] * b[2],
        a[0] * b[1] + a[1] * b[3],
        a[2] * b[0] + a[3] * b[2],
        a[2] * b[1] + a[3] * b[3],
        a[4] * b[0] + a[5] * b[2] + b[4],
        a[4] * b[1] + a[5] * b[3] + b[5],
    ]
}

fn num(o: &Object) -> f32 {
    match o {
        Object::Integer(i) => *i as f32,
        Object::Real(r) => *r,
        _ => 0.0,
    }
}

fn matrix(ops: &[Object]) -> Option<Matrix> {
    (ops.len() == 6).then(|| std::array::from_fn(|i| num(&ops[i])))
}

fn fmt(v: f32) -> String {
    let s = format!("{v:.3}");
    s.trim_end_matches('0').trim_end_matches('.').to_string()
}

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let (cmd, path) = match (args.first(), args.get(1)) {
        (Some(c), Some(p)) => (c.as_str(), p.as_str()),
        _ => {
            eprintln!("usage: pdf-probe images|ops <pdf> [page]");
            std::process::exit(2);
        }
    };
    let doc = match Document::load(path) {
        Ok(d) => d,
        Err(e) => {
            eprintln!("{path}: {e}");
            std::process::exit(1);
        }
    };
    let only_page: Option<u32> = args.get(2).and_then(|p| p.parse().ok());
    for (page_no, page_id) in doc.get_pages() {
        if only_page.is_some_and(|p| p != page_no) {
            continue;
        }
        let probe = Probe {
            doc: &doc,
            page: page_no,
            mode: cmd,
        };
        let resources = page_resources(&doc, page_id);
        let content = doc.get_page_content(page_id);
        if cmd == "ops" {
            println!("== page {page_no}");
        }
        probe.run(&content, &resources, IDENTITY, 0);
    }
}

/// The page's resource dictionary, inherited ones merged under its own.
fn page_resources(doc: &Document, page_id: ObjectId) -> Dictionary {
    let (own, inherited) = doc
        .get_page_resources(page_id)
        .unwrap_or((None, Vec::new()));
    let mut merged = Dictionary::new();
    for id in inherited.iter().rev() {
        if let Ok(d) = doc.get_dictionary(*id) {
            for (k, v) in d.iter() {
                merged.set(k.clone(), v.clone());
            }
        }
    }
    if let Some(d) = own {
        for (k, v) in d.iter() {
            merged.set(k.clone(), v.clone());
        }
    }
    merged
}

struct Probe<'a> {
    doc: &'a Document,
    page: u32,
    mode: &'a str,
}

impl Probe<'_> {
    fn deref<'o>(&'o self, o: &'o Object) -> &'o Object {
        match o {
            Object::Reference(id) => self.doc.get_object(*id).unwrap_or(o),
            _ => o,
        }
    }

    fn sub_dict(&self, resources: &Dictionary, key: &[u8]) -> Dictionary {
        resources
            .get(key)
            .ok()
            .map(|o| self.deref(o))
            .and_then(|o| o.as_dict().ok())
            .cloned()
            .unwrap_or_default()
    }

    fn run(&self, content: &[u8], resources: &Dictionary, base: Matrix, depth: usize) {
        let Ok(content) = Content::decode(content) else {
            eprintln!("page {}: content stream does not decode", self.page);
            return;
        };
        let xobjects = self.sub_dict(resources, b"XObject");
        let fonts = self.sub_dict(resources, b"Font");
        let mut encodings: BTreeMap<Vec<u8>, Option<Encoding>> = BTreeMap::new();
        let indent = "  ".repeat(depth);
        let mut stack = vec![base];
        let mut ctm = base;
        let (mut tm, mut tlm) = (IDENTITY, IDENTITY);
        let (mut font, mut size, mut leading) = (Vec::new(), 0.0, 0.0);
        let ops_mode = self.mode == "ops";
        for op in &content.operations {
            let o = &op.operands;
            match op.operator.as_str() {
                "q" => stack.push(ctm),
                "Q" => ctm = stack.pop().unwrap_or(base),
                "cm" => {
                    if let Some(m) = matrix(o) {
                        ctm = concat(m, ctm);
                    }
                }
                "BT" => (tm, tlm) = (IDENTITY, IDENTITY),
                "Tm" => {
                    if let Some(m) = matrix(o) {
                        (tm, tlm) = (m, m);
                    }
                }
                "Td" | "TD" if o.len() == 2 => {
                    if op.operator == "TD" {
                        leading = -num(&o[1]);
                    }
                    tlm = concat([1.0, 0.0, 0.0, 1.0, num(&o[0]), num(&o[1])], tlm);
                    tm = tlm;
                }
                "TL" if o.len() == 1 => leading = num(&o[0]),
                "T*" => {
                    tlm = concat([1.0, 0.0, 0.0, 1.0, 0.0, -leading], tlm);
                    tm = tlm;
                }
                "Tf" if o.len() == 2 => {
                    font = o[0].as_name().map(<[u8]>::to_vec).unwrap_or_default();
                    size = num(&o[1]);
                }
                "Tj" | "TJ" | "'" | "\"" if ops_mode => {
                    let bytes: Vec<u8> = match op.operator.as_str() {
                        "TJ" => o
                            .first()
                            .and_then(|a| a.as_array().ok())
                            .map(|a| {
                                a.iter()
                                    .filter_map(|i| i.as_str().ok())
                                    .flatten()
                                    .copied()
                                    .collect()
                            })
                            .unwrap_or_default(),
                        _ => o
                            .last()
                            .and_then(|s| s.as_str().ok())
                            .map(<[u8]>::to_vec)
                            .unwrap_or_default(),
                    };
                    let encoding = encodings.entry(font.clone()).or_insert_with(|| {
                        fonts
                            .get(&font)
                            .ok()
                            .map(|f| self.deref(f))
                            .and_then(|f| f.as_dict().ok())
                            .and_then(|f| f.get_font_encoding(self.doc).ok())
                    });
                    let text = encoding
                        .as_ref()
                        .and_then(|e| Document::decode_text(e, &bytes).ok())
                        .unwrap_or_else(|| format!("<{} bytes>", bytes.len()));
                    let at = concat(tm, ctm);
                    let base_font = fonts
                        .get(&font)
                        .ok()
                        .map(|f| self.deref(f))
                        .and_then(|f| f.as_dict().ok())
                        .and_then(|f| f.get(b"BaseFont").ok())
                        .and_then(|n| n.as_name().ok())
                        .map(|n| String::from_utf8_lossy(n).into_owned())
                        .unwrap_or_default();
                    let font_name = format!("{}({base_font})", String::from_utf8_lossy(&font));
                    println!(
                        "{indent}text x={} y={} size={} font={font_name} {:?}",
                        fmt(at[4]),
                        fmt(at[5]),
                        fmt(size * (at[2] * at[2] + at[3] * at[3]).sqrt()),
                        text
                    );
                }
                "rg" | "RG" | "g" | "G" | "k" | "K" | "sc" | "SC" | "scn" | "SCN" | "cs" | "CS"
                | "gs"
                    if ops_mode =>
                {
                    let values: Vec<String> = o
                        .iter()
                        .map(|v| match v {
                            Object::Name(n) => format!("/{}", String::from_utf8_lossy(n)),
                            v => fmt(num(v)),
                        })
                        .collect();
                    let rgb = if op.operator.eq_ignore_ascii_case("rg") && o.len() == 3 {
                        let hex: String = o
                            .iter()
                            .map(|v| format!("{:02X}", (num(v) * 255.0).round() as u8))
                            .collect();
                        format!("  #{hex}")
                    } else {
                        String::new()
                    };
                    println!("{indent}{} {}{rgb}", op.operator, values.join(" "));
                }
                "re" if ops_mode && o.len() == 4 => {
                    let (x, y) = (num(&o[0]), num(&o[1]));
                    let (w, h) = (num(&o[2]), num(&o[3]));
                    let p = concat([1.0, 0.0, 0.0, 1.0, x, y], ctm);
                    println!(
                        "{indent}rect x={} y={} w={} h={}",
                        fmt(p[4]),
                        fmt(p[5]),
                        fmt(w * ctm[0]),
                        fmt(h * ctm[3])
                    );
                }
                "f" | "f*" | "F" | "S" | "B" | "B*" | "b" | "b*" | "n" | "W" | "W*" if ops_mode => {
                    println!("{indent}{}", op.operator);
                }
                "Do" => {
                    let Some(name) = o.first().and_then(|n| n.as_name().ok()) else {
                        continue;
                    };
                    let Some(xobj) = xobjects.get(name).ok().map(|x| self.deref(x)) else {
                        continue;
                    };
                    let Ok(stream) = xobj.as_stream() else {
                        continue;
                    };
                    let subtype = stream.dict.get(b"Subtype").and_then(|s| s.as_name());
                    match subtype {
                        Ok(b"Image") => self.image(name, stream, ctm, &indent),
                        Ok(b"Form") if depth < 8 => {
                            let m = stream
                                .dict
                                .get(b"Matrix")
                                .ok()
                                .and_then(|m| m.as_array().ok())
                                .and_then(|a| matrix(a))
                                .unwrap_or(IDENTITY);
                            let res = stream
                                .dict
                                .get(b"Resources")
                                .ok()
                                .map(|r| self.deref(r))
                                .and_then(|r| r.as_dict().ok())
                                .cloned()
                                .unwrap_or_else(|| resources.clone());
                            if ops_mode {
                                println!("{indent}form /{}", String::from_utf8_lossy(name));
                            }
                            let data = stream.decompressed_content().unwrap_or_default();
                            self.run(&data, &res, concat(m, ctm), depth + 1);
                        }
                        _ => {}
                    }
                }
                _ => {}
            }
        }
    }

    fn image(&self, name: &[u8], stream: &lopdf::Stream, ctm: Matrix, indent: &str) {
        let dict = &stream.dict;
        let int = |k: &[u8]| dict.get(k).ok().map(|o| num(self.deref(o)) as u32);
        let (w, h) = (int(b"Width").unwrap_or(0), int(b"Height").unwrap_or(0));
        let filter = match dict.get(b"Filter").ok().map(|f| self.deref(f)) {
            Some(Object::Name(n)) => String::from_utf8_lossy(n).into_owned(),
            Some(Object::Array(a)) => a
                .iter()
                .filter_map(|n| n.as_name().ok())
                .map(|n| String::from_utf8_lossy(n).into_owned())
                .collect::<Vec<_>>()
                .join("+"),
            _ => "none".into(),
        };
        let color_space = match dict.get(b"ColorSpace").ok().map(|c| self.deref(c)) {
            Some(Object::Name(n)) => String::from_utf8_lossy(n).into_owned(),
            Some(Object::Array(a)) => a
                .first()
                .and_then(|n| n.as_name().ok())
                .map(|n| String::from_utf8_lossy(n).into_owned())
                .unwrap_or_default(),
            _ => "-".into(),
        };
        let bpc = int(b"BitsPerComponent").unwrap_or(0);
        let interpolate = matches!(dict.get(b"Interpolate"), Ok(Object::Boolean(true)));
        let smask = dict.has(b"SMask");
        let quality = (filter == "DCTDecode")
            .then(|| jpeg_quality(&stream.content))
            .flatten()
            .map_or(String::new(), |q| format!(" jpeg-quality~{q}"));
        let (pts_w, pts_h) = (
            (ctm[0] * ctm[0] + ctm[1] * ctm[1]).sqrt(),
            (ctm[2] * ctm[2] + ctm[3] * ctm[3]).sqrt(),
        );
        let ppi = |px: u32, pts: f32| {
            if pts > 0.0 {
                px as f32 / (pts / 72.0)
            } else {
                0.0
            }
        };
        let bytes = self
            .doc
            .get_object(match dict.get(b"Length") {
                Ok(Object::Reference(id)) => *id,
                _ => (0, 0),
            })
            .ok()
            .map(num)
            .or_else(|| dict.get(b"Length").ok().map(num))
            .unwrap_or(0.0);
        println!(
            "{indent}page {} image /{} {w}x{h} {color_space} bpc={bpc} filter={filter} \
             bytes={} interpolate={interpolate} smask={smask} shown={}x{}pt ppi={}x{}{quality}",
            self.page,
            String::from_utf8_lossy(name),
            bytes as u64,
            fmt(pts_w),
            fmt(pts_h),
            fmt(ppi(w, pts_w)),
            fmt(ppi(h, pts_h)),
        );
    }
}

/// libjpeg's quality 50 luminance table, in natural order.
const IJG_LUMINANCE: [u16; 64] = [
    16, 11, 10, 16, 24, 40, 51, 61, 12, 12, 14, 19, 26, 58, 60, 55, 14, 13, 16, 24, 40, 57, 69, 56,
    14, 17, 22, 29, 51, 87, 80, 62, 18, 22, 37, 56, 68, 109, 103, 77, 24, 35, 55, 64, 81, 104, 113,
    92, 49, 64, 78, 87, 103, 121, 120, 101, 72, 92, 95, 98, 112, 100, 103, 99,
];
const ZIGZAG: [usize; 64] = [
    0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5, 12, 19, 26, 33, 40, 48, 41, 34, 27, 20,
    13, 6, 7, 14, 21, 28, 35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51, 58, 59,
    52, 45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63,
];

/// The libjpeg quality whose scaled table best matches the first 8-bit DQT:
/// the mean of table / base gives the scale factor libjpeg derives from it.
fn jpeg_quality(jpeg: &[u8]) -> Option<u32> {
    let at = jpeg.windows(2).position(|w| w == [0xFF, 0xDB])?;
    let table = jpeg.get(at + 5..at + 5 + 64)?;
    if jpeg.get(at + 4)? >> 4 != 0 {
        return None; // 16-bit table
    }
    let mut natural = [0u16; 64];
    for (k, &v) in table.iter().enumerate() {
        natural[ZIGZAG[k]] = u16::from(v);
    }
    let scale = natural
        .iter()
        .zip(IJG_LUMINANCE)
        .map(|(&v, b)| f64::from(v) * 100.0 / f64::from(b))
        .sum::<f64>()
        / 64.0;
    let q = if scale <= 100.0 {
        (200.0 - scale) / 2.0
    } else {
        5000.0 / scale
    };
    Some(q.round().clamp(1.0, 100.0) as u32)
}
