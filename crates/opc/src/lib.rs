//! Open Packaging Conventions (ECMA-376 Part 2) reader: the ZIP container of
//! DOCX, XLSX and PPTX.
//!
//! - parts by name, with a size cap per part and per package so a ZIP bomb
//!   fails with an error instead of exhausting memory;
//! - `[Content_Types].xml` (defaults by extension, overrides by part name);
//! - relationships (`_rels/.rels` and `<dir>/_rels/<part>.rels`), with
//!   targets resolved to part names.
//!
//! Written for office-pdf after docxide-pdf's `read_zip_*`, `part_path` and
//! `parse_rels_xml` (src/docx/mod.rs).

use std::cell::RefCell;
use std::collections::HashMap;
use std::fmt;
use std::io::{Cursor, Read, Seek};

/// Relationship types the converters look up.
pub mod rel_type {
    pub const OFFICE_DOCUMENT: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
    pub const THEME: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
    pub const STYLES: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
    pub const WORKSHEET: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
    pub const SHARED_STRINGS: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";
    pub const SLIDE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
    pub const SLIDE_LAYOUT: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
    pub const SLIDE_MASTER: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
    pub const IMAGE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
    pub const CHART: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
    pub const DRAWING: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing";
}

#[derive(Debug)]
pub enum Error {
    /// Not a ZIP archive, or a damaged one.
    Zip(String),
    /// A part the caller required is missing.
    MissingPart(String),
    /// A part or the package as a whole decompresses past its limit, or a
    /// part has too many tags: `limit` counts `unit`s ("bytes", "tags").
    TooLarge {
        part: String,
        limit: u64,
        unit: &'static str,
    },
    /// A part is not well-formed XML or not UTF-8/UTF-16 text.
    Xml {
        part: String,
        reason: String,
    },
    Io(std::io::Error),
}

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Error::Zip(e) => write!(f, "not a valid package: {e}"),
            Error::MissingPart(p) => write!(f, "missing part {p}"),
            Error::TooLarge { part, limit, unit } => {
                write!(f, "part {part} goes past the limit of {limit} {unit}")
            }
            Error::Xml { part, reason } => write!(f, "part {part}: {reason}"),
            Error::Io(e) => write!(f, "IO error: {e}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<std::io::Error> for Error {
    fn from(e: std::io::Error) -> Self {
        Self::Io(e)
    }
}

/// Decompression limits. The defaults suit documents with a few hundred MB
/// of pictures; a server should set them from its own memory budget.
#[derive(Clone, Copy, Debug)]
pub struct Limits {
    pub max_part_bytes: u64,
    pub max_total_bytes: u64,
}

impl Default for Limits {
    fn default() -> Self {
        Self {
            max_part_bytes: 256 << 20,
            max_total_bytes: 1 << 30,
        }
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct Relationship {
    pub id: String,
    pub rel_type: String,
    /// The target resolved to a part name (no leading `/`), or the raw
    /// target when `external`.
    pub target: String,
    pub external: bool,
}

/// An opened package. Reading parts needs `&self` only: the archive sits
/// behind a `RefCell`, so a package is not `Sync`; open one per thread.
pub struct Package<R: Read + Seek> {
    zip: RefCell<zip::ZipArchive<R>>,
    /// Part names in archive order, and their indexes by lowercase name.
    names: Vec<String>,
    by_lower_name: HashMap<String, usize>,
    limits: Limits,
    read_total: RefCell<u64>,
    defaults: HashMap<String, String>,
    overrides: HashMap<String, String>,
}

impl Package<Cursor<Vec<u8>>> {
    pub fn from_bytes(bytes: Vec<u8>, limits: Limits) -> Result<Self, Error> {
        Self::open(Cursor::new(bytes), limits)
    }
}

impl<R: Read + Seek> Package<R> {
    pub fn open(reader: R, limits: Limits) -> Result<Self, Error> {
        let zip = zip::ZipArchive::new(reader).map_err(|e| Error::Zip(e.to_string()))?;
        let names: Vec<String> = (0..zip.len())
            .map(|i| match zip.name_for_index(i) {
                Some(Ok(name)) => name.into_owned(),
                _ => String::new(),
            })
            .collect();
        let mut by_lower_name = HashMap::new();
        for (i, name) in names.iter().enumerate() {
            // The first of two names differing only in case wins.
            by_lower_name.entry(name.to_ascii_lowercase()).or_insert(i);
        }
        let mut package = Self {
            zip: RefCell::new(zip),
            names,
            by_lower_name,
            limits,
            read_total: RefCell::new(0),
            defaults: HashMap::new(),
            overrides: HashMap::new(),
        };
        if let Some(xml) = package.text("[Content_Types].xml")? {
            package.read_content_types(&xml)?;
        }
        Ok(package)
    }

    fn read_content_types(&mut self, xml: &str) -> Result<(), Error> {
        let doc = parse_xml("[Content_Types].xml", xml)?;
        for node in doc.root_element().children().filter(|n| n.is_element()) {
            let content_type = node.attribute("ContentType").unwrap_or_default();
            match node.tag_name().name() {
                "Default" => {
                    if let Some(ext) = node.attribute("Extension") {
                        self.defaults
                            .insert(ext.to_ascii_lowercase(), content_type.to_string());
                    }
                }
                "Override" => {
                    if let Some(name) = node.attribute("PartName") {
                        self.overrides
                            .insert(normalize(name).to_ascii_lowercase(), content_type.into());
                    }
                }
                _ => {}
            }
        }
        Ok(())
    }

    /// Part names in the archive, in archive order.
    pub fn part_names(&self) -> Vec<String> {
        self.names.clone()
    }

    /// The bytes of a part, `None` when the package lacks it. Names may have
    /// a leading `/` and are matched case-insensitively, as OPC requires.
    pub fn bytes(&self, name: &str) -> Result<Option<Vec<u8>>, Error> {
        let name = normalize(name);
        let Some(&index) = self.by_lower_name.get(&name.to_ascii_lowercase()) else {
            return Ok(None);
        };
        let mut zip = self.zip.borrow_mut();
        let file = zip.by_index(index).map_err(|e| Error::Zip(e.to_string()))?;
        let mut total = self.read_total.borrow_mut();
        let total_room = self.limits.max_total_bytes.saturating_sub(*total);
        let room = self.limits.max_part_bytes.min(total_room);
        // Read one byte past the room: the size the archive declares can lie.
        let mut data = Vec::with_capacity(file.size().min(room) as usize);
        file.take(room + 1).read_to_end(&mut data)?;
        if data.len() as u64 > room {
            let limit = if total_room < self.limits.max_part_bytes {
                self.limits.max_total_bytes
            } else {
                self.limits.max_part_bytes
            };
            return Err(Error::TooLarge {
                part: name.to_string(),
                limit,
                unit: "bytes",
            });
        }
        *total += data.len() as u64;
        Ok(Some(data))
    }

    /// A part as text: UTF-8 (a BOM is dropped) or UTF-16 with a BOM. One with
    /// more than 20 million tags is too large to parse.
    pub fn text(&self, name: &str) -> Result<Option<String>, Error> {
        let Some(bytes) = self.bytes(name)? else {
            return Ok(None);
        };
        let part = normalize(name);
        let text = decode_text(&bytes).ok_or_else(|| Error::Xml {
            part: part.to_string(),
            reason: "not UTF-8 or UTF-16 text".into(),
        })?;
        if text.bytes().filter(|&b| b == b'<').count() > MAX_NODES as usize {
            return Err(Error::TooLarge {
                part: part.to_string(),
                limit: MAX_NODES.into(),
                unit: "tags",
            });
        }
        Ok(Some(text))
    }

    /// Like [`Package::text`], but a missing part is an error.
    pub fn required_text(&self, name: &str) -> Result<String, Error> {
        self.text(name)?
            .ok_or_else(|| Error::MissingPart(normalize(name).to_string()))
    }

    /// The content type of a part: its override, else its extension's default.
    pub fn content_type(&self, name: &str) -> Option<&str> {
        let name = normalize(name).to_ascii_lowercase();
        if let Some(t) = self.overrides.get(&name) {
            return Some(t);
        }
        let ext = name.rsplit_once('.')?.1;
        self.defaults.get(ext).map(String::as_str)
    }

    /// The relationships of `part` (`""` for the package's own `_rels/.rels`).
    /// A part without a `.rels` part has none.
    pub fn relationships(&self, part: &str) -> Result<Vec<Relationship>, Error> {
        let part = normalize(part);
        let rels_name = rels_part_name(part);
        let Some(xml) = self.text(&rels_name)? else {
            return Ok(Vec::new());
        };
        let doc = parse_xml(&rels_name, &xml)?;
        let base = part.rsplit_once('/').map_or("", |(dir, _)| dir);
        Ok(doc
            .root_element()
            .children()
            .filter(|n| n.tag_name().name() == "Relationship")
            .filter_map(|n| {
                let raw = n.attribute("Target")?;
                let external = n
                    .attribute("TargetMode")
                    .is_some_and(|m| m.eq_ignore_ascii_case("External"));
                Some(Relationship {
                    id: n.attribute("Id")?.to_string(),
                    rel_type: n.attribute("Type")?.to_string(),
                    target: if external {
                        raw.to_string()
                    } else {
                        resolve_target(base, raw)
                    },
                    external,
                })
            })
            .collect())
    }

    /// The first relationship of `part` with type `rel_type`.
    pub fn related(&self, part: &str, rel_type: &str) -> Result<Option<Relationship>, Error> {
        Ok(self
            .relationships(part)?
            .into_iter()
            .find(|r| r.rel_type == rel_type))
    }

    /// The main part (`officeDocument` relationship of the package):
    /// `word/document.xml`, `xl/workbook.xml` or `ppt/presentation.xml`.
    pub fn main_part(&self) -> Result<String, Error> {
        self.related("", rel_type::OFFICE_DOCUMENT)?
            .map(|r| r.target)
            .ok_or_else(|| Error::MissingPart("officeDocument relationship".into()))
    }
}

/// Tags in one part, and nodes (elements and texts) they make: some 5 million
/// cells, or 1.5 GB parsed. The tags are counted first, as roxmltree makes
/// room for all of them before it checks its own limit: 30 million in a 120 KB
/// file took 2.2 GB.
const MAX_NODES: u32 = 20_000_000;

/// Parse a part's XML (DTDs and more than 20 million nodes refused), mapping
/// errors to [`Error::Xml`].
pub fn parse_xml<'a>(part: &str, xml: &'a str) -> Result<roxmltree::Document<'a>, Error> {
    roxmltree::Document::parse_with_options(
        xml,
        roxmltree::ParsingOptions {
            allow_dtd: false,
            nodes_limit: MAX_NODES,
            ..Default::default()
        },
    )
    .map_err(|e| Error::Xml {
        part: part.to_string(),
        reason: e.to_string(),
    })
}

fn normalize(name: &str) -> &str {
    name.trim_start_matches('/')
}

fn rels_part_name(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None if part.is_empty() => "_rels/.rels".to_string(),
        None => format!("_rels/{part}.rels"),
    }
}

/// Resolve a relationship target against the source part's directory:
/// absolute targets start at the package root; `..` and `.` segments fold;
/// a fragment or query is dropped.
pub fn resolve_target(base_dir: &str, target: &str) -> String {
    let target = target.split(['#', '?']).next().unwrap_or(target);
    let mut segments: Vec<&str> = if target.starts_with('/') {
        Vec::new()
    } else {
        base_dir.split('/').filter(|s| !s.is_empty()).collect()
    };
    for segment in target.split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            s => segments.push(s),
        }
    }
    segments.join("/")
}

fn decode_text(bytes: &[u8]) -> Option<String> {
    if let Some(rest) = bytes.strip_prefix(&[0xEF, 0xBB, 0xBF]) {
        return String::from_utf8(rest.to_vec()).ok();
    }
    let utf16 = |rest: &[u8], le: bool| {
        let units: Vec<u16> = rest
            .chunks_exact(2)
            .map(|c| {
                if le {
                    u16::from_le_bytes([c[0], c[1]])
                } else {
                    u16::from_be_bytes([c[0], c[1]])
                }
            })
            .collect();
        String::from_utf16(&units).ok()
    };
    if let Some(rest) = bytes.strip_prefix(&[0xFF, 0xFE]) {
        return utf16(rest, true);
    }
    if let Some(rest) = bytes.strip_prefix(&[0xFE, 0xFF]) {
        return utf16(rest, false);
    }
    String::from_utf8(bytes.to_vec()).ok()
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    fn package(parts: &[(&str, &[u8])]) -> Vec<u8> {
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, data) in parts {
            zip.start_file(*name, zip::write::SimpleFileOptions::default())
                .unwrap();
            zip.write_all(data).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }

    const CONTENT_TYPES: &[u8] = br#"<?xml version="1.0"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
</Types>"#;

    const ROOT_RELS: &[u8] = br#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;

    const WORKBOOK_RELS: &[u8] = br#"<?xml version="1.0"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../xl/theme/./theme1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/a" TargetMode="External"/>
</Relationships>"#;

    fn xlsx() -> Package<Cursor<Vec<u8>>> {
        let bytes = package(&[
            ("[Content_Types].xml", CONTENT_TYPES),
            ("_rels/.rels", ROOT_RELS),
            ("xl/workbook.xml", b"<workbook/>"),
            ("xl/_rels/workbook.xml.rels", WORKBOOK_RELS),
            ("xl/worksheets/sheet1.xml", b"\xEF\xBB\xBF<worksheet/>"),
            ("xl/media/image1.png", b"png"),
        ]);
        Package::from_bytes(bytes, Limits::default()).unwrap()
    }

    #[test]
    fn finds_the_main_part_and_its_relationships() {
        let p = xlsx();
        assert_eq!(p.main_part().unwrap(), "xl/workbook.xml");
        let rels = p.relationships("/xl/workbook.xml").unwrap();
        assert_eq!(rels[0].target, "xl/worksheets/sheet1.xml");
        assert_eq!(rels[1].target, "xl/theme/theme1.xml");
        assert!(rels[2].external);
        assert_eq!(rels[2].target, "https://example.com/a");
        let theme = p.related("xl/workbook.xml", rel_type::THEME).unwrap();
        assert_eq!(theme.unwrap().id, "rId2");
        assert!(
            p.relationships("xl/worksheets/sheet1.xml")
                .unwrap()
                .is_empty()
        );
    }

    #[test]
    fn reads_parts_case_insensitively_and_drops_the_bom() {
        let p = xlsx();
        assert_eq!(
            p.text("/XL/Worksheets/Sheet1.xml").unwrap().unwrap(),
            "<worksheet/>"
        );
        assert!(p.text("xl/missing.xml").unwrap().is_none());
        assert!(matches!(
            p.required_text("xl/missing.xml"),
            Err(Error::MissingPart(_))
        ));
    }

    #[test]
    fn content_types_prefer_overrides() {
        let p = xlsx();
        assert!(
            p.content_type("/xl/workbook.xml")
                .unwrap()
                .contains("sheet.main")
        );
        assert_eq!(
            p.content_type("xl/worksheets/sheet1.xml"),
            Some("application/xml")
        );
        assert_eq!(p.content_type("xl/media/image1.png"), Some("image/png"));
        assert_eq!(p.content_type("xl/media/x.bin"), None);
    }

    #[test]
    fn oversized_parts_fail_instead_of_allocating() {
        let big = vec![b'a'; 4096];
        let bytes = package(&[("a.xml", &big), ("b.xml", &big)]);
        let per_part = Limits {
            max_part_bytes: 1024,
            max_total_bytes: 1 << 20,
        };
        let p = Package::from_bytes(bytes.clone(), per_part).unwrap();
        assert!(matches!(
            p.bytes("a.xml"),
            Err(Error::TooLarge { limit: 1024, .. })
        ));
        let total = Limits {
            max_part_bytes: 8192,
            max_total_bytes: 6000,
        };
        let p = Package::from_bytes(bytes, total).unwrap();
        assert!(p.bytes("a.xml").unwrap().is_some());
        assert!(matches!(
            p.bytes("b.xml"),
            Err(Error::TooLarge { limit: 6000, .. })
        ));
    }

    #[test]
    fn a_part_of_nothing_but_tags_is_refused() {
        let read = |tags: usize| {
            let xml = "<".repeat(tags);
            let zip = package(&[("[Content_Types].xml", b"<Types/>"), ("p", xml.as_bytes())]);
            let pkg = Package::from_bytes(zip, Limits::default()).unwrap();
            pkg.text("p")
        };
        assert!(read(1000).is_ok());
        assert!(matches!(
            read(MAX_NODES as usize + 1),
            Err(Error::TooLarge { unit: "tags", .. })
        ));
    }

    #[test]
    fn rejects_non_zip_input() {
        assert!(matches!(
            Package::from_bytes(b"not a zip".to_vec(), Limits::default()),
            Err(Error::Zip(_))
        ));
    }

    #[test]
    fn resolves_targets() {
        assert_eq!(
            resolve_target("ppt/slides", "../slideLayouts/slideLayout1.xml"),
            "ppt/slideLayouts/slideLayout1.xml"
        );
        assert_eq!(
            resolve_target("ppt/slides", "/ppt/media/a.png"),
            "ppt/media/a.png"
        );
        assert_eq!(resolve_target("", "word/document.xml"), "word/document.xml");
        assert_eq!(
            resolve_target("word", "media/a.png#frag"),
            "word/media/a.png"
        );
    }
}
