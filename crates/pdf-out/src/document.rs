//! Assembling a PDF: pages with their resources, the page tree, the catalog
//! and the document metadata (Info dictionary and XMP), then object streams.
//!
//! The converters draw each page into a [`Content`], embed fonts and images
//! through [`DocumentWriter::with_parts`], and hand the page over with the
//! resource names it uses. Written here; the catalog, Info and XMP follow
//! docxide-pdf `src/pdf/assembly.rs` without the Word parts (tagging,
//! outlines, annotations).

use std::collections::BTreeMap;

use pdf_writer::{Date, Finish, Name, Pdf, Rect, Ref, TextStr};

use crate::canvas::Content;

const PRODUCER: &str = "office-pdf";

/// PDF's page size limits in points (ISO 32000-1, Annex C.2).
const MIN_PAGE_SIDE: f32 = 3.0;
const MAX_PAGE_SIDE: f32 = 14_400.0;

/// Document properties: the Info dictionary, XMP and the catalog `/Lang`.
#[derive(Clone, Debug, Default)]
pub struct Metadata {
    pub title: Option<String>,
    pub author: Option<String>,
    pub subject: Option<String>,
    pub keywords: Option<String>,
    /// The application that made the source (`Microsoft Excel`, …).
    pub creator: Option<String>,
    /// BCP 47 tag of the document's main language (`pt-BR`).
    pub lang: Option<String>,
    pub created: Option<Date>,
    pub modified: Option<Date>,
}

/// The resources a page's content names, besides the fill alphas the
/// [`Content`] tracks itself.
#[derive(Clone, Debug, Default)]
pub struct PageResources {
    pub fonts: Vec<(String, Ref)>,
    pub xobjects: Vec<(String, Ref)>,
    pub patterns: Vec<(String, Ref)>,
}

/// A PDF being written page by page.
pub struct DocumentWriter {
    pdf: Pdf,
    next_id: i32,
    catalog: Ref,
    page_tree: Ref,
    pages: Vec<Ref>,
    /// One `GSa{pct}` ExtGState per opacity, shared by every page.
    fill_alphas: BTreeMap<u8, Ref>,
}

impl Default for DocumentWriter {
    fn default() -> Self {
        Self::new()
    }
}

impl DocumentWriter {
    pub fn new() -> Self {
        let mut pdf = Pdf::new();
        pdf.set_version(1, 7);
        Self {
            pdf,
            next_id: 3,
            catalog: Ref::new(1),
            page_tree: Ref::new(2),
            pages: Vec::new(),
            fill_alphas: BTreeMap::new(),
        }
    }

    /// A fresh object reference.
    pub fn alloc(&mut self) -> Ref {
        let r = Ref::new(self.next_id);
        self.next_id += 1;
        r
    }

    /// Run `f` with the PDF and a reference allocator at once, for code that
    /// writes its own objects (`office_fonts::register_font`,
    /// `drawingml::ImageEmbedder`).
    pub fn with_parts<T>(&mut self, f: impl FnOnce(&mut Pdf, &mut dyn FnMut() -> Ref) -> T) -> T {
        let next_id = &mut self.next_id;
        let mut alloc = move || {
            let r = Ref::new(*next_id);
            *next_id += 1;
            r
        };
        f(&mut self.pdf, &mut alloc)
    }

    pub fn page_count(&self) -> usize {
        self.pages.len()
    }

    /// Append a page of `[width, height]` points drawn by `content`. The
    /// size is clamped to PDF's limits; a non-finite side becomes the minimum.
    pub fn add_page(
        &mut self,
        [width, height]: [f32; 2],
        content: Content,
        resources: &PageResources,
    ) {
        let page_ref = self.alloc();
        let content_ref = self.alloc();
        let alphas: Vec<(u8, Ref)> = content
            .fill_alphas()
            .iter()
            .map(|&pct| (pct, self.fill_alpha_state(pct)))
            .collect();

        let mut page = self.pdf.page(page_ref);
        page.media_box(Rect::new(0.0, 0.0, page_side(width), page_side(height)))
            .parent(self.page_tree)
            .contents(content_ref);
        let mut res = page.resources();
        write_pairs(&mut res.fonts(), &resources.fonts);
        if !resources.xobjects.is_empty() {
            write_pairs(&mut res.x_objects(), &resources.xobjects);
        }
        if !resources.patterns.is_empty() {
            write_pairs(&mut res.patterns(), &resources.patterns);
        }
        if !alphas.is_empty() {
            let mut states = res.ext_g_states();
            for (pct, gs) in alphas {
                states.pair(Name(format!("GSa{pct}").as_bytes()), gs);
            }
        }
        res.finish();
        page.finish();

        let bytes = content.finish();
        let compressed = miniz_oxide::deflate::compress_to_vec_zlib(&bytes, 6);
        self.pdf
            .stream(content_ref, &compressed)
            .filter(pdf_writer::Filter::FlateDecode);
        self.pages.push(page_ref);
    }

    fn fill_alpha_state(&mut self, pct: u8) -> Ref {
        if let Some(&r) = self.fill_alphas.get(&pct) {
            return r;
        }
        let r = self.alloc();
        self.pdf
            .ext_graphics(r)
            .non_stroking_alpha(f32::from(pct.min(100)) / 100.0);
        self.fill_alphas.insert(pct, r);
        r
    }

    /// Write the page tree, catalog and metadata, and return the file with
    /// its objects packed into object streams.
    pub fn finish(mut self, meta: &Metadata) -> Vec<u8> {
        self.pdf
            .pages(self.page_tree)
            .kids(self.pages.iter().copied())
            .count(self.pages.len() as i32);

        let metadata_ref = self.alloc();
        self.pdf.metadata(metadata_ref, xmp_packet(meta).as_bytes());

        let has_info = meta.title.is_some()
            || meta.author.is_some()
            || meta.subject.is_some()
            || meta.keywords.is_some()
            || meta.creator.is_some()
            || meta.created.is_some()
            || meta.modified.is_some();
        let info_ref = has_info.then(|| self.alloc());

        let mut catalog = self.pdf.catalog(self.catalog);
        catalog.pages(self.page_tree).metadata(metadata_ref);
        if let Some(lang) = meta.lang.as_deref().filter(|l| !l.is_empty()) {
            catalog.lang(TextStr(lang));
        }
        if meta.title.is_some() {
            catalog.viewer_preferences().display_doc_title(true);
        }
        catalog.finish();

        let mut info = match info_ref {
            Some(r) => self.pdf.document_info(r),
            None => {
                let r = self.alloc();
                self.pdf.document_info(r)
            }
        };
        if let Some(t) = &meta.title {
            info.title(TextStr(t));
        }
        if let Some(a) = &meta.author {
            info.author(TextStr(a));
        }
        if let Some(s) = &meta.subject {
            info.subject(TextStr(s));
        }
        if let Some(k) = &meta.keywords {
            info.keywords(TextStr(k));
        }
        if let Some(c) = &meta.creator {
            info.creator(TextStr(c));
        }
        if let Some(d) = meta.created {
            info.creation_date(d);
        }
        if let Some(d) = meta.modified {
            info.modified_date(d);
        }
        info.producer(TextStr(PRODUCER));
        info.finish();

        crate::objstm::pack(self.pdf.finish())
    }
}

fn page_side(side: f32) -> f32 {
    if side.is_finite() {
        side.clamp(MIN_PAGE_SIDE, MAX_PAGE_SIDE)
    } else {
        MIN_PAGE_SIDE
    }
}

fn write_pairs(dict: &mut pdf_writer::Dict<'_>, pairs: &[(String, Ref)]) {
    for (name, r) in pairs {
        dict.pair(Name(name.as_bytes()), *r);
    }
}

/// XMP packet for the catalog `/Metadata` stream (dc:title, dc:creator,
/// dc:language, pdf:Producer), as docxide-pdf writes it.
fn xmp_packet(meta: &Metadata) -> String {
    let esc = |s: &str| {
        s.replace('&', "&amp;")
            .replace('<', "&lt;")
            .replace('>', "&gt;")
            .replace('"', "&quot;")
    };
    let mut props = format!("<pdf:Producer>{PRODUCER}</pdf:Producer>");
    if let Some(lang) = meta.lang.as_deref().filter(|l| !l.is_empty()) {
        props += &format!(
            "<dc:language><rdf:Bag><rdf:li>{}</rdf:li></rdf:Bag></dc:language>",
            esc(lang)
        );
    }
    if let Some(t) = &meta.title {
        props += &format!(
            "<dc:title><rdf:Alt><rdf:li xml:lang=\"x-default\">{}</rdf:li></rdf:Alt></dc:title>",
            esc(t)
        );
    }
    if let Some(a) = &meta.author {
        props += &format!(
            "<dc:creator><rdf:Seq><rdf:li>{}</rdf:li></rdf:Seq></dc:creator>",
            esc(a)
        );
    }
    if let Some(c) = &meta.creator {
        props += &format!("<xmp:CreatorTool>{}</xmp:CreatorTool>", esc(c));
    }
    format!(
        "<?xpacket begin=\"\u{feff}\" id=\"W5M0MpCehiHzreSzNTczkc9d\"?>\
         <x:xmpmeta xmlns:x=\"adobe:ns:meta/\">\
         <rdf:RDF xmlns:rdf=\"http://www.w3.org/1999/02/22-rdf-syntax-ns#\">\
         <rdf:Description rdf:about=\"\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" \
         xmlns:pdf=\"http://ns.adobe.com/pdf/1.3/\" \
         xmlns:xmp=\"http://ns.adobe.com/xap/1.0/\">{props}</rdf:Description>\
         </rdf:RDF></x:xmpmeta><?xpacket end=\"w\"?>"
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    fn count(haystack: &[u8], needle: &[u8]) -> usize {
        haystack
            .windows(needle.len())
            .filter(|w| *w == needle)
            .count()
    }

    /// The object streams are compressed; unpack the file to search it.
    fn unpacked(pdf: &[u8]) -> Vec<u8> {
        let mut out = pdf.to_vec();
        let mut at = 0;
        while let Some(i) = pdf[at..].windows(7).position(|w| w == b"stream\n") {
            let start = at + i + 7;
            if let Ok(data) = miniz_oxide::inflate::decompress_to_vec_zlib(&pdf[start..]) {
                out.extend_from_slice(&data);
            }
            at = start;
        }
        out
    }

    #[test]
    fn writes_pages_with_their_resources() {
        let mut doc = DocumentWriter::new();
        let font = doc.alloc();
        let mut first = Content::new();
        first
            .set_fill_alpha(50)
            .rect(0.0, 0.0, 10.0, 10.0)
            .fill_nonzero();
        first.set_fill_alpha(50).set_fill_alpha(25);
        doc.add_page(
            [595.0, 842.0],
            first,
            &PageResources {
                fonts: vec![("F1".into(), font)],
                ..Default::default()
            },
        );
        let mut second = Content::new();
        second.set_fill_alpha(50);
        doc.add_page([842.0, f32::NAN], second, &PageResources::default());
        assert_eq!(doc.page_count(), 2);
        let pdf = unpacked(&doc.finish(&Metadata {
            title: Some("Relatório <Q3>".into()),
            lang: Some("pt-BR".into()),
            creator: Some("Microsoft Excel".into()),
            ..Default::default()
        }));
        assert_eq!(count(&pdf, b"/Type /Page\n"), 2);
        assert_eq!(count(&pdf, b"/Count 2"), 1);
        assert_eq!(count(&pdf, b"/MediaBox [0 0 595 842]"), 1);
        assert_eq!(count(&pdf, b"/MediaBox [0 0 842 3]"), 1);
        // One ExtGState per opacity, shared by the pages.
        assert_eq!(count(&pdf, b"/ca 0.5"), 1);
        assert_eq!(count(&pdf, b"/ca 0.25"), 1);
        // Named in both pages' resources (the other 3 are `gs` operators).
        assert_eq!(count(&pdf, b"/GSa50") - count(&pdf, b"/GSa50 gs"), 2);
        assert_eq!(count(&pdf, b"/GSa25") - count(&pdf, b"/GSa25 gs"), 1);
        assert_eq!(count(&pdf, b"/Lang (pt-BR)"), 1);
        assert_eq!(count(&pdf, b"/Producer (office-pdf)"), 1);
        assert_eq!(count(&pdf, b"/Creator (Microsoft Excel)"), 1);
        assert_eq!(
            count(&pdf, b"Relat\xc3\xb3rio &lt;Q3&gt;"),
            1,
            "XMP escapes"
        );
        assert_eq!(count(&pdf, b"/DisplayDocTitle true"), 1);
    }

    #[test]
    fn empty_document_is_still_a_pdf() {
        let pdf = DocumentWriter::new().finish(&Metadata::default());
        assert!(pdf.starts_with(b"%PDF-1.7"));
        let pdf = unpacked(&pdf);
        assert_eq!(count(&pdf, b"/Count 0"), 1);
        assert_eq!(count(&pdf, b"/Lang"), 0);
    }

    #[test]
    fn parts_share_the_allocator() {
        let mut doc = DocumentWriter::new();
        let a = doc.alloc();
        let b = doc.with_parts(|_, alloc| alloc());
        assert_eq!(b.get(), a.get() + 1);
        assert_eq!(doc.alloc().get(), b.get() + 1);
    }
}
