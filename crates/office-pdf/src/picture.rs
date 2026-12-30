//! Desenhos vetoriais soltos (SVG, EMF, WMF) num PDF de uma página, sem virar
//! pixels. O EMF e o WMF saem pelos desenhistas do `drawingml`, os mesmos das
//! figuras de um documento. O leitor de SVG de lá só cobre o que o Office
//! desenha sozinho (sem texto, gradientes nem transparência: um documento traz
//! um PNG reserva), então o SVG solto passa pela `svg2pdf`.

use std::fmt;
use std::sync::{Arc, OnceLock};

use drawingml::image_embed::{ImageEmbedder, draw_image};
use drawingml::metafile;
use drawingml::picture::Picture;
use pdf_out::canvas::Content;
use pdf_out::document::{DocumentWriter, Metadata, PageResources};
use svg2pdf::usvg;

/// Etiquetas e profundidade aceitas num SVG: a leitura é recursiva.
const MAX_TAGS: usize = 1_000_000;
const MAX_DEPTH: usize = 256;

/// Pilha da thread de leitura e desenho do SVG.
const STACK: usize = 256 << 20;

/// Pontos por pixel do CSS (96 por polegada).
const PT_PER_PX: f32 = 72.0 / 96.0;

/// Lado aceito para a página, em pontos (o PDF vai até 14400).
const PAGE_SIDE: std::ops::RangeInclusive<f32> = 1.0..=14_400.0;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Kind {
    Svg,
    Emf,
    Wmf,
}

#[derive(Debug)]
pub enum Error {
    /// Não é um SVG, EMF ou WMF que se possa ler.
    Unreadable,
    /// O tamanho pedido para a página não serve.
    PageSize,
    /// Um bug: a leitura ou o desenho entrou em pânico com esta mensagem.
    Panic(String),
}

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Error::Unreadable => f.write_str("not an SVG, EMF or WMF picture that can be read"),
            Error::PageSize => f.write_str("the page size is out of range"),
            Error::Panic(m) => write!(f, "drawing the picture failed: {m}"),
        }
    }
}

impl std::error::Error for Error {}

enum Source {
    Svg(Box<usvg::Tree>),
    Metafile(Box<Picture>),
}

/// Um desenho lido, pronto para virar página.
pub struct Drawing {
    source: Source,
    kind: Kind,
    size: (f32, f32),
    real_size: bool,
}

/// O formato pelo conteúdo, sem ler o arquivo inteiro.
pub fn detect(bytes: &[u8]) -> Option<Kind> {
    if metafile::emf::is_emf(bytes) {
        Some(Kind::Emf)
    } else if metafile::wmf::is_wmf(bytes) {
        Some(Kind::Wmf)
    } else {
        metafile::svg::looks_like_svg(bytes).then_some(Kind::Svg)
    }
}

impl Drawing {
    pub fn read(bytes: Vec<u8>) -> Result<Self, Error> {
        let kind = detect(&bytes).ok_or(Error::Unreadable)?;
        let read = move || match kind {
            Kind::Svg => read_svg(&bytes),
            Kind::Emf | Kind::Wmf => read_metafile(bytes, kind),
        };
        on_big_stack(read)?.ok_or(Error::Unreadable)
    }

    pub fn kind(&self) -> Kind {
        self.kind
    }

    /// Largura e altura, em pontos.
    pub fn size(&self) -> (f32, f32) {
        self.size
    }

    /// Se o arquivo diz o tamanho em medida física (os metafiles; um SVG em
    /// mm, cm, pol, pt ou pc). O de um SVG em pixels é só uma proporção.
    pub fn has_real_size(&self) -> bool {
        self.real_size
    }

    /// Um PDF de uma página de `page` pontos (largura, altura), que o desenho
    /// preenche; mantenha a proporção de [`Self::size`].
    pub fn into_pdf(self, page: (f32, f32)) -> Result<Vec<u8>, Error> {
        if ![page.0, page.1].iter().all(|v| PAGE_SIDE.contains(v)) {
            return Err(Error::PageSize);
        }
        on_big_stack(move || match self.source {
            Source::Svg(tree) => svg_pdf(&tree, page),
            Source::Metafile(picture) => metafile_pdf(&picture, page),
        })?
        .ok_or(Error::Unreadable)
    }
}

/// Roda `f` numa thread com a pilha que a recursão do SVG pede.
fn on_big_stack<T: Send + 'static>(f: impl FnOnce() -> T + Send + 'static) -> Result<T, Error> {
    let caught = std::thread::Builder::new()
        .stack_size(STACK)
        .spawn(move || opc::guard::catch_panic(f))
        .map_err(|e| Error::Panic(e.to_string()))?
        .join();
    caught
        .unwrap_or_else(|_| Err(String::new()))
        .map_err(Error::Panic)
}

fn read_metafile(bytes: Vec<u8>, kind: Kind) -> Option<Drawing> {
    let stated = metafile::stated_size(&bytes);
    let picture = Picture::from_bytes(bytes)?;
    let px = |v: u32| v as f32 * PT_PER_PX;
    Some(Drawing {
        kind,
        size: stated.unwrap_or((px(picture.pixel_width), px(picture.pixel_height))),
        real_size: stated.is_some(),
        source: Source::Metafile(Box::new(picture)),
    })
}

fn metafile_pdf(picture: &Picture, page: (f32, f32)) -> Option<Vec<u8>> {
    let fonts = office_fonts::FontIndex::for_setup(&office_fonts::FontSetup::from_env());
    let mut doc = DocumentWriter::new();
    let mut images = ImageEmbedder::new(None).with_fonts(fonts);
    let name = doc.with_parts(|pdf, alloc| images.embed(pdf, alloc, picture, page));
    if !doc.with_parts(|pdf, _| images.flush(pdf, &|| false)) {
        return None;
    }
    let mut content = Content::new();
    draw_image(&mut content, &name, [0.0, 0.0, page.0, page.1]);
    let resources = PageResources {
        xobjects: images.xobjects().to_vec(),
        ..Default::default()
    };
    doc.add_page([page.0, page.1], content, &resources);
    Some(doc.finish(&Metadata::default()))
}

fn read_svg(bytes: &[u8]) -> Option<Drawing> {
    let text = std::str::from_utf8(bytes).ok()?;
    if drawingml::xml::too_complex(text, MAX_TAGS, MAX_DEPTH) {
        return None;
    }
    let mut options = usvg::Options {
        fontdb: fonts(),
        ..Default::default()
    };
    // Um SVG de fora não lê outros arquivos do computador: só as imagens que
    // traz dentro dele (`data:`).
    options.image_href_resolver.resolve_string = Box::new(|_, _| None);
    let tree = usvg::Tree::from_str(text, &options)
        .inspect_err(|e| log::warn!("SVG: {e}"))
        .ok()?;
    let size = tree.size();
    Some(Drawing {
        kind: Kind::Svg,
        size: (size.width() * PT_PER_PX, size.height() * PT_PER_PX),
        real_size: states_physical_size(text),
        source: Source::Svg(Box::new(tree)),
    })
}

/// Se o `width` e o `height` da raiz vêm em unidade física.
fn states_physical_size(svg: &str) -> bool {
    let options = roxmltree::ParsingOptions {
        allow_dtd: true,
        ..Default::default()
    };
    let Ok(doc) = roxmltree::Document::parse_with_options(svg, options) else {
        return false;
    };
    let physical = |name| {
        doc.root_element().attribute(name).is_some_and(|v| {
            let v = v.trim().to_ascii_lowercase();
            ["mm", "cm", "in", "pt", "pc"]
                .iter()
                .any(|unit| v.ends_with(unit))
        })
    };
    physical("width") && physical("height")
}

/// As fontes do computador, lidas uma vez.
fn fonts() -> Arc<usvg::fontdb::Database> {
    static FONTS: OnceLock<Arc<usvg::fontdb::Database>> = OnceLock::new();
    FONTS
        .get_or_init(|| {
            let mut db = usvg::fontdb::Database::new();
            db.load_system_fonts();
            for dir in office_fonts::FontSetup::from_env().dirs {
                db.load_fonts_dir(dir);
            }
            Arc::new(db)
        })
        .clone()
}

/// O desenho entra como um objeto de 1 × 1, esticado até a página. A página
/// que a própria svg2pdf monta não leva a escala aos gradientes e padrões.
fn svg_pdf(tree: &usvg::Tree, page: (f32, f32)) -> Option<Vec<u8>> {
    use svg_pdf_writer::{Content, Finish, Name, Pdf, Rect, Ref};

    let (chunk, drawing) = svg2pdf::to_chunk(tree, svg2pdf::ConversionOptions::default())
        .inspect_err(|e| log::warn!("SVG: {e}"))
        .ok()?;
    let mut next = Ref::new(chunk.refs().map(Ref::get).max()?.checked_add(1)?);
    let [catalog, pages, page_ref, contents] = [(); 4].map(|()| next.bump());

    let mut pdf = Pdf::new();
    pdf.catalog(catalog).pages(pages);
    pdf.pages(pages).count(1).kids([page_ref]);
    let mut p = pdf.page(page_ref);
    p.parent(pages)
        .media_box(Rect::new(0.0, 0.0, page.0, page.1))
        .contents(contents);
    p.group()
        .transparency()
        .isolated(true)
        .color_space()
        .device_rgb();
    p.resources().x_objects().pair(Name(b"Im1"), drawing);
    p.finish();
    let mut content = Content::new();
    content.transform([page.0, 0.0, 0.0, page.1, 0.0, 0.0]);
    content.x_object(Name(b"Im1"));
    pdf.stream(contents, &content.finish());
    pdf.extend(&chunk);
    Some(pdf.finish())
}

#[cfg(test)]
mod tests {
    use super::*;

    const SVG: &str = r##"<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd">
<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="50mm" height="25mm" viewBox="0 0 100 50">
<defs><linearGradient id="g"><stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/></linearGradient></defs>
<rect width="100" height="50" fill="url(#g)" opacity="0.5"/><text x="5" y="30" font-family="Arial" font-size="12">Olá</text></svg>"##;

    fn close(a: (f32, f32), b: (f32, f32)) -> bool {
        (a.0 - b.0).abs() < 0.05 && (a.1 - b.1).abs() < 0.05
    }

    /// Um WMF de 4000 × 3000 a 1000 por polegada, com um retângulo.
    fn wmf() -> Vec<u8> {
        let words: [u16; 30] = [
            0xCDD7, 0x9AC6, 0, 0, 0, 4000, 3000, 1000, 0, 0, 0, 1, 9, 0x300, 0, 0, 0, 7, 0, 0, 7,
            0, 0x041B, 1300, 1800, 200, 200, 3, 0, 0,
        ];
        words.iter().flat_map(|w| w.to_le_bytes()).collect()
    }

    #[test]
    fn an_svg_with_text_gradient_and_opacity_becomes_a_page() {
        let drawing = Drawing::read(SVG.into()).unwrap();
        assert_eq!(drawing.kind(), Kind::Svg);
        assert!(drawing.has_real_size());
        assert!(
            close(drawing.size(), (141.73, 70.87)),
            "{:?}",
            drawing.size()
        );
        let pdf = drawing.into_pdf((283.46, 141.73)).unwrap();
        assert!(pdf.starts_with(b"%PDF-"));
        let text = String::from_utf8_lossy(&pdf);
        assert!(text.contains("/MediaBox [0 0 283.4"), "the page asked for");
        assert!(text.contains("/Font"), "the text stays text");
    }

    /// A escala da página vai no conteúdo, e o objeto do desenho (com os
    /// gradientes nas medidas dele) é o mesmo em qualquer tamanho.
    #[test]
    fn the_page_scale_reaches_the_gradients() {
        let matrices = |page| {
            let pdf = Drawing::read(SVG.into()).unwrap().into_pdf(page).unwrap();
            let text = String::from_utf8_lossy(&pdf).into_owned();
            assert!(text.contains(&format!("{} 0 0 {} 0 0 cm", page.0, page.1)));
            let of = |line: &&str| line.contains("/Matrix");
            text.lines()
                .filter(of)
                .map(str::to_owned)
                .collect::<Vec<_>>()
        };
        let small = matrices((100.0, 50.0));
        assert!(small.len() >= 2, "{small:?}");
        assert_eq!(small, matrices((800.0, 400.0)));
    }

    #[test]
    fn a_size_in_pixels_is_only_a_proportion() {
        let svg = br#"<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48"><rect width="9" height="9"/></svg>"#;
        let drawing = Drawing::read(svg.to_vec()).unwrap();
        assert!(!drawing.has_real_size());
        assert!(close(drawing.size(), (72.0, 36.0)));
    }

    #[test]
    fn a_wmf_takes_the_size_it_states() {
        let drawing = Drawing::read(wmf()).unwrap();
        assert_eq!(drawing.kind(), Kind::Wmf);
        assert!(drawing.has_real_size());
        assert!(
            close(drawing.size(), (288.0, 216.0)),
            "{:?}",
            drawing.size()
        );
        let size = drawing.size();
        assert!(drawing.into_pdf(size).unwrap().starts_with(b"%PDF-"));
    }

    #[test]
    fn an_svg_reads_no_other_file() {
        let dir = std::env::temp_dir().join(format!("office-pdf-svg-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let png = dir.join("segredo.png");
        // A menor imagem PNG válida que o leitor aceitaria.
        image::RgbImage::new(4, 4).save(&png).unwrap();
        let svg = format!(
            r#"<svg xmlns="http://www.w3.org/2000/svg" width="9" height="9"><image width="9" height="9" href="{}"/></svg>"#,
            png.display()
        );
        let pdf = Drawing::read(svg.into()).unwrap().into_pdf((9.0, 9.0));
        std::fs::remove_dir_all(&dir).unwrap();
        let pdf = pdf.unwrap();
        assert!(!String::from_utf8_lossy(&pdf).contains("/Subtype /Image"));
    }

    #[test]
    fn hostile_input_is_an_error_not_a_crash() {
        let deep = format!(
            r#"<svg xmlns="http://www.w3.org/2000/svg" width="9" height="9">{}{}</svg>"#,
            "<g>".repeat(100_000),
            "</g>".repeat(100_000)
        );
        let bombs: Vec<Vec<u8>> = vec![
            deep.into(),
            b"<svg".to_vec(),
            b"<html/>".to_vec(),
            b"PK\x03\x04".to_vec(),
            Vec::new(),
        ];
        for bytes in bombs {
            assert!(matches!(Drawing::read(bytes), Err(Error::Unreadable)));
        }
        let wmf = wmf();
        for end in 0..wmf.len() {
            if let Ok(drawing) = Drawing::read(wmf[..end].to_vec()) {
                let _ = drawing.into_pdf((100.0, 100.0));
            }
        }
        for page in [(0.0, 10.0), (f32::NAN, 10.0), (10.0, 1e9)] {
            let drawing = Drawing::read(wmf.clone()).unwrap();
            assert!(matches!(drawing.into_pdf(page), Err(Error::PageSize)));
        }
    }
}
