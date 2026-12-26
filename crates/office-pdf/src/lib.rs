//! Um ponto de entrada para os três formatos: [`detect`] identifica o pacote
//! e [`convert`] chama o conversor dele. DOCX vai para o docxide-pdf
//! (`crates/docx-pdf`, git subtree do upstream), XLSX para o `xlsx-pdf` e PPTX
//! para o `pptx-pdf`.
//!
//! As fontes vêm de `OFFICE_PDF_FONTS` e `OFFICE_PDF_NO_FONT_CACHE` nos três
//! formatos (para o DOCX, passadas ao docxide como `font_dirs`/`font_cache`).

use std::fmt;
use std::io::Cursor;
use std::panic::{AssertUnwindSafe, catch_unwind};

pub use docxide_pdf;
pub use pptx_pdf;
pub use xlsx_pdf;

/// O formato de um pacote OOXML.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Format {
    Docx,
    Xlsx,
    Pptx,
}

#[derive(Debug)]
pub enum Error {
    /// Não é um pacote OOXML legível.
    Package(opc::Error),
    /// Um pacote, mas nem documento, nem pasta de trabalho, nem apresentação.
    UnknownFormat,
    Docx(docxide_pdf::Error),
    Xlsx(xlsx_pdf::Error),
    Pptx(pptx_pdf::Error),
    /// Um bug: o conversor do DOCX entrou em pânico com esta mensagem (os do
    /// XLSX e do PPTX devolvem [`xlsx_pdf::Error::Panic`] e
    /// [`pptx_pdf::Error::Panic`]).
    Panic(String),
}

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Error::Package(e) => e.fmt(f),
            Error::UnknownFormat => f.write_str("not a DOCX, XLSX or PPTX package"),
            Error::Docx(e) => e.fmt(f),
            Error::Xlsx(e) => e.fmt(f),
            Error::Pptx(e) => e.fmt(f),
            Error::Panic(m) => write!(f, "the converter failed: {m}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<opc::Error> for Error {
    fn from(e: opc::Error) -> Self {
        Self::Package(e)
    }
}

impl From<docxide_pdf::Error> for Error {
    fn from(e: docxide_pdf::Error) -> Self {
        Self::Docx(e)
    }
}

impl From<xlsx_pdf::Error> for Error {
    fn from(e: xlsx_pdf::Error) -> Self {
        Self::Xlsx(e)
    }
}

impl From<pptx_pdf::Error> for Error {
    fn from(e: pptx_pdf::Error) -> Self {
        Self::Pptx(e)
    }
}

/// O formato pelo content type da parte principal (macros e modelos
/// incluídos) ou, sem ela (OOXML Strict usa outro tipo de relacionamento),
/// pelo nome da parte principal.
pub fn detect(bytes: &[u8]) -> Result<Format, Error> {
    let package = opc::Package::open(Cursor::new(bytes), opc::Limits::default())?;
    let by_type = package
        .main_part()
        .ok()
        .and_then(|part| package.content_type(&part).and_then(format_of_content_type));
    if let Some(format) = by_type {
        return Ok(format);
    }
    let names = package.part_names();
    let has = |part: &str| names.iter().any(|n| n.eq_ignore_ascii_case(part));
    [
        ("word/document.xml", Format::Docx),
        ("xl/workbook.xml", Format::Xlsx),
        ("ppt/presentation.xml", Format::Pptx),
    ]
    .into_iter()
    .find_map(|(part, format)| has(part).then_some(format))
    .ok_or(Error::UnknownFormat)
}

fn format_of_content_type(content_type: &str) -> Option<Format> {
    let ct = content_type.to_ascii_lowercase();
    if ct.contains("wordprocessingml") || ct.contains("ms-word") {
        Some(Format::Docx)
    } else if ct.contains("spreadsheetml") || ct.contains("ms-excel") {
        Some(Format::Xlsx)
    } else if ct.contains("presentationml") || ct.contains("ms-powerpoint") {
        Some(Format::Pptx)
    } else {
        None
    }
}

/// Converte um DOCX, XLSX ou PPTX com as opções padrão de cada conversor
/// (as do export online do Office); a planilha sai impressa na hora local
/// (`&D`/`&T`, `HOJE()` e os períodos de data da formatação condicional).
/// Para opções próprias, chame [`docxide_pdf::convert`],
/// [`xlsx_pdf::convert`] ou [`pptx_pdf::convert`] diretamente.
pub fn convert(bytes: Vec<u8>) -> Result<Vec<u8>, Error> {
    match detect(&bytes)? {
        Format::Docx => {
            let fonts = office_fonts::FontSetup::from_env();
            let options = docxide_pdf::ConvertOptions::new()
                .font_dirs(fonts.dirs)
                .font_cache(fonts.cache);
            // O docxide não captura pânicos: a entrada malformada não pode
            // derrubar o processo.
            let result = catch_unwind(AssertUnwindSafe(|| docxide_pdf::convert(&bytes, &options)))
                .map_err(|payload| {
                    let message = payload
                        .downcast_ref::<&str>()
                        .map(|s| s.to_string())
                        .or_else(|| payload.downcast_ref::<String>().cloned())
                        .unwrap_or_default();
                    Error::Panic(message)
                })?;
            Ok(result?.pdf)
        }
        Format::Xlsx => {
            let options = xlsx_pdf::Options {
                now: Some(local_serial()),
                ..Default::default()
            };
            Ok(xlsx_pdf::convert(bytes, &options)?)
        }
        Format::Pptx => Ok(pptx_pdf::convert(bytes, &pptx_pdf::Options::default())?),
    }
}

/// A hora local como data serial do Excel (sistema de 1900).
fn local_serial() -> f64 {
    use chrono::{Local, NaiveDate, Timelike};
    let now = Local::now().naive_local();
    let epoch = NaiveDate::from_ymd_opt(1899, 12, 30).unwrap_or_default();
    let days = (now.date() - epoch).num_days() as f64;
    days + f64::from(now.num_seconds_from_midnight()) / 86_400.0
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;

    fn package(parts: &[(&str, &str)]) -> Vec<u8> {
        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        for (name, xml) in parts {
            zip.start_file(*name, zip::write::SimpleFileOptions::default())
                .unwrap();
            zip.write_all(xml.as_bytes()).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }

    fn with_main(part: &str, content_type: &str) -> Vec<u8> {
        let types = format!(
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/{part}" ContentType="{content_type}"/></Types>"#
        );
        let rels = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="r1" Type="{}" Target="{part}"/></Relationships>"#,
            opc::rel_type::OFFICE_DOCUMENT
        );
        package(&[
            ("[Content_Types].xml", &types),
            ("_rels/.rels", &rels),
            (part, "<x/>"),
        ])
    }

    #[test]
    fn detects_by_main_part_content_type() {
        let cases = [
            (
                "word/document.xml",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
                Format::Docx,
            ),
            (
                "word/document.xml",
                "application/vnd.ms-word.document.macroEnabled.main+xml",
                Format::Docx,
            ),
            (
                "xl/workbook.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                Format::Xlsx,
            ),
            (
                "xl/workbook.xml",
                "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                Format::Xlsx,
            ),
            (
                "ppt/presentation.xml",
                "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                Format::Pptx,
            ),
        ];
        for (part, ct, format) in cases {
            assert_eq!(detect(&with_main(part, ct)).unwrap(), format, "{ct}");
        }
    }

    #[test]
    fn falls_back_to_the_main_part_name() {
        let strict = package(&[
            ("[Content_Types].xml", "<Types/>"),
            ("xl/workbook.xml", "<x/>"),
        ]);
        assert_eq!(detect(&strict).unwrap(), Format::Xlsx);
    }

    #[test]
    fn rejects_what_is_not_an_office_package() {
        assert!(matches!(detect(b"not a zip"), Err(Error::Package(_))));
        let other = package(&[("[Content_Types].xml", "<Types/>"), ("a.txt", "x")]);
        assert!(matches!(detect(&other), Err(Error::UnknownFormat)));
        // Detectado como PPTX, mas sem apresentação legível.
        let pptx = with_main(
            "ppt/presentation.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        );
        assert!(matches!(
            convert(pptx),
            Err(Error::Pptx(pptx_pdf::Error::Read(_)))
        ));
    }
}
