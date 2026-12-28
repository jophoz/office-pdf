//! The converter's boundary: what [`crate::convert`] returns when a
//! workbook cannot be printed. Panics are caught, and the drawing stops at
//! a page count and a deadline. The deadline is cooperative (checked
//! between print areas and pages) and does not cover parsing, which the
//! `opc` size limits bound.

pub const DEFAULT_MAX_PAGES: usize = 10_000;

#[derive(Debug)]
pub enum Error {
    /// The file is not a readable workbook.
    Read(xlsx::Error),
    /// The job would print more pages than allowed.
    TooManyPages(usize),
    /// Drawing took longer than allowed.
    Timeout,
    /// A bug: the converter panicked with this message.
    Panic(String),
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Error::Read(e) => e.fmt(f),
            Error::TooManyPages(n) => write!(f, "the workbook prints more than {n} pages"),
            Error::Timeout => write!(f, "the conversion took too long"),
            Error::Panic(m) => write!(f, "the converter failed: {m}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<xlsx::Error> for Error {
    fn from(e: xlsx::Error) -> Self {
        Self::Read(e)
    }
}

/// Run `f`, turning a panic into [`Error::Panic`].
pub(crate) fn guard<T>(f: impl FnOnce() -> Result<T, Error>) -> Result<T, Error> {
    opc::guard::catch_panic(f).unwrap_or_else(|message| Err(Error::Panic(message)))
}
