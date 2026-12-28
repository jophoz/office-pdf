//! The converter's boundary: what [`crate::convert`] returns when a
//! presentation cannot be drawn. Panics are caught, and the drawing stops at
//! a page count and a deadline. The deadline is cooperative (checked before
//! each shape) and does not cover reading, which the `opc` size limits bound.

pub const DEFAULT_MAX_PAGES: usize = 10_000;

#[derive(Debug)]
pub enum Error {
    /// The file is not a readable presentation.
    Read(pptx::Error),
    /// The presentation shows more slides than allowed.
    TooManySlides(usize),
    /// Drawing took longer than allowed.
    Timeout,
    /// A bug: the converter panicked with this message.
    Panic(String),
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Error::Read(e) => e.fmt(f),
            Error::TooManySlides(n) => write!(f, "the presentation shows more than {n} slides"),
            Error::Timeout => write!(f, "the conversion took too long"),
            Error::Panic(m) => write!(f, "the converter failed: {m}"),
        }
    }
}

impl std::error::Error for Error {}

impl From<pptx::Error> for Error {
    fn from(e: pptx::Error) -> Self {
        Self::Read(e)
    }
}

/// Run `f`, turning a panic into [`Error::Panic`].
pub(crate) fn guard<T>(f: impl FnOnce() -> Result<T, Error>) -> Result<T, Error> {
    opc::guard::catch_panic(f).unwrap_or_else(|message| Err(Error::Panic(message)))
}
