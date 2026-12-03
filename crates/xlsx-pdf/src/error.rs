//! The converter's boundary: what [`crate::convert`] returns when a
//! workbook cannot be printed. Panics are caught, and the drawing stops at
//! a page count and a deadline. The deadline is cooperative (checked
//! between print areas and pages) and does not cover parsing, which the
//! `opc` size limits bound.

use std::panic::{AssertUnwindSafe, catch_unwind};
use std::time::{Duration, Instant};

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

pub(crate) struct Deadline(Option<Instant>);

impl Deadline {
    pub fn new(timeout: Option<Duration>) -> Self {
        Self(timeout.and_then(|t| Instant::now().checked_add(t)))
    }

    pub fn check(&self) -> Result<(), Error> {
        match self.0 {
            Some(end) if Instant::now() >= end => Err(Error::Timeout),
            _ => Ok(()),
        }
    }
}

/// Run `f`, turning a panic into [`Error::Panic`].
pub(crate) fn guard<T>(f: impl FnOnce() -> Result<T, Error>) -> Result<T, Error> {
    catch_unwind(AssertUnwindSafe(f)).unwrap_or_else(|payload| {
        let message = payload
            .downcast_ref::<&str>()
            .map(|s| s.to_string())
            .or_else(|| payload.downcast_ref::<String>().cloned())
            .unwrap_or_default();
        Err(Error::Panic(message))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn panics_become_errors() {
        let r: Result<(), Error> = guard(|| panic!("boom {}", 1));
        assert!(matches!(r, Err(Error::Panic(m)) if m == "boom 1"));
    }

    #[test]
    fn deadlines() {
        assert!(Deadline::new(None).check().is_ok());
        assert!(matches!(
            Deadline::new(Some(Duration::ZERO)).check(),
            Err(Error::Timeout)
        ));
    }
}
