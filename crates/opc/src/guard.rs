//! What keeps a bad file from taking the converters down: panics turned into
//! errors and a deadline.

use std::panic::{AssertUnwindSafe, catch_unwind};
use std::time::{Duration, Instant};

/// Run `f`; `Err` with the message when it panics.
pub fn catch_panic<T>(f: impl FnOnce() -> T) -> Result<T, String> {
    catch_unwind(AssertUnwindSafe(f)).map_err(|payload| {
        payload
            .downcast_ref::<&str>()
            .map(|s| s.to_string())
            .or_else(|| payload.downcast_ref::<String>().cloned())
            .unwrap_or_default()
    })
}

/// When a conversion must end. Cooperative: whoever draws asks
/// [`Deadline::expired`] as it goes.
pub struct Deadline(Option<Instant>);

impl Deadline {
    /// `timeout` from now; None never expires.
    pub fn new(timeout: Option<Duration>) -> Self {
        Self(timeout.and_then(|t| Instant::now().checked_add(t)))
    }

    pub fn expired(&self) -> bool {
        self.0.is_some_and(|end| Instant::now() >= end)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn panics_become_messages() {
        assert_eq!(catch_panic(|| 1), Ok(1));
        assert_eq!(catch_panic(|| panic!("boom")), Err::<(), _>("boom".into()));
        assert_eq!(
            catch_panic(|| panic!("boom {}", 1)),
            Err::<(), _>("boom 1".into())
        );
    }

    #[test]
    fn deadlines() {
        assert!(!Deadline::new(None).expired());
        assert!(!Deadline::new(Some(Duration::MAX)).expired());
        assert!(Deadline::new(Some(Duration::ZERO)).expired());
    }
}
