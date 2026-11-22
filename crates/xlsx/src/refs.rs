//! A1 references: cells (`B7`, `$B$7`), ranges (`A1:C3`, `A:A`, `3:5`) and
//! the areas of a defined name's formula (`'Q1 2025'!$A$1:$D$9,Sheet2!$1:$1`).
//!
//! Rows and columns are 0-based here; A1 is (0, 0).

/// Excel's grid: 1,048,576 rows by 16,384 columns (XFD).
pub const MAX_ROWS: u32 = 1 << 20;
pub const MAX_COLS: u32 = 1 << 14;

#[derive(Clone, Copy, Debug, PartialEq, Eq, PartialOrd, Ord, Hash)]
pub struct CellRef {
    pub row: u32,
    pub col: u32,
}

impl CellRef {
    pub fn new(row: u32, col: u32) -> Self {
        Self { row, col }
    }

    /// `B7`, with or without `$`; `None` outside the grid.
    pub fn parse(s: &str) -> Option<Self> {
        let s = s.trim();
        let (col, rest) = split_col(s)?;
        let row = parse_row(rest)?;
        Some(Self { row, col })
    }
}

/// An inclusive rectangle of cells, `first` top-left.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct CellRange {
    pub first: CellRef,
    pub last: CellRef,
}

impl CellRange {
    /// `A1:C3`, `C3:A1` (normalised), a single cell, whole columns (`A:B`)
    /// or whole rows (`3:5`).
    pub fn parse(s: &str) -> Option<Self> {
        let s = s.trim();
        let (a, b) = s.split_once(':').unwrap_or((s, s));
        let (a, b) = (a.trim(), b.trim());
        if let (Some(a), Some(b)) = (CellRef::parse(a), CellRef::parse(b)) {
            return Some(Self::spanning(a, b));
        }
        if let (Some((c1, "")), Some((c2, ""))) = (split_col(a), split_col(b)) {
            return Some(Self::spanning(
                CellRef::new(0, c1),
                CellRef::new(MAX_ROWS - 1, c2),
            ));
        }
        let (r1, r2) = (parse_row(a)?, parse_row(b)?);
        Some(Self::spanning(
            CellRef::new(r1, 0),
            CellRef::new(r2, MAX_COLS - 1),
        ))
    }

    fn spanning(a: CellRef, b: CellRef) -> Self {
        Self {
            first: CellRef::new(a.row.min(b.row), a.col.min(b.col)),
            last: CellRef::new(a.row.max(b.row), a.col.max(b.col)),
        }
    }

    pub fn contains(&self, at: CellRef) -> bool {
        (self.first.row..=self.last.row).contains(&at.row)
            && (self.first.col..=self.last.col).contains(&at.col)
    }

    /// Whether the range spans every column (`3:5`).
    pub fn whole_rows(&self) -> bool {
        self.first.col == 0 && self.last.col == MAX_COLS - 1
    }

    /// Whether the range spans every row (`A:B`).
    pub fn whole_cols(&self) -> bool {
        self.first.row == 0 && self.last.row == MAX_ROWS - 1
    }
}

/// The column letters at the start of `s` (after an optional `$`) and what
/// follows them.
fn split_col(s: &str) -> Option<(u32, &str)> {
    let s = s.strip_prefix('$').unwrap_or(s);
    let len = s.bytes().take_while(u8::is_ascii_alphabetic).count();
    if len == 0 || len > 3 {
        return None;
    }
    let col = s[..len].bytes().fold(0u32, |n, b| {
        n * 26 + u32::from(b.to_ascii_uppercase() - b'A' + 1)
    });
    (col <= MAX_COLS).then(|| (col - 1, &s[len..]))
}

fn parse_row(s: &str) -> Option<u32> {
    let s = s.strip_prefix('$').unwrap_or(s);
    if s.is_empty() || !s.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let row: u32 = s.parse().ok()?;
    (1..=MAX_ROWS).contains(&row).then(|| row - 1)
}

/// The areas of a defined name's formula, each with the sheet it names
/// (`None` when unqualified): `'It''s'!$A$1:$B$2,Plan2!$3:$3`. Areas that
/// are not plain references (`#REF!`, functions, constants) are skipped.
pub fn formula_areas(formula: &str) -> Vec<(Option<String>, CellRange)> {
    split_top_level(formula)
        .into_iter()
        .filter_map(|area| {
            let area = area.trim();
            let (sheet, range) = match area.rfind('!') {
                Some(i) => (Some(unquote_sheet(&area[..i])), &area[i + 1..]),
                None => (None, area),
            };
            Some((sheet, CellRange::parse(range)?))
        })
        .collect()
}

/// `formula` split at commas outside quoted sheet names and parentheses.
fn split_top_level(formula: &str) -> Vec<&str> {
    let mut parts = Vec::new();
    let (mut quoted, mut depth, mut start) = (false, 0u32, 0);
    for (i, ch) in formula.char_indices() {
        match ch {
            '\'' => quoted = !quoted,
            '(' if !quoted => depth += 1,
            ')' if !quoted => depth = depth.saturating_sub(1),
            ',' if !quoted && depth == 0 => {
                parts.push(&formula[start..i]);
                start = i + 1;
            }
            _ => {}
        }
    }
    parts.push(&formula[start..]);
    parts
}

fn unquote_sheet(s: &str) -> String {
    let s = s.trim();
    match s.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
        Some(inner) => inner.replace("''", "'"),
        None => s.to_string(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cells() {
        assert_eq!(CellRef::parse("A1"), Some(CellRef::new(0, 0)));
        assert_eq!(CellRef::parse("$b$7"), Some(CellRef::new(6, 1)));
        assert_eq!(
            CellRef::parse("XFD1048576"),
            Some(CellRef::new(MAX_ROWS - 1, MAX_COLS - 1))
        );
        for bad in [
            "", "A", "1", "A0", "XFE1", "A1048577", "AAAA1", "A1B", "A-1",
        ] {
            assert_eq!(CellRef::parse(bad), None, "{bad}");
        }
    }

    #[test]
    fn ranges() {
        let r = CellRange::parse("C3:A1").unwrap();
        assert_eq!((r.first, r.last), (CellRef::new(0, 0), CellRef::new(2, 2)));
        assert!(r.contains(CellRef::new(1, 1)) && !r.contains(CellRef::new(3, 0)));
        assert_eq!(CellRange::parse("B2").unwrap().last, CellRef::new(1, 1));
        let cols = CellRange::parse("$A:$B").unwrap();
        assert!(cols.whole_cols() && !cols.whole_rows());
        assert_eq!(cols.last.col, 1);
        let rows = CellRange::parse("$1:$3").unwrap();
        assert!(rows.whole_rows());
        assert_eq!(rows.last.row, 2);
        assert_eq!(CellRange::parse("A1:"), None);
    }

    #[test]
    fn defined_name_areas() {
        let areas = formula_areas("'It''s, ok'!$A$1:$B$2,Plan2!$3:$3,#REF!,$C$4");
        assert_eq!(areas.len(), 3);
        assert_eq!(areas[0].0.as_deref(), Some("It's, ok"));
        assert_eq!(areas[0].1.last, CellRef::new(1, 1));
        assert_eq!(areas[1].0.as_deref(), Some("Plan2"));
        assert!(areas[1].1.whole_rows());
        assert_eq!(areas[2], (None, CellRange::parse("C4").unwrap()));
        assert!(formula_areas("SUM(A1,B2)").is_empty());
    }
}
