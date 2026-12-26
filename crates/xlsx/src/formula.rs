//! A formula evaluator for the formulas the converter has to work out
//! itself: those of conditional formatting rules (`expression`, the
//! operands of `cellIs`, thresholds). Cell values are never recomputed:
//! cells keep the results Excel cached.
//!
//! The formula text is the file's: English function names, `,` between
//! arguments, `.` for decimals, references in A1 style. A formula parses
//! once ([`Formula::parse`]) and evaluates at each cell ([`Formula::eval`]),
//! its relative references moved by the cell's offset from the formula's
//! origin. As in Excel's rules, it is worked out as an array formula:
//! operators apply element by element to ranges.
//!
//! What it does not know (an unknown function, an external reference)
//! fails to parse or evaluates to an error, which leaves a rule unapplied.

use std::cell::Cell;

use crate::numfmt::{self, Locale};
use crate::refs::{CellRange, CellRef, MAX_COLS, MAX_ROWS};
use crate::sheet::CellValue;

/// Excel's formula errors.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ErrorKind {
    Null,
    Div0,
    Value,
    Ref,
    Name,
    Num,
    NA,
}

impl ErrorKind {
    fn parse(s: &str) -> Option<Self> {
        Some(match s.to_ascii_uppercase().as_str() {
            "#NULL!" => Self::Null,
            "#DIV/0!" => Self::Div0,
            "#VALUE!" => Self::Value,
            "#REF!" => Self::Ref,
            "#NAME?" => Self::Name,
            "#NUM!" => Self::Num,
            "#N/A" => Self::NA,
            _ => return None,
        })
    }
}

/// A value as formulas see it.
#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ErrorKind),
}

impl Value {
    /// A cell's cached value; dates (`t="d"`) as serials.
    pub fn of(value: &CellValue, date1904: bool) -> Self {
        match value {
            CellValue::Empty => Value::Blank,
            CellValue::Number(n) => Value::Number(*n),
            CellValue::Text(t) => Value::Text(t.runs.iter().map(|r| r.text.as_str()).collect()),
            CellValue::Bool(b) => Value::Bool(*b),
            CellValue::Error(e) => {
                Value::Error(ErrorKind::parse(e.trim()).unwrap_or(ErrorKind::NA))
            }
            CellValue::Date(d) => match numfmt::iso_serial(d, date1904) {
                Some(n) => Value::Number(n),
                None => Value::Text(d.clone()),
            },
        }
    }

    /// Whether a rule with this result applies: TRUE or a number other
    /// than 0.
    pub fn is_true(&self) -> bool {
        match self {
            Value::Bool(b) => *b,
            Value::Number(n) => *n != 0.0,
            _ => false,
        }
    }
}

/// The cells a formula reads.
pub trait Cells {
    /// A cell's value; `sheet` is `None` for the formula's own sheet. A
    /// sheet that does not exist reads as `#REF!`.
    fn value(&self, sheet: Option<&str>, at: CellRef) -> Value;
    /// The last row and column holding a cell on `sheet`: whole rows and
    /// columns stop there. `None` for an empty sheet.
    fn extent(&self, sheet: Option<&str>) -> Option<CellRef>;
    /// The formula of a defined name visible from the formula's sheet.
    fn name(&self, name: &str) -> Option<String>;
}

/// Where and how a formula is worked out.
pub struct Env<'a> {
    pub cells: &'a dyn Cells,
    /// The cell the formula's relative references are written from.
    pub origin: CellRef,
    /// The cell it is worked out for.
    pub at: CellRef,
    /// `TODAY()` and `NOW()`, as a serial in local time; they are errors
    /// without it.
    pub now: Option<f64>,
    pub date1904: bool,
    pub locale: &'a Locale,
    /// Cells left to read: formulas past it evaluate to `#NUM!`, so a
    /// rule over a large range cannot run for ever.
    pub budget: &'a Cell<u64>,
}

/// A parsed formula.
#[derive(Clone, Debug, PartialEq)]
pub struct Formula {
    expr: Expr,
}

impl Formula {
    /// `None` for what the evaluator does not read.
    pub fn parse(text: &str) -> Option<Self> {
        let text = text.trim();
        let text = text.strip_prefix('=').unwrap_or(text);
        if text.len() > MAX_FORMULA_LEN {
            return None;
        }
        let tokens = lex(text)?;
        let mut p = Parser {
            tokens: &tokens,
            pos: 0,
            depth: 0,
        };
        let expr = p.expr()?;
        (p.pos == tokens.len()).then_some(Self { expr })
    }

    /// The formula's value at `env.at`; an array gives its first element.
    pub fn eval(&self, env: &Env) -> Value {
        let ev = Eval { env, depth: 0 };
        ev.scalar(ev.eval(&self.expr))
    }
}

/// Excel's limit is 8192 characters.
const MAX_FORMULA_LEN: usize = 16_384;
/// Nesting deeper than this is not parsed (Excel allows 64 levels).
const MAX_DEPTH: usize = 100;
/// Arrays larger than this are an error.
const MAX_ARRAY: usize = 1 << 20;

// ---------------------------------------------------------------- lexing

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Number(f64),
    Text(String),
    Error(ErrorKind),
    /// A reference or range, sheet included.
    Ref(Reference),
    /// A function (followed by `(`) or a name.
    Ident(String),
    Op(&'static str),
    LParen,
    RParen,
    Comma,
    LBrace,
    RBrace,
    Semicolon,
}

/// One end of a reference: a row and a column, each with whether it is
/// absolute; a missing one spans the sheet (`A:A`, `3:3`).
#[derive(Clone, Copy, Debug, PartialEq)]
struct End {
    row: Option<(u32, bool)>,
    col: Option<(u32, bool)>,
}

#[derive(Clone, Debug, PartialEq)]
struct Reference {
    sheet: Option<String>,
    a: End,
    b: End,
}

fn lex(s: &str) -> Option<Vec<Tok>> {
    let b = s.as_bytes();
    let mut out = Vec::new();
    let mut i = 0;
    while i < b.len() {
        let c = b[i];
        match c {
            b' ' | b'\t' | b'\r' | b'\n' => i += 1,
            b'"' => {
                let mut text = String::new();
                i += 1;
                loop {
                    let close = s[i..].find('"')? + i;
                    text.push_str(&s[i..close]);
                    i = close + 1;
                    if b.get(i) == Some(&b'"') {
                        text.push('"');
                        i += 1;
                    } else {
                        break;
                    }
                }
                out.push(Tok::Text(text));
            }
            b'#' => {
                let rest = &s[i..];
                let len = [
                    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A",
                ]
                .iter()
                .find(|e| rest.len() >= e.len() && rest[..e.len()].eq_ignore_ascii_case(e))?
                .len();
                out.push(Tok::Error(ErrorKind::parse(&rest[..len])?));
                i += len;
            }
            b'\'' => {
                // A quoted sheet name, then `!` and the reference.
                let mut name = String::new();
                i += 1;
                loop {
                    let close = s[i..].find('\'')? + i;
                    name.push_str(&s[i..close]);
                    i = close + 1;
                    if b.get(i) == Some(&b'\'') {
                        name.push('\'');
                        i += 1;
                    } else {
                        break;
                    }
                }
                if b.get(i) != Some(&b'!') {
                    return None;
                }
                i += 1;
                let (r, len) = reference(&s[i..])?;
                out.push(Tok::Ref(Reference {
                    sheet: Some(name),
                    ..r
                }));
                i += len;
            }
            b'(' => {
                out.push(Tok::LParen);
                i += 1;
            }
            b')' => {
                out.push(Tok::RParen);
                i += 1;
            }
            b',' => {
                out.push(Tok::Comma);
                i += 1;
            }
            b'{' => {
                out.push(Tok::LBrace);
                i += 1;
            }
            b'}' => {
                out.push(Tok::RBrace);
                i += 1;
            }
            b';' => {
                out.push(Tok::Semicolon);
                i += 1;
            }
            b'<' | b'>' => {
                let two = s.get(i..i + 2);
                let op = match two {
                    Some("<=") => "<=",
                    Some(">=") => ">=",
                    Some("<>") => "<>",
                    _ if c == b'<' => "<",
                    _ => ">",
                };
                out.push(Tok::Op(op));
                i += op.len();
            }
            b'=' | b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'%' => {
                let op = match c {
                    b'=' => "=",
                    b'+' => "+",
                    b'-' => "-",
                    b'*' => "*",
                    b'/' => "/",
                    b'^' => "^",
                    b'&' => "&",
                    _ => "%",
                };
                out.push(Tok::Op(op));
                i += 1;
            }
            b'0'..=b'9' | b'.' => {
                // A row range (`3:5`) or a number.
                if let Some((r, len)) = reference(&s[i..]) {
                    out.push(Tok::Ref(r));
                    i += len;
                    continue;
                }
                let start = i;
                while i < b.len() && (b[i].is_ascii_digit() || b[i] == b'.') {
                    i += 1;
                }
                if i < b.len() && (b[i] == b'e' || b[i] == b'E') {
                    let mut j = i + 1;
                    if j < b.len() && (b[j] == b'+' || b[j] == b'-') {
                        j += 1;
                    }
                    if j < b.len() && b[j].is_ascii_digit() {
                        i = j;
                        while i < b.len() && b[i].is_ascii_digit() {
                            i += 1;
                        }
                    }
                }
                out.push(Tok::Number(s[start..i].parse().ok()?));
            }
            _ if c == b'$' || c == b'_' || c == b'\\' || c.is_ascii_alphabetic() || c >= 0x80 => {
                let start = i;
                while i < b.len() {
                    let d = b[i];
                    if d.is_ascii_alphanumeric()
                        || matches!(d, b'_' | b'.' | b'$' | b'\\')
                        || d >= 0x80
                    {
                        i += 1;
                    } else {
                        break;
                    }
                }
                let word = &s[start..i];
                if b.get(i) == Some(&b'!') {
                    // An unquoted sheet name.
                    i += 1;
                    let (r, len) = reference(&s[i..])?;
                    out.push(Tok::Ref(Reference {
                        sheet: Some(word.to_string()),
                        ..r
                    }));
                    i += len;
                    continue;
                }
                if b.get(i) != Some(&b'(')
                    && let Some((r, len)) = reference(&s[start..])
                {
                    out.push(Tok::Ref(r));
                    i = start + len;
                    continue;
                }
                if word.contains('$') {
                    return None;
                }
                out.push(Tok::Ident(word.to_string()));
            }
            // `[1]Sheet!A1` (another workbook) and the rest.
            _ => return None,
        }
    }
    Some(out)
}

/// A reference at the start of `s` and its length: `A1`, `$A$1:B$2`,
/// `A:C`, `3:5`.
fn reference(s: &str) -> Option<(Reference, usize)> {
    let (a, la) = end(s)?;
    let mut len = la;
    let mut b = a;
    if s[la..].starts_with(':')
        && let Some((e, lb)) = end(&s[la + 1..])
    {
        b = e;
        len = la + 1 + lb;
    }
    // A lone column or row is not a reference; nor is a cell with only
    // one of the two parts against a full one.
    let full = |e: &End| e.row.is_some() && e.col.is_some();
    let ok = (full(&a) && full(&b))
        || (len > la && a.row.is_none() && b.row.is_none())
        || (len > la && a.col.is_none() && b.col.is_none());
    if !ok {
        return None;
    }
    // Not part of a longer name (`A1B`, `LOG10(`).
    if let Some(&next) = s.as_bytes().get(len)
        && (next.is_ascii_alphanumeric() || matches!(next, b'_' | b'.' | b'(' | b'!'))
    {
        return None;
    }
    Some((Reference { sheet: None, a, b }, len))
}

/// A cell (`$B$7`), a column (`$B`) or a row (`$7`) at the start of `s`.
fn end(s: &str) -> Option<(End, usize)> {
    let b = s.as_bytes();
    let mut i = 0;
    let col_abs = b.first() == Some(&b'$');
    if col_abs {
        i += 1;
    }
    let letters = b[i..]
        .iter()
        .take_while(|c| c.is_ascii_alphabetic())
        .count();
    let mut col = None;
    if letters > 0 {
        if letters > 3 {
            return None;
        }
        let n = b[i..i + letters].iter().fold(0u32, |n, c| {
            n * 26 + u32::from(c.to_ascii_uppercase() - b'A' + 1)
        });
        if n > MAX_COLS {
            return None;
        }
        col = Some((n - 1, col_abs));
        i += letters;
    }
    let row_abs = b.get(i) == Some(&b'$');
    let j = if row_abs { i + 1 } else { i };
    let digits = b[j..].iter().take_while(|c| c.is_ascii_digit()).count();
    let mut row = None;
    if digits > 0 {
        let n: u32 = s[j..j + digits].parse().ok()?;
        if !(1..=MAX_ROWS).contains(&n) {
            return None;
        }
        row = Some((
            n - 1,
            if col.is_some() {
                row_abs
            } else {
                col_abs || row_abs
            },
        ));
        i = j + digits;
    } else if row_abs {
        return None;
    }
    if col.is_none() && row.is_none() {
        return None;
    }
    Some((End { row, col }, i))
}

// --------------------------------------------------------------- parsing

#[derive(Clone, Debug, PartialEq)]
enum Expr {
    Value(Value),
    Array(usize, usize, Vec<Value>),
    Ref(Reference),
    Name(String),
    Neg(Box<Expr>),
    Percent(Box<Expr>),
    Binary(&'static str, Box<Expr>, Box<Expr>),
    Call(String, Vec<Expr>),
}

struct Parser<'t> {
    tokens: &'t [Tok],
    pos: usize,
    depth: usize,
}

impl Parser<'_> {
    fn peek(&self) -> Option<&Tok> {
        self.tokens.get(self.pos)
    }

    fn next(&mut self) -> Option<Tok> {
        let t = self.tokens.get(self.pos).cloned();
        self.pos += 1;
        t
    }

    fn op(&mut self, ops: &[&'static str]) -> Option<&'static str> {
        match self.peek() {
            Some(Tok::Op(o)) if ops.contains(o) => {
                let o = *o;
                self.pos += 1;
                Some(o)
            }
            _ => None,
        }
    }

    fn binary(
        &mut self,
        ops: &[&'static str],
        next: fn(&mut Self) -> Option<Expr>,
    ) -> Option<Expr> {
        let mut left = next(self)?;
        while let Some(op) = self.op(ops) {
            let right = next(self)?;
            left = Expr::Binary(op, Box::new(left), Box::new(right));
        }
        Some(left)
    }

    fn expr(&mut self) -> Option<Expr> {
        self.depth += 1;
        if self.depth > MAX_DEPTH {
            return None;
        }
        let e = self.binary(&["=", "<>", "<", ">", "<=", ">="], Self::concat);
        self.depth -= 1;
        e
    }

    fn concat(&mut self) -> Option<Expr> {
        self.binary(&["&"], Self::additive)
    }

    fn additive(&mut self) -> Option<Expr> {
        self.binary(&["+", "-"], Self::multiplicative)
    }

    fn multiplicative(&mut self) -> Option<Expr> {
        self.binary(&["*", "/"], Self::power)
    }

    fn power(&mut self) -> Option<Expr> {
        self.binary(&["^"], Self::unary)
    }

    /// Negation binds tighter than `^` in Excel: `-2^2` is 4.
    fn unary(&mut self) -> Option<Expr> {
        let Some(op) = self.op(&["-", "+"]) else {
            return self.postfix();
        };
        self.depth += 1;
        if self.depth > MAX_DEPTH {
            return None;
        }
        let e = self.unary()?;
        self.depth -= 1;
        Some(if op == "-" { Expr::Neg(Box::new(e)) } else { e })
    }

    fn postfix(&mut self) -> Option<Expr> {
        let mut e = self.primary()?;
        while self.op(&["%"]).is_some() {
            e = Expr::Percent(Box::new(e));
        }
        Some(e)
    }

    fn primary(&mut self) -> Option<Expr> {
        Some(match self.next()? {
            Tok::Number(n) => Expr::Value(Value::Number(n)),
            Tok::Text(t) => Expr::Value(Value::Text(t)),
            Tok::Error(e) => Expr::Value(Value::Error(e)),
            Tok::Ref(r) => Expr::Ref(r),
            Tok::LParen => {
                let e = self.expr()?;
                (self.next()? == Tok::RParen).then_some(e)?
            }
            Tok::LBrace => self.array()?,
            Tok::Ident(name) => {
                if self.peek() == Some(&Tok::LParen) {
                    self.pos += 1;
                    let mut args = Vec::new();
                    if self.peek() == Some(&Tok::RParen) {
                        self.pos += 1;
                    } else {
                        loop {
                            // An empty argument (`IF(A1,,1)`) is blank.
                            if matches!(self.peek(), Some(Tok::Comma | Tok::RParen)) {
                                args.push(Expr::Value(Value::Blank));
                            } else {
                                args.push(self.expr()?);
                            }
                            match self.next()? {
                                Tok::Comma => continue,
                                Tok::RParen => break,
                                _ => return None,
                            }
                        }
                    }
                    let upper = name.to_ascii_uppercase();
                    let upper = ["_XLFN.", "_XLWS."]
                        .iter()
                        .find_map(|p| upper.strip_prefix(p))
                        .map_or(upper.clone(), str::to_string);
                    Expr::Call(upper, args)
                } else if name.eq_ignore_ascii_case("TRUE") {
                    Expr::Value(Value::Bool(true))
                } else if name.eq_ignore_ascii_case("FALSE") {
                    Expr::Value(Value::Bool(false))
                } else {
                    Expr::Name(name)
                }
            }
            _ => return None,
        })
    }

    /// `{1,2;3,4}`: constants only.
    fn array(&mut self) -> Option<Expr> {
        let mut rows: Vec<Vec<Value>> = vec![Vec::new()];
        loop {
            let negative = self.op(&["-"]).is_some();
            let v = match self.next()? {
                Tok::Number(n) => Value::Number(if negative { -n } else { n }),
                Tok::Text(t) if !negative => Value::Text(t),
                Tok::Error(e) if !negative => Value::Error(e),
                Tok::Ident(w) if !negative && w.eq_ignore_ascii_case("TRUE") => Value::Bool(true),
                Tok::Ident(w) if !negative && w.eq_ignore_ascii_case("FALSE") => Value::Bool(false),
                _ => return None,
            };
            rows.last_mut()?.push(v);
            match self.next()? {
                Tok::Comma => {}
                Tok::Semicolon => rows.push(Vec::new()),
                Tok::RBrace => break,
                _ => return None,
            }
        }
        let cols = rows[0].len();
        if rows.iter().any(|r| r.len() != cols) {
            return None;
        }
        let n = rows.len();
        Some(Expr::Array(n, cols, rows.into_iter().flatten().collect()))
    }
}

// ------------------------------------------------------------ evaluation

/// A range as it reaches a function: the sheet and the cells.
#[derive(Clone, Debug)]
struct Area {
    sheet: Option<String>,
    range: CellRange,
}

#[derive(Clone, Debug)]
struct Array {
    rows: usize,
    cols: usize,
    data: Vec<Value>,
}

impl Array {
    fn get(&self, r: usize, c: usize) -> Value {
        // A single row or column repeats across the other direction; past
        // the end is #N/A, as in Excel.
        let r = if self.rows == 1 { 0 } else { r };
        let c = if self.cols == 1 { 0 } else { c };
        if r >= self.rows || c >= self.cols {
            return Value::Error(ErrorKind::NA);
        }
        self.data[r * self.cols + c].clone()
    }
}

#[derive(Clone, Debug)]
enum Val {
    S(Value),
    Area(Area),
    A(Array),
}

impl From<Value> for Val {
    fn from(v: Value) -> Self {
        Val::S(v)
    }
}

fn err(e: ErrorKind) -> Val {
    Val::S(Value::Error(e))
}

struct Eval<'e, 'a> {
    env: &'e Env<'a>,
    /// Defined names being expanded, to stop cycles.
    depth: usize,
}

impl Eval<'_, '_> {
    /// Takes `n` cells from the budget; false once it runs out.
    fn spend(&self, n: u64) -> bool {
        let left = self.env.budget.get();
        if left < n {
            self.env.budget.set(0);
            return false;
        }
        self.env.budget.set(left - n);
        true
    }

    fn cell(&self, sheet: Option<&str>, at: CellRef) -> Value {
        if !self.spend(1) {
            return Value::Error(ErrorKind::Num);
        }
        self.env.cells.value(sheet, at)
    }

    /// A reference moved to `env.at`, whole rows and columns cut at the
    /// sheet's last cell.
    fn area(&self, r: &Reference) -> Option<Area> {
        let shift = |v: u32, abs: bool, from: u32, to: u32, max: u32| -> Option<u32> {
            if abs {
                return Some(v);
            }
            let moved = i64::from(v) + i64::from(to) - i64::from(from);
            // Excel wraps a relative reference moved past the grid's edge.
            Some(moved.rem_euclid(i64::from(max)) as u32)
        };
        let (o, at) = (self.env.origin, self.env.at);
        let extent = self.env.cells.extent(r.sheet.as_deref());
        let point = |e: &End| -> Option<(Option<u32>, Option<u32>)> {
            let row = match e.row {
                Some((v, abs)) => Some(shift(v, abs, o.row, at.row, MAX_ROWS)?),
                None => None,
            };
            let col = match e.col {
                Some((v, abs)) => Some(shift(v, abs, o.col, at.col, MAX_COLS)?),
                None => None,
            };
            Some((row, col))
        };
        let (ar, ac) = point(&r.a)?;
        let (br, bc) = point(&r.b)?;
        let last = extent.unwrap_or(CellRef::new(0, 0));
        let (r0, r1) = match (ar, br) {
            (Some(a), Some(b)) => (a.min(b), a.max(b)),
            _ => (0, last.row),
        };
        let (c0, c1) = match (ac, bc) {
            (Some(a), Some(b)) => (a.min(b), a.max(b)),
            _ => (0, last.col),
        };
        Some(Area {
            sheet: r.sheet.clone(),
            range: CellRange {
                first: CellRef::new(r0, c0),
                last: CellRef::new(r1, c1),
            },
        })
    }

    fn eval(&self, e: &Expr) -> Val {
        match e {
            Expr::Value(v) => Val::S(v.clone()),
            Expr::Array(rows, cols, data) => Val::A(Array {
                rows: *rows,
                cols: *cols,
                data: data.clone(),
            }),
            Expr::Ref(r) => match self.area(r) {
                Some(a) => Val::Area(a),
                None => err(ErrorKind::Ref),
            },
            Expr::Name(n) => self.name(n),
            Expr::Neg(x) => self.map(self.eval(x), |v| match number(&v, self.env) {
                Ok(n) => Value::Number(-n),
                Err(e) => Value::Error(e),
            }),
            Expr::Percent(x) => self.map(self.eval(x), |v| match number(&v, self.env) {
                Ok(n) => Value::Number(n / 100.0),
                Err(e) => Value::Error(e),
            }),
            Expr::Binary(op, a, b) => {
                let (a, b) = (self.eval(a), self.eval(b));
                self.zip(a, b, |x, y| binary(op, &x, &y, self.env))
            }
            Expr::Call(name, args) => self.call(name, args),
        }
    }

    /// A defined name: its formula, evaluated as written from A1.
    fn name(&self, n: &str) -> Val {
        if self.depth > 8 {
            return err(ErrorKind::Name);
        }
        let Some(text) = self.env.cells.name(n) else {
            return err(ErrorKind::Name);
        };
        let Some(f) = Formula::parse(&text) else {
            return err(ErrorKind::Name);
        };
        let env = Env {
            origin: CellRef::new(0, 0),
            ..*self.env
        };
        let inner = Eval {
            env: &env,
            depth: self.depth + 1,
        };
        inner.eval(&f.expr)
    }

    /// The cells of an area as an array (or an error past the size limit).
    fn array(&self, v: Val) -> Result<Array, ErrorKind> {
        match v {
            Val::S(s) => Ok(Array {
                rows: 1,
                cols: 1,
                data: vec![s],
            }),
            Val::A(a) => Ok(a),
            Val::Area(a) => {
                let r = a.range;
                let rows = (r.last.row - r.first.row + 1) as usize;
                let cols = (r.last.col - r.first.col + 1) as usize;
                if rows.saturating_mul(cols) > MAX_ARRAY || !self.spend((rows * cols) as u64) {
                    return Err(ErrorKind::Num);
                }
                let mut data = Vec::with_capacity(rows * cols);
                for row in r.first.row..=r.last.row {
                    for col in r.first.col..=r.last.col {
                        data.push(
                            self.env
                                .cells
                                .value(a.sheet.as_deref(), CellRef::new(row, col)),
                        );
                    }
                }
                Ok(Array { rows, cols, data })
            }
        }
    }

    /// A single value: an area's first cell, an array's first element.
    fn scalar(&self, v: Val) -> Value {
        match v {
            Val::S(s) => s,
            Val::A(a) => a.data.into_iter().next().unwrap_or(Value::Blank),
            Val::Area(a) => self.cell(a.sheet.as_deref(), a.range.first),
        }
    }

    fn map(&self, v: Val, f: impl Fn(Value) -> Value) -> Val {
        match v {
            Val::S(s) => Val::S(f(s)),
            Val::Area(a) if a.range.first == a.range.last => {
                Val::S(f(self.cell(a.sheet.as_deref(), a.range.first)))
            }
            other => match self.array(other) {
                Ok(a) => Val::A(Array {
                    rows: a.rows,
                    cols: a.cols,
                    data: a.data.into_iter().map(f).collect(),
                }),
                Err(e) => err(e),
            },
        }
    }

    fn zip(&self, a: Val, b: Val, f: impl Fn(Value, Value) -> Value) -> Val {
        let single = |v: &Val| match v {
            Val::S(_) => true,
            Val::Area(a) => a.range.first == a.range.last,
            Val::A(_) => false,
        };
        if single(&a) && single(&b) {
            return Val::S(f(self.scalar(a), self.scalar(b)));
        }
        let (x, y) = match (self.array(a), self.array(b)) {
            (Ok(x), Ok(y)) => (x, y),
            (Err(e), _) | (_, Err(e)) => return err(e),
        };
        let rows = x.rows.max(y.rows);
        let cols = x.cols.max(y.cols);
        let mut data = Vec::with_capacity(rows * cols);
        for r in 0..rows {
            for c in 0..cols {
                data.push(f(x.get(r, c), y.get(r, c)));
            }
        }
        Val::A(Array { rows, cols, data })
    }

    /// Every value an argument holds: an area's or array's cells, or the
    /// value itself.
    fn values(&self, v: Val) -> Result<(Vec<Value>, bool), ErrorKind> {
        match v {
            Val::S(s) => Ok((vec![s], false)),
            other => Ok((self.array(other)?.data, true)),
        }
    }

    fn arg(&self, args: &[Expr], i: usize) -> Value {
        match args.get(i) {
            Some(e) => self.scalar(self.eval(e)),
            None => Value::Blank,
        }
    }

    fn num_arg(&self, args: &[Expr], i: usize) -> Result<f64, ErrorKind> {
        number(&self.arg(args, i), self.env)
    }

    fn text_arg(&self, args: &[Expr], i: usize) -> Result<String, ErrorKind> {
        text(&self.arg(args, i), self.env)
    }

    fn call(&self, name: &str, args: &[Expr]) -> Val {
        match self.function(name, args) {
            Ok(v) => v,
            Err(e) => err(e),
        }
    }

    fn function(&self, name: &str, args: &[Expr]) -> Result<Val, ErrorKind> {
        use ErrorKind as E;
        let n = args.len();
        let need = |lo: usize, hi: usize| -> Result<(), ErrorKind> {
            if (lo..=hi).contains(&n) {
                Ok(())
            } else {
                Err(E::Value)
            }
        };
        let num = |v: f64| -> Result<Val, ErrorKind> {
            if v.is_finite() {
                Ok(Val::S(Value::Number(v)))
            } else {
                Err(E::Num)
            }
        };
        let boolean = |b: bool| Ok(Val::S(Value::Bool(b)));
        let txt = |s: String| Ok(Val::S(Value::Text(s)));
        let env = self.env;
        Ok(match name {
            // Logical
            "IF" => {
                need(1, 3)?;
                let c = self.eval(&args[0]);
                let pick = |v: Value| -> Result<bool, ErrorKind> { truth(&v, env) };
                let single = !matches!(&c, Val::A(_))
                    && !matches!(&c, Val::Area(a) if a.range.first != a.range.last);
                if single {
                    let cond = pick(self.scalar(c))?;
                    return Ok(match (cond, args.get(if cond { 1 } else { 2 })) {
                        (_, Some(e)) => match self.eval(e) {
                            Val::S(Value::Blank) => Val::S(Value::Number(0.0)),
                            v => v,
                        },
                        (true, None) => Val::S(Value::Number(0.0)),
                        (false, None) => Val::S(Value::Bool(false)),
                    });
                }
                // Element by element.
                let then = self.eval(args.get(1).unwrap_or(&Expr::Value(Value::Number(0.0))));
                let other = self.eval(args.get(2).unwrap_or(&Expr::Value(Value::Bool(false))));
                let then = self.array(then)?;
                let other = self.array(other)?;
                let cond = self.array(c)?;
                let mut data = Vec::with_capacity(cond.data.len());
                for r in 0..cond.rows {
                    for col in 0..cond.cols {
                        data.push(match pick(cond.get(r, col)) {
                            Ok(true) => then.get(r, col),
                            Ok(false) => other.get(r, col),
                            Err(e) => Value::Error(e),
                        });
                    }
                }
                Val::A(Array {
                    rows: cond.rows,
                    cols: cond.cols,
                    data,
                })
            }
            "IFS" => {
                if n < 2 || !n.is_multiple_of(2) {
                    return Err(E::Value);
                }
                for pair in args.chunks(2) {
                    if truth(&self.scalar(self.eval(&pair[0])), env)? {
                        return Ok(self.eval(&pair[1]));
                    }
                }
                return Err(E::NA);
            }
            "IFERROR" | "IFNA" => {
                need(2, 2)?;
                let v = self.scalar(self.eval(&args[0]));
                let caught = match &v {
                    Value::Error(ErrorKind::NA) => true,
                    Value::Error(_) => name == "IFERROR",
                    _ => false,
                };
                if caught {
                    Val::S(self.arg(args, 1))
                } else {
                    Val::S(v)
                }
            }
            "AND" | "OR" | "XOR" => {
                if n == 0 {
                    return Err(E::Value);
                }
                let mut seen = 0;
                let mut trues = 0;
                for a in args {
                    let (vals, area) = self.values(self.eval(a))?;
                    for v in vals {
                        match v {
                            Value::Error(e) => return Err(e),
                            Value::Bool(b) => {
                                seen += 1;
                                trues += usize::from(b);
                            }
                            Value::Number(x) => {
                                seen += 1;
                                trues += usize::from(x != 0.0);
                            }
                            Value::Text(_) if !area => return Err(E::Value),
                            _ => {}
                        }
                    }
                }
                if seen == 0 {
                    return Err(E::Value);
                }
                boolean(match name {
                    "AND" => trues == seen,
                    "OR" => trues > 0,
                    _ => trues % 2 == 1,
                })?
            }
            "NOT" => {
                need(1, 1)?;
                boolean(!truth(&self.arg(args, 0), env)?)?
            }
            "TRUE" => boolean(true)?,
            "FALSE" => boolean(false)?,
            "NA" => return Err(E::NA),

            // Information
            "ISBLANK" | "ISNUMBER" | "ISTEXT" | "ISNONTEXT" | "ISLOGICAL" | "ISERROR" | "ISERR"
            | "ISNA" => {
                need(1, 1)?;
                let v = self.eval(&args[0]);
                let test = |v: Value| -> Value {
                    Value::Bool(match name {
                        "ISBLANK" => v == Value::Blank,
                        "ISNUMBER" => matches!(v, Value::Number(_)),
                        "ISTEXT" => matches!(v, Value::Text(_)),
                        "ISNONTEXT" => !matches!(v, Value::Text(_)),
                        "ISLOGICAL" => matches!(v, Value::Bool(_)),
                        "ISERROR" => matches!(v, Value::Error(_)),
                        "ISERR" => matches!(v, Value::Error(e) if e != ErrorKind::NA),
                        _ => v == Value::Error(ErrorKind::NA),
                    })
                };
                self.map(v, test)
            }
            "ISEVEN" | "ISODD" => {
                need(1, 1)?;
                let x = self.num_arg(args, 0)?.trunc();
                boolean((x % 2.0 == 0.0) == (name == "ISEVEN"))?
            }

            // Maths
            "ABS" | "INT" | "SIGN" | "SQRT" | "EXP" | "LN" | "LOG10" | "EVEN" | "ODD" => {
                need(1, 1)?;
                let x = self.num_arg(args, 0)?;
                num(match name {
                    "ABS" => x.abs(),
                    "INT" => x.floor(),
                    "SIGN" => {
                        if x == 0.0 {
                            0.0
                        } else {
                            x.signum()
                        }
                    }
                    "SQRT" if x < 0.0 => return Err(E::Num),
                    "SQRT" => x.sqrt(),
                    "EXP" => x.exp(),
                    "LN" | "LOG10" if x <= 0.0 => return Err(E::Num),
                    "LN" => x.ln(),
                    "LOG10" => x.log10(),
                    "EVEN" => x.signum() * ((x.abs() / 2.0).ceil() * 2.0),
                    _ => {
                        let up = x.abs().ceil();
                        let odd = if up % 2.0 == 0.0 { up + 1.0 } else { up };
                        if x < 0.0 { -odd } else { odd }
                    }
                })?
            }
            "MOD" => {
                need(2, 2)?;
                let (a, b) = (self.num_arg(args, 0)?, self.num_arg(args, 1)?);
                if b == 0.0 {
                    return Err(E::Div0);
                }
                num(a - b * (a / b).floor())?
            }
            "POWER" => {
                need(2, 2)?;
                let v = binary("^", &self.arg(args, 0), &self.arg(args, 1), env);
                Val::S(v)
            }
            "QUOTIENT" => {
                need(2, 2)?;
                let (a, b) = (self.num_arg(args, 0)?, self.num_arg(args, 1)?);
                if b == 0.0 {
                    return Err(E::Div0);
                }
                num((a / b).trunc())?
            }
            "ROUND" | "ROUNDUP" | "ROUNDDOWN" | "TRUNC" => {
                need(if name == "TRUNC" { 1 } else { 2 }, 2)?;
                let x = self.num_arg(args, 0)?;
                let d = if n > 1 {
                    self.num_arg(args, 1)?.trunc()
                } else {
                    0.0
                };
                num(round(x, d, name))?
            }
            "FLOOR" | "CEILING" | "FLOOR.MATH" | "CEILING.MATH" | "MROUND" => {
                need(1, 3)?;
                let x = self.num_arg(args, 0)?;
                let step = if n > 1 { self.num_arg(args, 1)? } else { 1.0 };
                if step == 0.0 {
                    return if name == "FLOOR" {
                        Err(E::Div0)
                    } else {
                        num(0.0)
                    };
                }
                if matches!(name, "FLOOR" | "CEILING" | "MROUND") && x > 0.0 && step < 0.0 {
                    return Err(E::Num);
                }
                let q = clean(x / step);
                num(match name {
                    "FLOOR" | "FLOOR.MATH" => q.floor() * step,
                    "MROUND" => round(q, 0.0, "ROUND") * step,
                    _ => q.ceil() * step,
                })?
            }
            "PI" => num(std::f64::consts::PI)?,
            "SUM" | "AVERAGE" | "MIN" | "MAX" | "COUNT" | "PRODUCT" | "MEDIAN" => {
                let mut v = self.numbers(args)?;
                let count = v.len() as f64;
                num(match name {
                    "SUM" => v.iter().sum(),
                    "PRODUCT" => v.iter().product(),
                    "COUNT" => count,
                    "AVERAGE" if v.is_empty() => return Err(E::Div0),
                    "AVERAGE" => v.iter().sum::<f64>() / count,
                    "MIN" => v.iter().copied().reduce(f64::min).unwrap_or(0.0),
                    "MAX" => v.iter().copied().reduce(f64::max).unwrap_or(0.0),
                    _ => {
                        if v.is_empty() {
                            return Err(E::Num);
                        }
                        v.sort_by(f64::total_cmp);
                        let m = v.len() / 2;
                        if v.len() % 2 == 1 {
                            v[m]
                        } else {
                            (v[m - 1] + v[m]) / 2.0
                        }
                    }
                })?
            }
            "LARGE" | "SMALL" => {
                need(2, 2)?;
                let mut v = self.numbers(&args[..1])?;
                let k = self.num_arg(args, 1)?.ceil();
                if k < 1.0 || k as usize > v.len() {
                    return Err(E::Num);
                }
                v.sort_by(f64::total_cmp);
                if name == "LARGE" {
                    v.reverse();
                }
                num(v[k as usize - 1])?
            }
            "RANK" | "RANK.EQ" => {
                need(2, 3)?;
                let x = self.num_arg(args, 0)?;
                let (vals, _) = self.values(self.eval(&args[1]))?;
                let ascending = n > 2 && self.num_arg(args, 2)? != 0.0;
                let nums: Vec<f64> = vals
                    .iter()
                    .filter_map(|v| {
                        if let Value::Number(n) = v {
                            Some(*n)
                        } else {
                            None
                        }
                    })
                    .collect();
                if !nums.contains(&x) {
                    return Err(E::NA);
                }
                let before = nums
                    .iter()
                    .filter(|&&y| if ascending { y < x } else { y > x })
                    .count();
                num(before as f64 + 1.0)?
            }
            "COUNTA" | "COUNTBLANK" => {
                let mut count = 0usize;
                for a in args {
                    let (vals, _) = self.values(self.eval(a))?;
                    count += vals
                        .iter()
                        .filter(|v| {
                            let blank = matches!(v, Value::Blank)
                                || (name == "COUNTBLANK"
                                    && matches!(v, Value::Text(t) if t.is_empty()));
                            blank == (name == "COUNTBLANK")
                        })
                        .count();
                }
                num(count as f64)?
            }
            "COUNTIF" | "SUMIF" | "AVERAGEIF" => {
                need(2, 3)?;
                let range = self.array(self.eval(&args[0]))?;
                let crit = Criterion::new(&self.arg(args, 1), env);
                let sums = match args.get(2) {
                    Some(e) if name != "COUNTIF" => self.array(self.eval(e))?,
                    _ => range.clone(),
                };
                let mut count = 0usize;
                let mut total = 0.0;
                for r in 0..range.rows {
                    for c in 0..range.cols {
                        if crit.matches(&range.get(r, c)) {
                            count += 1;
                            if let Value::Number(x) = sums.get(r, c) {
                                total += x;
                            }
                        }
                    }
                }
                num(match name {
                    "COUNTIF" => count as f64,
                    "SUMIF" => total,
                    _ if count == 0 => return Err(E::Div0),
                    _ => total / count as f64,
                })?
            }
            "COUNTIFS" | "SUMIFS" | "AVERAGEIFS" => {
                let first = usize::from(name != "COUNTIFS");
                if n < first + 2 || !(n - first).is_multiple_of(2) {
                    return Err(E::Value);
                }
                let sums = if first == 1 {
                    Some(self.array(self.eval(&args[0]))?)
                } else {
                    None
                };
                let mut tests = Vec::new();
                for pair in args[first..].chunks(2) {
                    let range = self.array(self.eval(&pair[0]))?;
                    let crit = Criterion::new(&self.scalar(self.eval(&pair[1])), env);
                    tests.push((range, crit));
                }
                let (rows, cols) = (tests[0].0.rows, tests[0].0.cols);
                if tests.iter().any(|(r, _)| r.rows != rows || r.cols != cols) {
                    return Err(E::Value);
                }
                let mut count = 0usize;
                let mut total = 0.0;
                for r in 0..rows {
                    for c in 0..cols {
                        if tests
                            .iter()
                            .all(|(range, crit)| crit.matches(&range.get(r, c)))
                        {
                            count += 1;
                            if let Some(Value::Number(x)) = sums.as_ref().map(|s| s.get(r, c)) {
                                total += x;
                            }
                        }
                    }
                }
                num(match name {
                    "COUNTIFS" => count as f64,
                    "SUMIFS" => total,
                    _ if count == 0 => return Err(E::Div0),
                    _ => total / count as f64,
                })?
            }
            "SUMPRODUCT" => {
                if n == 0 {
                    return Err(E::Value);
                }
                let arrays = args
                    .iter()
                    .map(|a| self.array(self.eval(a)))
                    .collect::<Result<Vec<_>, _>>()?;
                let (rows, cols) = (arrays[0].rows, arrays[0].cols);
                if arrays.iter().any(|a| a.rows != rows || a.cols != cols) {
                    return Err(E::Value);
                }
                let mut total = 0.0;
                for i in 0..rows * cols {
                    let mut p = 1.0;
                    for a in &arrays {
                        match &a.data[i] {
                            Value::Number(x) => p *= x,
                            Value::Error(e) => return Err(*e),
                            _ => p = 0.0,
                        }
                    }
                    total += p;
                }
                num(total)?
            }

            // Text
            "LEN" => {
                need(1, 1)?;
                num(self.text_arg(args, 0)?.chars().count() as f64)?
            }
            "LEFT" | "RIGHT" => {
                need(1, 2)?;
                let s = self.text_arg(args, 0)?;
                let k = if n > 1 { self.num_arg(args, 1)? } else { 1.0 };
                if k < 0.0 {
                    return Err(E::Value);
                }
                let k = k.trunc() as usize;
                let chars: Vec<char> = s.chars().collect();
                let k = k.min(chars.len());
                txt(if name == "LEFT" {
                    chars[..k].iter().collect()
                } else {
                    chars[chars.len() - k..].iter().collect()
                })?
            }
            "MID" => {
                need(3, 3)?;
                let s = self.text_arg(args, 0)?;
                let (start, k) = (
                    self.num_arg(args, 1)?.trunc(),
                    self.num_arg(args, 2)?.trunc(),
                );
                if start < 1.0 || k < 0.0 {
                    return Err(E::Value);
                }
                txt(s
                    .chars()
                    .skip(start as usize - 1)
                    .take(k as usize)
                    .collect())?
            }
            "UPPER" => txt(self.text_arg(args, 0)?.to_uppercase())?,
            "LOWER" => txt(self.text_arg(args, 0)?.to_lowercase())?,
            "PROPER" => {
                let mut out = String::new();
                let mut prev = false;
                for c in self.text_arg(args, 0)?.chars() {
                    if c.is_alphabetic() {
                        if prev {
                            out.extend(c.to_lowercase());
                        } else {
                            out.extend(c.to_uppercase());
                        }
                        prev = true;
                    } else {
                        out.push(c);
                        prev = false;
                    }
                }
                txt(out)?
            }
            "TRIM" => txt(self
                .text_arg(args, 0)?
                .split(' ')
                .filter(|w| !w.is_empty())
                .collect::<Vec<_>>()
                .join(" "))?,
            "CONCATENATE" | "CONCAT" => {
                let mut s = String::new();
                for a in args {
                    let (vals, _) = self.values(self.eval(a))?;
                    for v in vals {
                        s.push_str(&text(&v, env)?);
                    }
                }
                txt(s)?
            }
            "REPT" => {
                need(2, 2)?;
                let s = self.text_arg(args, 0)?;
                let k = self.num_arg(args, 1)?.trunc();
                if k < 0.0 || s.len() as f64 * k > 32_767.0 {
                    return Err(E::Value);
                }
                txt(s.repeat(k as usize))?
            }
            "SUBSTITUTE" => {
                need(3, 4)?;
                let s = self.text_arg(args, 0)?;
                let old = self.text_arg(args, 1)?;
                let new = self.text_arg(args, 2)?;
                if old.is_empty() {
                    return txt(s).map(|v: Val| v);
                }
                if n == 4 {
                    let k = self.num_arg(args, 3)?.trunc();
                    if k < 1.0 {
                        return Err(E::Value);
                    }
                    match s.match_indices(&old).nth(k as usize - 1) {
                        Some((i, _)) => txt(format!("{}{}{}", &s[..i], new, &s[i + old.len()..]))?,
                        None => txt(s)?,
                    }
                } else {
                    txt(s.replace(&old, &new))?
                }
            }
            "SEARCH" | "FIND" => {
                need(2, 3)?;
                let needle = self.text_arg(args, 0)?;
                let hay = self.text_arg(args, 1)?;
                let start = if n > 2 {
                    self.num_arg(args, 2)?.trunc()
                } else {
                    1.0
                };
                let chars: Vec<char> = hay.chars().collect();
                if start < 1.0 || start as usize > chars.len() + 1 {
                    return Err(E::Value);
                }
                let from = start as usize - 1;
                let found = if name == "FIND" {
                    let rest: String = chars[from..].iter().collect();
                    rest.find(&needle).map(|b| rest[..b].chars().count())
                } else {
                    let pattern: Vec<char> = needle.to_lowercase().chars().collect();
                    let hay: Vec<char> = chars[from..]
                        .iter()
                        .map(|c| c.to_lowercase().next().unwrap_or(*c))
                        .collect();
                    (0..=hay.len()).find(|&i| wildcard_prefix(&pattern, &hay[i..]))
                };
                match found {
                    Some(i) => num((from + i + 1) as f64)?,
                    None => return Err(E::Value),
                }
            }
            "EXACT" => {
                need(2, 2)?;
                boolean(self.text_arg(args, 0)? == self.text_arg(args, 1)?)?
            }
            "VALUE" => {
                need(1, 1)?;
                match self.arg(args, 0) {
                    Value::Number(x) => num(x)?,
                    Value::Blank => num(0.0)?,
                    Value::Text(t) => num(parse_text_number(&t, env).ok_or(E::Value)?)?,
                    Value::Error(e) => return Err(e),
                    Value::Bool(_) => return Err(E::Value),
                }
            }
            "N" => {
                need(1, 1)?;
                match self.arg(args, 0) {
                    Value::Number(x) => num(x)?,
                    Value::Bool(b) => num(f64::from(u8::from(b)))?,
                    Value::Error(e) => return Err(e),
                    _ => num(0.0)?,
                }
            }
            "T" => {
                need(1, 1)?;
                match self.arg(args, 0) {
                    Value::Text(t) => txt(t)?,
                    Value::Error(e) => return Err(e),
                    _ => txt(String::new())?,
                }
            }

            // References
            "ROW" | "COLUMN" => {
                need(0, 1)?;
                let at = match args.first() {
                    None => env.at,
                    Some(Expr::Ref(r)) => self.area(r).ok_or(E::Ref)?.range.first,
                    Some(e) => match self.eval(e) {
                        Val::Area(a) => a.range.first,
                        _ => return Err(E::Value),
                    },
                };
                num(f64::from(if name == "ROW" { at.row } else { at.col }) + 1.0)?
            }
            "ROWS" | "COLUMNS" => {
                need(1, 1)?;
                let (rows, cols) = match self.eval(&args[0]) {
                    Val::S(_) => (1, 1),
                    Val::Area(a) => (
                        (a.range.last.row - a.range.first.row + 1) as usize,
                        (a.range.last.col - a.range.first.col + 1) as usize,
                    ),
                    Val::A(a) => (a.rows, a.cols),
                };
                num(if name == "ROWS" { rows } else { cols } as f64)?
            }
            "INDEX" => {
                need(2, 3)?;
                let v = self.eval(&args[0]);
                let r = self.num_arg(args, 1)?.trunc();
                let c = if n > 2 {
                    self.num_arg(args, 2)?.trunc()
                } else {
                    0.0
                };
                if r < 0.0 || c < 0.0 {
                    return Err(E::Value);
                }
                let a = self.array(v)?;
                let (r, c) = match (r as usize, c as usize, a.rows, a.cols) {
                    (r, 0, 1, _) if n == 2 => (0, r),
                    (r, c, _, _) => (r, c),
                };
                let (r, c) = (r.max(1) - 1, c.max(1) - 1);
                if r >= a.rows || c >= a.cols {
                    return Err(E::Ref);
                }
                Val::S(a.get(r, c))
            }
            "MATCH" => {
                need(2, 3)?;
                let x = self.arg(args, 0);
                let a = self.array(self.eval(&args[1]))?;
                if a.rows != 1 && a.cols != 1 {
                    return Err(E::NA);
                }
                let kind = if n > 2 { self.num_arg(args, 2)? } else { 1.0 };
                let found = lookup(&x, &a.data, kind, env);
                num(found.ok_or(E::NA)? as f64 + 1.0)?
            }
            "VLOOKUP" | "HLOOKUP" => {
                need(3, 4)?;
                let x = self.arg(args, 0);
                let t = self.array(self.eval(&args[1]))?;
                let k = self.num_arg(args, 2)?.trunc();
                let approximate = n < 4 || truth(&self.arg(args, 3), env)?;
                if k < 1.0 {
                    return Err(E::Value);
                }
                let k = k as usize - 1;
                let vertical = name == "VLOOKUP";
                let (len, width) = if vertical {
                    (t.rows, t.cols)
                } else {
                    (t.cols, t.rows)
                };
                if k >= width {
                    return Err(E::Ref);
                }
                let at = |i: usize, j: usize| if vertical { t.get(i, j) } else { t.get(j, i) };
                let keys: Vec<Value> = (0..len).map(|i| at(i, 0)).collect();
                let found = lookup(&x, &keys, if approximate { 1.0 } else { 0.0 }, env);
                Val::S(at(found.ok_or(E::NA)?, k))
            }

            // Dates
            "TODAY" => num(env.now.ok_or(E::NA)?.floor())?,
            "NOW" => num(env.now.ok_or(E::NA)?)?,
            "DATE" => {
                need(3, 3)?;
                let y = self.num_arg(args, 0)?.trunc();
                let m = self.num_arg(args, 1)?.trunc();
                let d = self.num_arg(args, 2)?.trunc();
                num(date_serial(y, m, d, env.date1904).ok_or(E::Num)?)?
            }
            "YEAR" | "MONTH" | "DAY" | "WEEKDAY" => {
                need(1, 2)?;
                let x = self.num_arg(args, 0)?;
                if x < 0.0 {
                    return Err(E::Num);
                }
                let (y, m, d, wd) = numfmt::serial_date(x.floor() as i64, env.date1904);
                num(match name {
                    "YEAR" => y as f64,
                    "MONTH" => f64::from(m),
                    "DAY" => f64::from(d),
                    _ => {
                        let kind = if n > 1 {
                            self.num_arg(args, 1)?.trunc() as i64
                        } else {
                            1
                        };
                        let wd = wd as i64; // 0 = Sunday
                        (match kind {
                            1 | 17 => wd + 1,
                            2 | 11 => (wd + 6) % 7 + 1,
                            3 => (wd + 6) % 7,
                            12..=16 => (wd - (kind - 10) + 7) % 7 + 1,
                            _ => return Err(E::Num),
                        }) as f64
                    }
                })?
            }
            "HOUR" | "MINUTE" | "SECOND" => {
                need(1, 1)?;
                let x = self.num_arg(args, 0)?;
                if x < 0.0 {
                    return Err(E::Num);
                }
                let secs = ((x - x.floor()) * 86_400.0).round() as i64 % 86_400;
                num(match name {
                    "HOUR" => secs / 3600,
                    "MINUTE" => secs / 60 % 60,
                    _ => secs % 60,
                } as f64)?
            }
            "EDATE" | "EOMONTH" => {
                need(2, 2)?;
                let x = self.num_arg(args, 0)?;
                let k = self.num_arg(args, 1)?.trunc();
                if x < 0.0 {
                    return Err(E::Num);
                }
                let (y, m, d, _) = numfmt::serial_date(x.floor() as i64, env.date1904);
                let months = y as f64 * 12.0 + f64::from(m) - 1.0 + k;
                let (ny, nm) = ((months / 12.0).floor(), months.rem_euclid(12.0) + 1.0);
                let last = days_in_month(ny as i64, nm as u32);
                let day = if name == "EOMONTH" { last } else { d.min(last) };
                num(date_serial(ny, nm, f64::from(day), env.date1904).ok_or(E::Num)?)?
            }
            _ => return Err(E::Name),
        })
    }

    /// The numbers of aggregate arguments: in areas and arrays only the
    /// numbers count; a value typed in the formula is converted.
    fn numbers(&self, args: &[Expr]) -> Result<Vec<f64>, ErrorKind> {
        let mut out = Vec::new();
        for a in args {
            let (vals, area) = self.values(self.eval(a))?;
            for v in vals {
                match v {
                    Value::Number(x) => out.push(x),
                    Value::Error(e) => return Err(e),
                    Value::Blank => {}
                    other if !area => out.push(number(&other, self.env)?),
                    _ => {}
                }
            }
        }
        Ok(out)
    }
}

/// Rounds away noise below 15 significant digits, as Excel does before
/// comparing and before cutting to an integer.
fn clean(x: f64) -> f64 {
    if x == 0.0 || !x.is_finite() {
        return x;
    }
    let digits = 15 - 1 - x.abs().log10().floor() as i32;
    if !(-300..=300).contains(&digits) {
        return x;
    }
    let scale = 10f64.powi(digits);
    let r = (x * scale).round() / scale;
    if r.is_finite() { r } else { x }
}

fn round(x: f64, digits: f64, how: &str) -> f64 {
    let digits = digits.clamp(-308.0, 308.0) as i32;
    let scale = 10f64.powi(digits);
    let v = clean(x * scale);
    let r = match how {
        "ROUND" => v.abs().round().copysign(v),
        "ROUNDUP" => v.abs().ceil().copysign(v),
        _ => v.trunc(),
    };
    r / scale
}

fn days_in_month(y: i64, m: u32) -> u32 {
    match m {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => 31,
        4 | 6 | 9 | 11 => 30,
        _ if (y % 4 == 0 && y % 100 != 0) || y % 400 == 0 => 29,
        _ => 28,
    }
}

/// The year, month and day of a serial (whole days).
pub fn civil(serial: f64, date1904: bool) -> (i64, u32, u32) {
    let (y, m, d, _) = numfmt::serial_date(serial.max(0.0).floor() as i64, date1904);
    (y, m, d)
}

/// `DATE(y, m, d)`; `None` out of range.
pub fn date(y: f64, m: f64, d: f64, date1904: bool) -> Option<f64> {
    date_serial(y.trunc(), m.trunc(), d.trunc(), date1904)
}

/// `DATE(y, m, d)`: years below 1900 count from 1900; months and days
/// past their ends roll over.
fn date_serial(y: f64, m: f64, d: f64, date1904: bool) -> Option<f64> {
    let y = if (0.0..1900.0).contains(&y) {
        y + 1900.0
    } else {
        y
    };
    if !(0.0..10_000.0).contains(&y) || m.abs() > 1e6 || d.abs() > 1e8 {
        return None;
    }
    let months = y * 12.0 + m - 1.0;
    let (y, m) = (
        (months / 12.0).floor() as i64,
        months.rem_euclid(12.0) as i64 + 1,
    );
    let days = numfmt::days_from_civil(y, m, 1) + d as i64 - 1;
    let serial = if date1904 {
        days - numfmt::days_from_civil(1904, 1, 1)
    } else {
        // Serial 60 is the 1900-02-29 that never was.
        let s = days - numfmt::days_from_civil(1899, 12, 30);
        if s <= 60 { s - 1 } else { s }
    };
    (serial >= 0).then_some(serial as f64)
}

/// A value as a number: blanks are 0, TRUE 1, text that reads as a number
/// that number.
fn number(v: &Value, env: &Env) -> Result<f64, ErrorKind> {
    match v {
        Value::Blank => Ok(0.0),
        Value::Number(n) => Ok(*n),
        Value::Bool(b) => Ok(f64::from(u8::from(*b))),
        Value::Text(t) => parse_text_number(t, env).ok_or(ErrorKind::Value),
        Value::Error(e) => Err(*e),
    }
}

/// A condition: TRUE, FALSE, a number (0 is false) or the text TRUE or
/// FALSE.
fn truth(v: &Value, env: &Env) -> Result<bool, ErrorKind> {
    let _ = env;
    match v {
        Value::Blank => Ok(false),
        Value::Bool(b) => Ok(*b),
        Value::Number(n) => Ok(*n != 0.0),
        Value::Text(t) if t.eq_ignore_ascii_case("TRUE") => Ok(true),
        Value::Text(t) if t.eq_ignore_ascii_case("FALSE") => Ok(false),
        Value::Text(_) => Err(ErrorKind::Value),
        Value::Error(e) => Err(*e),
    }
}

/// A text that reads as a number in the locale: `1,5`, `-3`, `50%`,
/// `1e3`.
fn parse_text_number(t: &str, env: &Env) -> Option<f64> {
    let t = t.trim();
    let (t, percent) = match t.strip_suffix('%') {
        Some(rest) => (rest.trim_end(), true),
        None => (t, false),
    };
    if t.is_empty() {
        return None;
    }
    let mut s = String::with_capacity(t.len());
    for c in t.chars() {
        if c == env.locale.decimal {
            s.push('.');
        } else if c == env.locale.group || c == '.' && env.locale.decimal != '.' {
            // Thousands separators are allowed and dropped.
            continue;
        } else if c.is_ascii_digit() || matches!(c, '+' | '-' | 'e' | 'E') {
            s.push(c);
        } else {
            return None;
        }
    }
    let n: f64 = s.parse().ok()?;
    let n = if percent { n / 100.0 } else { n };
    n.is_finite().then_some(n)
}

/// A value as text: numbers in General with up to 15 significant digits
/// and the locale's decimal sign, booleans in the locale's words.
fn text(v: &Value, env: &Env) -> Result<String, ErrorKind> {
    Ok(match v {
        Value::Blank => String::new(),
        Value::Number(n) => number_text(*n, env.locale.decimal),
        Value::Text(t) => t.clone(),
        Value::Bool(b) => if *b {
            env.locale.true_text
        } else {
            env.locale.false_text
        }
        .into(),
        Value::Error(e) => return Err(*e),
    })
}

/// A number as formulas turn it into text: up to 15 significant digits,
/// scientific from 1E+15 and below 1E-9.
pub fn number_text(n: f64, decimal: char) -> String {
    if n == 0.0 || !n.is_finite() {
        return "0".into();
    }
    let n = clean(n);
    let exp = n.abs().log10().floor() as i32;
    let s = if (-9..15).contains(&exp) {
        let decimals = (14 - exp).max(0) as usize;
        let s = format!("{n:.decimals$}");
        if s.contains('.') {
            s.trim_end_matches('0').trim_end_matches('.').to_string()
        } else {
            s
        }
    } else {
        let s = format!("{n:.14e}");
        let (mantissa, e) = s.split_once('e').unwrap_or((&s, "0"));
        let mantissa = mantissa.trim_end_matches('0').trim_end_matches('.');
        let e: i32 = e.parse().unwrap_or(0);
        format!("{mantissa}E{}{:02}", if e < 0 { '-' } else { '+' }, e.abs())
    };
    s.replace('.', &decimal.to_string())
}

/// Excel's order for comparisons: numbers, then text (case ignored), then
/// booleans; a blank is 0 against a number, "" against text and FALSE
/// against a boolean.
pub fn compare(a: &Value, b: &Value) -> std::cmp::Ordering {
    use std::cmp::Ordering;
    let a = match (a, b) {
        (Value::Blank, Value::Text(_)) => &Value::Text(String::new()),
        (Value::Blank, Value::Bool(_)) => &Value::Bool(false),
        (Value::Blank, _) => &Value::Number(0.0),
        _ => a,
    };
    let b = match (b, a) {
        (Value::Blank, Value::Text(_)) => &Value::Text(String::new()),
        (Value::Blank, Value::Bool(_)) => &Value::Bool(false),
        (Value::Blank, _) => &Value::Number(0.0),
        _ => b,
    };
    let rank = |v: &Value| match v {
        Value::Blank | Value::Number(_) => 0,
        Value::Text(_) => 1,
        Value::Bool(_) => 2,
        Value::Error(_) => 3,
    };
    match (a, b) {
        (Value::Number(x), Value::Number(y)) => {
            clean(*x).partial_cmp(&clean(*y)).unwrap_or(Ordering::Equal)
        }
        (Value::Text(x), Value::Text(y)) => x.to_lowercase().cmp(&y.to_lowercase()),
        (Value::Bool(x), Value::Bool(y)) => x.cmp(y),
        _ => rank(a).cmp(&rank(b)),
    }
}

fn binary(op: &str, a: &Value, b: &Value, env: &Env) -> Value {
    if let Value::Error(e) = a {
        return Value::Error(*e);
    }
    if let Value::Error(e) = b {
        return Value::Error(*e);
    }
    let o = || compare(a, b);
    let arith = |f: fn(f64, f64) -> Option<f64>, div: bool| -> Value {
        match (number(a, env), number(b, env)) {
            (Ok(x), Ok(y)) => {
                if div && y == 0.0 {
                    return Value::Error(ErrorKind::Div0);
                }
                match f(x, y) {
                    Some(v) if v.is_finite() => Value::Number(v),
                    _ => Value::Error(ErrorKind::Num),
                }
            }
            (Err(e), _) | (_, Err(e)) => Value::Error(e),
        }
    };
    match op {
        "=" => Value::Bool(o().is_eq()),
        "<>" => Value::Bool(o().is_ne()),
        "<" => Value::Bool(o().is_lt()),
        ">" => Value::Bool(o().is_gt()),
        "<=" => Value::Bool(o().is_le()),
        ">=" => Value::Bool(o().is_ge()),
        "+" => arith(|x, y| Some(x + y), false),
        "-" => arith(|x, y| Some(x - y), false),
        "*" => arith(|x, y| Some(x * y), false),
        "/" => arith(|x, y| Some(x / y), true),
        "^" => arith(
            |x, y| {
                if x == 0.0 && y == 0.0 || x < 0.0 && y.fract() != 0.0 {
                    None
                } else {
                    Some(x.powf(y))
                }
            },
            false,
        ),
        _ => match (text(a, env), text(b, env)) {
            (Ok(x), Ok(y)) => Value::Text(x + &y),
            (Err(e), _) | (_, Err(e)) => Value::Error(e),
        },
    }
}

/// `MATCH`'s search: exact (0), the largest at most `x` in ascending
/// order (1) or the smallest at least `x` in descending order (-1).
fn lookup(x: &Value, keys: &[Value], kind: f64, env: &Env) -> Option<usize> {
    let _ = env;
    if kind == 0.0 {
        let crit = match x {
            Value::Text(t) => Some(wildcard(t)),
            _ => None,
        };
        return keys.iter().position(|k| match (&crit, k) {
            (Some(p), Value::Text(t)) => wildcard_match(p, t),
            (Some(_), _) => false,
            (None, k) => same_kind(x, k) && compare(x, k).is_eq(),
        });
    }
    let mut found = None;
    for (i, k) in keys.iter().enumerate() {
        if !same_kind(x, k) {
            continue;
        }
        let o = compare(k, x);
        if (kind > 0.0 && o.is_gt()) || (kind < 0.0 && o.is_lt()) {
            break;
        }
        found = Some(i);
        if o.is_eq() {
            break;
        }
    }
    found
}

fn same_kind(a: &Value, b: &Value) -> bool {
    matches!(
        (a, b),
        (Value::Number(_), Value::Number(_))
            | (Value::Text(_), Value::Text(_))
            | (Value::Bool(_), Value::Bool(_))
    )
}

/// A `COUNTIF` criterion: `5`, `">5"`, `"<>x"`, `"a*"`, `""`.
struct Criterion {
    op: &'static str,
    value: Value,
    pattern: Option<Vec<char>>,
}

impl Criterion {
    fn new(v: &Value, env: &Env) -> Self {
        let Value::Text(t) = v else {
            return Self {
                op: "=",
                value: v.clone(),
                pattern: None,
            };
        };
        let (op, rest) = ["<=", ">=", "<>", "=", "<", ">"]
            .iter()
            .find_map(|o| t.strip_prefix(o).map(|r| (*o, r)))
            .unwrap_or(("=", t.as_str()));
        let value = if let Some(n) = parse_text_number(rest, env) {
            Value::Number(n)
        } else if rest.eq_ignore_ascii_case("TRUE") {
            Value::Bool(true)
        } else if rest.eq_ignore_ascii_case("FALSE") {
            Value::Bool(false)
        } else if let Some(e) = ErrorKind::parse(rest) {
            Value::Error(e)
        } else {
            Value::Text(rest.to_string())
        };
        let pattern = match &value {
            Value::Text(s) if matches!(op, "=" | "<>") => Some(wildcard(s)),
            _ => None,
        };
        Self { op, value, pattern }
    }

    fn matches(&self, v: &Value) -> bool {
        let equal = match (&self.pattern, &self.value, v) {
            // `""` and `"="` take blanks; `""` also empty text.
            (Some(p), _, Value::Blank) => p.is_empty(),
            (Some(p), _, Value::Text(t)) => wildcard_match(p, t),
            (Some(_), _, _) => false,
            (None, want, got) => same_kind(want, got) && compare(want, got).is_eq(),
        };
        match self.op {
            "=" => equal,
            "<>" => !equal,
            op => {
                if !same_kind(&self.value, v) {
                    return false;
                }
                let o = compare(v, &self.value);
                match op {
                    "<" => o.is_lt(),
                    ">" => o.is_gt(),
                    "<=" => o.is_le(),
                    _ => o.is_ge(),
                }
            }
        }
    }
}

/// A wildcard pattern, lower case: `*` any run, `?` one character, `~`
/// escapes. Escaped characters are kept as `\u{0}` + char pairs.
fn wildcard(s: &str) -> Vec<char> {
    let mut out = Vec::new();
    let mut chars = s.chars();
    while let Some(c) = chars.next() {
        match c {
            '~' => {
                if let Some(n) = chars.next() {
                    out.push('\u{0}');
                    out.extend(n.to_lowercase());
                }
            }
            c => out.extend(c.to_lowercase()),
        }
    }
    out
}

fn wildcard_match(p: &[char], t: &str) -> bool {
    let t: Vec<char> = t.to_lowercase().chars().collect();
    matches_at(p, &t, true)
}

/// Whether `p` matches the start of `t` (for `SEARCH`).
fn wildcard_prefix(p: &[char], t: &[char]) -> bool {
    matches_at(p, t, false)
}

/// Whether `p` matches `t` whole (`full`) or a prefix of it. Iterative,
/// with backtracking to the last `*`.
fn matches_at(p: &[char], t: &[char], full: bool) -> bool {
    let (mut i, mut j) = (0, 0);
    let mut star: Option<(usize, usize)> = None;
    loop {
        if i == p.len() {
            if !full || j == t.len() {
                return true;
            }
        } else {
            let (lit, len) = if p[i] == '\u{0}' && i + 1 < p.len() {
                (Some(p[i + 1]), 2)
            } else if p[i] == '*' {
                star = Some((i + 1, j));
                i += 1;
                continue;
            } else if p[i] == '?' {
                (None, 1)
            } else {
                (Some(p[i]), 1)
            };
            if j < t.len() && lit.is_none_or(|c| c == t[j]) {
                i += len;
                j += 1;
                continue;
            }
        }
        match star {
            Some((si, sj)) if sj < t.len() => {
                star = Some((si, sj + 1));
                i = si;
                j = sj + 1;
            }
            _ => return false,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::collections::HashMap;

    struct Grid(HashMap<CellRef, Value>);

    impl Cells for Grid {
        fn value(&self, sheet: Option<&str>, at: CellRef) -> Value {
            match sheet {
                None => self.0.get(&at).cloned().unwrap_or(Value::Blank),
                Some(_) => Value::Error(ErrorKind::Ref),
            }
        }
        fn extent(&self, _: Option<&str>) -> Option<CellRef> {
            let row = self.0.keys().map(|c| c.row).max()?;
            let col = self.0.keys().map(|c| c.col).max()?;
            Some(CellRef::new(row, col))
        }
        fn name(&self, name: &str) -> Option<String> {
            (name == "Limite").then(|| "Plan1!$B$1".into())
        }
    }

    fn grid() -> Grid {
        let mut g = HashMap::new();
        let at = |s| CellRef::parse(s).unwrap();
        g.insert(at("A1"), Value::Number(3.0));
        g.insert(at("A2"), Value::Number(8.0));
        g.insert(at("A3"), Value::Text("Pago".into()));
        g.insert(at("A4"), Value::Number(3.0));
        g.insert(at("B1"), Value::Number(5.0));
        Grid(g)
    }

    fn eval_at(f: &str, origin: &str, at: &str) -> Value {
        let g = grid();
        let budget = Cell::new(1_000_000);
        let env = Env {
            cells: &g,
            origin: CellRef::parse(origin).unwrap(),
            at: CellRef::parse(at).unwrap(),
            now: Some(46_000.75),
            date1904: false,
            locale: &numfmt::PT_BR,
            budget: &budget,
        };
        Formula::parse(f).expect(f).eval(&env)
    }

    fn eval(f: &str) -> Value {
        eval_at(f, "A1", "A1")
    }

    #[test]
    fn operators_follow_excel_precedence() {
        assert_eq!(eval("-2^2"), Value::Number(4.0));
        assert_eq!(eval("2^3^2"), Value::Number(64.0));
        assert_eq!(eval("1+2*3&\"x\""), Value::Text("7x".into()));
        assert_eq!(eval("50%"), Value::Number(0.5));
        assert_eq!(eval("0.1+0.2=0.3"), Value::Bool(true));
        assert_eq!(eval("1/0"), Value::Error(ErrorKind::Div0));
        assert_eq!(eval("\"a\"<\"B\""), Value::Bool(true));
        assert_eq!(eval("1<\"a\""), Value::Bool(true));
        assert_eq!(eval("C9=\"\""), Value::Bool(true));
        assert_eq!(eval("C9=0"), Value::Bool(true));
        assert_eq!(eval("1.5&\"\""), Value::Text("1,5".into()));
    }

    #[test]
    fn relative_references_move_with_the_cell() {
        assert_eq!(eval_at("A1>5", "A1", "A2"), Value::Bool(true));
        assert_eq!(eval_at("$A$1>5", "A1", "A2"), Value::Bool(false));
        assert_eq!(eval_at("A$1", "A1", "A2"), Value::Number(3.0));
        assert_eq!(eval_at("$A1=\"Pago\"", "B1", "D3"), Value::Bool(true));
        assert_eq!(eval("Limite"), Value::Error(ErrorKind::Ref));
    }

    #[test]
    fn functions_cover_the_common_rules() {
        assert_eq!(eval("MOD(ROW(),2)=1"), Value::Bool(true));
        assert_eq!(eval("COUNTIF($A$1:$A$4,A1)>1"), Value::Bool(true));
        assert_eq!(eval("COUNTIF(A:A,\">=3\")"), Value::Number(3.0));
        assert_eq!(eval("SUM(A1:B4)"), Value::Number(19.0));
        assert_eq!(eval("SUMPRODUCT((A1:A4=3)*1)"), Value::Number(2.0));
        assert_eq!(eval("ISNUMBER(SEARCH(\"ag\",A3))"), Value::Bool(true));
        assert_eq!(eval("AND(A1>1,OR(A2<0,B1=5))"), Value::Bool(true));
        assert_eq!(eval("IF(A1>5,\"a\",\"b\")"), Value::Text("b".into()));
        assert_eq!(eval("IFERROR(1/0,7)"), Value::Number(7.0));
        assert_eq!(eval("LEFT(A3,2)&RIGHT(A3)"), Value::Text("Pao".into()));
        assert_eq!(eval("MATCH(8,A1:A4,0)"), Value::Number(2.0));
        assert_eq!(eval("VLOOKUP(3,A1:B4,2,FALSE)"), Value::Number(5.0));
        assert_eq!(eval("A1=MAX($A$1:$A$4)"), Value::Bool(false));
        assert_eq!(eval("COUNTIF(A1:A4,\"p*\")"), Value::Number(1.0));
        assert_eq!(eval("NOPE(1)"), Value::Error(ErrorKind::Name));
    }

    #[test]
    fn dates_follow_the_1900_system() {
        assert_eq!(eval("DATE(2025,12,31)"), Value::Number(46_022.0));
        assert_eq!(eval("DATE(1900,3,1)"), Value::Number(61.0));
        assert_eq!(eval("DATE(2025,13,1)"), Value::Number(46_023.0));
        assert_eq!(
            eval("YEAR(46022)*100+MONTH(46022)"),
            Value::Number(202_512.0)
        );
        assert_eq!(eval("WEEKDAY(46022)"), Value::Number(4.0));
        assert_eq!(eval("WEEKDAY(46022,2)"), Value::Number(3.0));
        assert_eq!(eval("TODAY()"), Value::Number(46_000.0));
        assert_eq!(eval("EOMONTH(46022,2)"), Value::Number(46_081.0));
    }

    #[test]
    fn malformed_formulas_do_not_parse() {
        for f in [
            "(", "SUM(", "1+", "A1:", "'x", "[1]A!A1", "{1,2;3}", "\"abc",
        ] {
            assert!(Formula::parse(f).is_none(), "{f}");
        }
        let deep = format!("{}1{}", "(".repeat(500), ")".repeat(500));
        assert!(Formula::parse(&deep).is_none());
        let neg = format!("{}1", "-".repeat(500));
        assert!(Formula::parse(&neg).is_none());
    }
}
