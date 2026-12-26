//! Number formats (roadmap X2): what a cell displays for its value and
//! `numFmt` code, as Excel shows it in one locale.
//!
//! Every rule here comes from `tests/fixtures/xlsx/probe-number-formats`,
//! where Excel (pt-BR) reports the text of each format and value
//! (docs/MEASUREMENTS.md, "Formatos de número"). The parts that depend on
//! the column width (General shortening its digits, `####` when a number
//! does not fit, `*` fills) are the drawing stage's: [`Formatted`] keeps
//! fills and padding as parts for it.
//!
//! Rounding is Excel's, not Rust's: the value is taken to 15 significant
//! digits, then rounded half away from zero (0.125 with `0.00` is `0,13`).

use crate::sheet::{Cell, CellValue};
use crate::styles::Styles;

/// The display conventions of one Excel locale.
#[derive(Debug)]
pub struct Locale {
    pub decimal: char,
    pub group: char,
    pub months: [&'static str; 12],
    pub months_short: [&'static str; 12],
    /// Sunday first.
    pub days: [&'static str; 7],
    pub days_short: [&'static str; 7],
    pub am: &'static str,
    pub pm: &'static str,
    pub true_text: &'static str,
    pub false_text: &'static str,
    /// Error values as stored (`#N/A`) and as shown.
    pub errors: &'static [(&'static str, &'static str)],
    /// The codes the locale gives built-in ids 14–22 (dates and times).
    pub builtin_dates: [&'static str; 9],
}

/// Brazilian Portuguese, as Excel 16 shows it (probe-number-formats).
pub static PT_BR: Locale = Locale {
    decimal: ',',
    group: '.',
    months: [
        "janeiro",
        "fevereiro",
        "março",
        "abril",
        "maio",
        "junho",
        "julho",
        "agosto",
        "setembro",
        "outubro",
        "novembro",
        "dezembro",
    ],
    months_short: [
        "jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez",
    ],
    days: [
        "domingo",
        "segunda-feira",
        "terça-feira",
        "quarta-feira",
        "quinta-feira",
        "sexta-feira",
        "sábado",
    ],
    days_short: ["dom", "seg", "ter", "qua", "qui", "sex", "sáb"],
    am: "AM",
    pm: "PM",
    true_text: "VERDADEIRO",
    false_text: "FALSO",
    errors: &[
        ("#N/A", "#N/D"),
        ("#NUM!", "#NÚM!"),
        ("#VALUE!", "#VALOR!"),
        ("#NAME?", "#NOME?"),
        ("#NULL!", "#NULO!"),
    ],
    builtin_dates: [
        "dd/mm/yyyy",
        "dd/mmm/yy",
        "dd/mmm",
        "mmm/yy",
        "h:mm AM/PM",
        "h:mm:ss AM/PM",
        "hh:mm",
        "hh:mm:ss",
        "dd/mm/yyyy hh:mm",
    ],
};

/// The code of a built-in format id, `None` for ids this locale has no
/// measured code for (currency 5–8 and 41–44, East Asian 27–36 and 50–81:
/// Excel writes those codes into the file anyway).
pub fn builtin_code(id: u32, locale: &Locale) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14..=22 => locale.builtin_dates[(id - 14) as usize],
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

/// The code a cell format's `numFmtId` stands for: the workbook's own
/// code, the built-in one, else General.
pub fn format_code<'a>(styles: &'a Styles, id: u32, locale: &Locale) -> &'a str {
    styles
        .num_fmt_code(id)
        .or_else(|| builtin_code(id, locale))
        .unwrap_or("General")
}

/// A colour a format section names (`[Red]`, `[Color 10]`).
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum FormatColor {
    Black,
    Blue,
    Cyan,
    Green,
    Magenta,
    Red,
    White,
    Yellow,
    /// `[Color n]`, 1–56 in the legacy palette.
    Indexed(u32),
}

/// A piece of displayed text.
#[derive(Clone, Debug, PartialEq)]
pub enum Part {
    Text(String),
    /// `_x`: blank as wide as `x`.
    Space(char),
    /// `*x`: `x` repeated to fill the cell's width.
    Fill(char),
}

/// What a cell shows.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Formatted {
    pub parts: Vec<Part>,
    pub color: Option<FormatColor>,
    /// The value cannot be shown in this format (a date out of range):
    /// Excel fills the cell with `#`.
    pub hashes: bool,
}

impl Formatted {
    fn text(text: String) -> Self {
        Self {
            parts: vec![Part::Text(text)],
            ..Self::default()
        }
    }

    /// The text without fills, spaces as one space each; `#` when hashes.
    pub fn plain(&self) -> String {
        if self.hashes {
            return "#".into();
        }
        self.parts
            .iter()
            .filter_map(|p| match p {
                Part::Text(t) => Some(t.as_str()),
                Part::Space(_) => Some(" "),
                Part::Fill(_) => None,
            })
            .collect()
    }
}

/// What a cell shows, under its cell format.
pub fn format_cell(cell: &Cell, styles: &Styles, date1904: bool, locale: &Locale) -> Formatted {
    let code = format_code(styles, styles.xf(cell.style).num_fmt_id, locale);
    format_value(&cell.value, code, date1904, locale)
}

/// What `value` shows under the format `code`.
pub fn format_value(value: &CellValue, code: &str, date1904: bool, locale: &Locale) -> Formatted {
    let sections = parse(code);
    match value {
        CellValue::Empty => Formatted::default(),
        CellValue::Number(n) => format_number(&sections, *n, date1904, locale),
        CellValue::Text(t) => format_text(&sections, &t.text()),
        CellValue::Bool(b) => format_text(
            &sections,
            if *b {
                locale.true_text
            } else {
                locale.false_text
            },
        ),
        CellValue::Error(e) => Formatted::text(
            locale
                .errors
                .iter()
                .find(|(stored, _)| stored == e)
                .map_or(e.as_str(), |(_, shown)| shown)
                .to_string(),
        ),
        CellValue::Date(iso) => match iso_serial(iso, date1904) {
            Some(n) => format_number(&sections, n, date1904, locale),
            None => Formatted::text(iso.clone()),
        },
    }
}

// ---------------------------------------------------------------------------
// Parsing

#[derive(Clone, Copy, Debug, PartialEq)]
enum Cmp {
    Lt,
    Le,
    Gt,
    Ge,
    Eq,
    Ne,
}

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Lit(String),
    Space(char),
    Fill(char),
    At,
    General,
    /// `0`, `#` or `?`.
    Digit(char),
    Point,
    Comma,
    Percent,
    /// `E+` (`true`) or `E-`.
    Exp(bool),
    Slash,
    Date(DateTok),
    /// `AM/PM` (`true`) or `A/P`.
    AmPm(bool),
    /// Fractional seconds, this many digits.
    SubSec(u8),
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum DateTok {
    Year(u8),
    /// `m` before resolution into month or minute.
    M(u8),
    Month(u8),
    Minute(u8),
    Day(u8),
    Hour(u8),
    Second(u8),
    ElapsedH(u8),
    ElapsedM(u8),
    ElapsedS(u8),
}

#[derive(Clone, Debug, Default)]
struct Section {
    cond: Option<(Cmp, f64)>,
    color: Option<FormatColor>,
    toks: Vec<Tok>,
}

impl Section {
    fn is_date(&self) -> bool {
        self.toks
            .iter()
            .any(|t| matches!(t, Tok::Date(_) | Tok::AmPm(_)))
    }

    fn has(&self, tok: &Tok) -> bool {
        self.toks.contains(tok)
    }
}

fn parse(code: &str) -> Vec<Section> {
    let chars: Vec<char> = code.chars().collect();
    let mut sections = vec![Section::default()];
    let mut i = 0;
    let lit = |s: &mut Section, c: char| match s.toks.last_mut() {
        Some(Tok::Lit(t)) => t.push(c),
        _ => s.toks.push(Tok::Lit(c.to_string())),
    };
    while i < chars.len() {
        let c = chars[i];
        let sec = sections.last_mut().expect("never empty");
        let rest: String = chars[i..]
            .iter()
            .take(7)
            .collect::<String>()
            .to_ascii_lowercase();
        i += 1;
        match c {
            ';' => sections.push(Section::default()),
            '"' => {
                let mut t = String::new();
                while i < chars.len() && chars[i] != '"' {
                    t.push(chars[i]);
                    i += 1;
                }
                i += 1;
                for ch in t.chars() {
                    lit(sec, ch);
                }
            }
            '\\' | '_' | '*' => {
                if let Some(&next) = chars.get(i) {
                    i += 1;
                    match c {
                        '\\' => lit(sec, next),
                        '_' => sec.toks.push(Tok::Space(next)),
                        _ => sec.toks.push(Tok::Fill(next)),
                    }
                }
            }
            '[' => {
                let mut t = String::new();
                while i < chars.len() && chars[i] != ']' {
                    t.push(chars[i]);
                    i += 1;
                }
                i += 1;
                bracket(sec, &t);
            }
            '@' => sec.toks.push(Tok::At),
            '0' | '#' | '?' => sec.toks.push(Tok::Digit(c)),
            '.' => sec.toks.push(Tok::Point),
            ',' => sec.toks.push(Tok::Comma),
            '%' => sec.toks.push(Tok::Percent),
            '/' => sec.toks.push(Tok::Slash),
            'E' | 'e' if matches!(chars.get(i), Some('+' | '-')) => {
                sec.toks.push(Tok::Exp(chars[i] == '+'));
                i += 1;
            }
            _ if rest.starts_with("general") => {
                sec.toks.push(Tok::General);
                i += 6;
            }
            _ if rest.starts_with("am/pm") => {
                sec.toks.push(Tok::AmPm(true));
                i += 4;
            }
            _ if rest.starts_with("a/p") => {
                sec.toks.push(Tok::AmPm(false));
                i += 2;
            }
            'y' | 'Y' | 'm' | 'M' | 'd' | 'D' | 'h' | 'H' | 's' | 'S' => {
                let mut n = 1u8;
                while chars.get(i).is_some_and(|x| x.eq_ignore_ascii_case(&c)) {
                    n = n.saturating_add(1);
                    i += 1;
                }
                let tok = match c.to_ascii_lowercase() {
                    'y' => DateTok::Year(n),
                    'm' => DateTok::M(n),
                    'd' => DateTok::Day(n),
                    'h' => DateTok::Hour(n),
                    _ => DateTok::Second(n),
                };
                sec.toks.push(Tok::Date(tok));
            }
            _ => lit(sec, c),
        }
    }
    sections.truncate(4);
    for s in &mut sections {
        if s.is_date() {
            resolve_date(s);
        }
    }
    sections
}

/// A `[...]` part: colour, condition, currency or locale, elapsed time.
fn bracket(sec: &mut Section, t: &str) {
    let lower = t.trim().to_ascii_lowercase();
    let color = match lower.as_str() {
        "black" => Some(FormatColor::Black),
        "blue" => Some(FormatColor::Blue),
        "cyan" => Some(FormatColor::Cyan),
        "green" => Some(FormatColor::Green),
        "magenta" => Some(FormatColor::Magenta),
        "red" => Some(FormatColor::Red),
        "white" => Some(FormatColor::White),
        "yellow" => Some(FormatColor::Yellow),
        _ => lower
            .strip_prefix("color")
            .and_then(|n| n.trim().parse().ok())
            .map(FormatColor::Indexed),
    };
    if color.is_some() {
        sec.color = color;
        return;
    }
    if let Some(cond) = parse_condition(&lower) {
        sec.cond = Some(cond);
        return;
    }
    if let Some(currency) = t.strip_prefix('$') {
        // `[$R$-416]`: the symbol before the locale id; `[$-416]` alone
        // only picks a locale.
        let symbol = currency.split('-').next().unwrap_or("");
        if !symbol.is_empty() {
            sec.toks.push(Tok::Lit(symbol.to_string()));
        }
        return;
    }
    let elapsed = |c: char| !lower.is_empty() && lower.chars().all(|x| x == c);
    let n = lower.len().min(255) as u8;
    let tok = if elapsed('h') {
        DateTok::ElapsedH(n)
    } else if elapsed('m') {
        DateTok::ElapsedM(n)
    } else if elapsed('s') {
        DateTok::ElapsedS(n)
    } else {
        return; // DBNum, calendar and other options: not drawn
    };
    sec.toks.push(Tok::Date(tok));
}

fn parse_condition(s: &str) -> Option<(Cmp, f64)> {
    let (cmp, rest) = [
        ("<=", Cmp::Le),
        (">=", Cmp::Ge),
        ("<>", Cmp::Ne),
        ("<", Cmp::Lt),
        (">", Cmp::Gt),
        ("=", Cmp::Eq),
    ]
    .iter()
    .find_map(|(p, c)| s.strip_prefix(p).map(|r| (*c, r)))?;
    let v: f64 = rest.trim().parse().ok()?;
    v.is_finite().then_some((cmp, v))
}

/// `m` is minutes after an hour or before a second, else the month;
/// a point and zeros after seconds are fractional seconds.
fn resolve_date(sec: &mut Section) {
    let dates: Vec<usize> = (0..sec.toks.len())
        .filter(|&i| matches!(sec.toks[i], Tok::Date(_)))
        .collect();
    for (k, &i) in dates.iter().enumerate() {
        let Tok::Date(DateTok::M(n)) = sec.toks[i] else {
            continue;
        };
        let prev = k
            .checked_sub(1)
            .map(|p| &sec.toks[dates[p]])
            .is_some_and(|t| matches!(t, Tok::Date(DateTok::Hour(_) | DateTok::ElapsedH(_))));
        let next = dates
            .get(k + 1)
            .map(|&j| &sec.toks[j])
            .is_some_and(|t| matches!(t, Tok::Date(DateTok::Second(_) | DateTok::ElapsedS(_))));
        sec.toks[i] = Tok::Date(if prev || next {
            DateTok::Minute(n)
        } else {
            DateTok::Month(n)
        });
    }
    let mut out = Vec::with_capacity(sec.toks.len());
    let mut it = std::mem::take(&mut sec.toks).into_iter().peekable();
    while let Some(t) = it.next() {
        if t == Tok::Point && it.peek() == Some(&Tok::Digit('0')) {
            let mut n = 0u8;
            while it.peek() == Some(&Tok::Digit('0')) {
                it.next();
                n = n.saturating_add(1);
            }
            out.push(Tok::SubSec(n.min(3)));
        } else {
            out.push(t);
        }
    }
    sec.toks = out;
}

// ---------------------------------------------------------------------------
// Choosing a section

fn holds(cond: (Cmp, f64), v: f64) -> bool {
    let (cmp, x) = cond;
    match cmp {
        Cmp::Lt => v < x,
        Cmp::Le => v <= x,
        Cmp::Gt => v > x,
        Cmp::Ge => v >= x,
        Cmp::Eq => v == x,
        Cmp::Ne => v != x,
    }
}

/// The section for a number and whether its sign is the section's own
/// (Excel drops the sign: `0;-0`) rather than a `-` Excel adds.
fn pick(sections: &[Section], v: f64) -> (usize, bool) {
    let numeric = sections.len().min(3);
    if sections[..numeric].iter().any(|s| s.cond.is_some()) {
        let first = &sections[0];
        if first.cond.is_some_and(|c| holds(c, v)) || numeric == 1 {
            return (0, false);
        }
        if numeric >= 2 {
            let second = &sections[1];
            if second.cond.is_none_or(|c| holds(c, v)) || numeric == 2 {
                return (1, false);
            }
            return (2, false);
        }
    }
    match numeric {
        1 => (0, false),
        _ if v < 0.0 => (1, true),
        3 if v == 0.0 => (2, true),
        _ => (0, false),
    }
}

fn format_text(sections: &[Section], text: &str) -> Formatted {
    let section = if sections.len() == 4 {
        Some(&sections[3])
    } else {
        sections.iter().find(|s| s.has(&Tok::At))
    };
    let Some(sec) = section else {
        return Formatted::text(text.to_string());
    };
    let mut parts = Parts::default();
    for t in &sec.toks {
        match t {
            Tok::At => parts.text(text),
            other => parts.literal(other),
        }
    }
    Formatted {
        parts: parts.0,
        color: sec.color,
        hashes: false,
    }
}

fn format_number(sections: &[Section], v: f64, date1904: bool, locale: &Locale) -> Formatted {
    let (index, own_sign) = pick(sections, v);
    let sec = &sections[index];
    let magnitude = if own_sign { v.abs() } else { v };
    let mut out = Formatted {
        color: sec.color,
        ..Formatted::default()
    };
    if sec.is_date() {
        match render_date(sec, magnitude, date1904, locale) {
            Some(parts) => out.parts = parts,
            None => out.hashes = true,
        }
        return out;
    }
    let (mut parts, nonzero) = if sec.has(&Tok::At) {
        // A number under a text section shows as General, without the
        // section's literals ('"Pre"@"Pós"' shows 1234,5678).
        let mut p = Parts::default();
        p.text(&general(magnitude.abs(), locale));
        (p, magnitude != 0.0)
    } else if sec.has(&Tok::General) || sec.toks.is_empty() {
        render_general(sec, magnitude.abs(), locale)
    } else {
        render_number(sec, magnitude.abs(), locale)
    };
    if magnitude < 0.0 && nonzero {
        parts.0.insert(0, Part::Text("-".into()));
    }
    out.parts = parts.0;
    out
}

// ---------------------------------------------------------------------------
// Output

#[derive(Default)]
struct Parts(Vec<Part>);

impl Parts {
    fn text(&mut self, s: &str) {
        if s.is_empty() {
            return;
        }
        match self.0.last_mut() {
            Some(Part::Text(t)) => t.push_str(s),
            _ => self.0.push(Part::Text(s.to_string())),
        }
    }

    fn push(&mut self, c: char) {
        self.text(c.encode_utf8(&mut [0; 4]));
    }

    /// A digit placeholder's text: `?`'s blank is as wide as a digit
    /// (Excel lines the digits up with it: `xlsx/probe-number-formats`).
    fn slot(&mut self, s: &str) {
        if s == " " {
            self.0.push(Part::Space('0'));
        } else {
            self.text(s);
        }
    }

    /// A token that is not a number placeholder, as text.
    fn literal(&mut self, t: &Tok) {
        match t {
            Tok::Lit(s) => self.text(s),
            Tok::Space(c) => self.0.push(Part::Space(*c)),
            Tok::Fill(c) => self.0.push(Part::Fill(*c)),
            Tok::Slash => self.push('/'),
            Tok::Comma => self.push(','),
            Tok::Point => self.push('.'),
            Tok::Percent => self.push('%'),
            Tok::Digit(c) => self.push(*c),
            _ => {}
        }
    }
}

// ---------------------------------------------------------------------------
// Decimal digits

/// The decimal digits of `v` (≥ 0) at Excel's precision: the significant
/// digits (at most 15, no leading or trailing zeros) and the power of ten
/// of the first one. `None` for zero.
fn sig_digits(v: f64) -> Option<(Vec<u8>, i32)> {
    if v == 0.0 || !v.is_finite() {
        return None;
    }
    let s = format!("{:.14e}", v.abs());
    let (mant, exp) = s.split_once('e')?;
    let exp: i32 = exp.parse().ok()?;
    let mut digits: Vec<u8> = mant
        .bytes()
        .filter(u8::is_ascii_digit)
        .map(|b| b - b'0')
        .collect();
    while digits.last() == Some(&0) {
        digits.pop();
    }
    Some((digits, exp))
}

/// `v` (≥ 0) rounded half away from zero to `n` decimals: the integer
/// digits (empty for zero) and exactly `n` fraction digits.
fn round_decimal(v: f64, n: usize) -> (String, String) {
    let Some((digits, exp)) = sig_digits(v) else {
        return (String::new(), "0".repeat(n));
    };
    // The value is 0.d1d2… × 10^(exp+1); keep exp + 1 + n digits.
    let keep = exp + 1 + n as i32;
    let mut kept: Vec<u8> = if keep <= 0 {
        if keep == 0 && digits[0] >= 5 {
            vec![1]
        } else {
            Vec::new()
        }
    } else {
        let keep = keep as usize;
        let mut kept: Vec<u8> = digits.iter().copied().take(keep).collect();
        kept.resize(keep, 0);
        if digits.get(keep).is_some_and(|&d| d >= 5) {
            let mut i = kept.len();
            loop {
                if i == 0 {
                    kept.insert(0, 1);
                    break;
                }
                i -= 1;
                if kept[i] == 9 {
                    kept[i] = 0;
                } else {
                    kept[i] += 1;
                    break;
                }
            }
        }
        kept
    };
    // `kept` is the integer round(v × 10^n).
    while kept.len() > 1 && kept[0] == 0 {
        kept.remove(0);
    }
    let s: String = kept.iter().map(|d| char::from(b'0' + d)).collect();
    let s = if s.is_empty() { "0".to_string() } else { s };
    let (int, frac) = if s.len() > n {
        s.split_at(s.len() - n)
    } else {
        ("", s.as_str())
    };
    let int = int.trim_start_matches('0').to_string();
    (int, format!("{frac:0>n$}"))
}

fn group(int: &str, sep: char) -> String {
    let mut out = String::new();
    for (i, c) in int.chars().enumerate() {
        if i > 0 && (int.len() - i).is_multiple_of(3) {
            out.push(sep);
        }
        out.push(c);
    }
    out
}

/// General: up to 11 characters besides the sign, else scientific with up
/// to 6 significant digits (probe-number-formats rows 1, 62 and 66).
fn general(v: f64, locale: &Locale) -> String {
    general_digits(v, 11, locale).unwrap_or_else(|| "#".into())
}

/// A number in General within `max_chars` characters besides the sign, as
/// Excel shortens it to fit a narrow column (0,123456789 in six characters
/// is `0,1235`; 12345678,9 in five is `1E+07`). `None` when even the
/// shortest scientific form is longer. The sign is added in front.
pub fn general_number(v: f64, max_chars: usize, locale: &Locale) -> Option<String> {
    let s = general_digits(v.abs(), max_chars, locale)?;
    Some(if v < 0.0 && s != "0" {
        format!("-{s}")
    } else {
        s
    })
}

fn general_digits(v: f64, width: usize, locale: &Locale) -> Option<String> {
    let Some((_, exp)) = sig_digits(v) else {
        return Some("0".into());
    };
    let plain = |decimals: usize| {
        let (int, frac) = round_decimal(v, decimals);
        let frac = frac.trim_end_matches('0');
        let int = if int.is_empty() { "0" } else { int.as_str() };
        let mut s = int.to_string();
        if !frac.is_empty() {
            s.push(locale.decimal);
            s.push_str(frac);
        }
        s
    };
    let fits = |s: &String| s.chars().count() <= width;
    let decimal = match exp {
        // Integer digits plus decimals fill the width (the point is one).
        0.. if (exp as usize) < width => {
            Some(plain((width - 1).saturating_sub(exp as usize + 1))).filter(fits)
        }
        -4..=-1 => Some(plain(width.saturating_sub(2))).filter(fits),
        // Smaller numbers show as decimals only when nothing is lost.
        _ if exp < 0 => Some(plain(12)).filter(fits),
        _ => None,
    };
    if let Some(s) = decimal.filter(|s| s != "0") {
        return Some(s);
    }
    let mut exp = exp;
    loop {
        // Mantissa digit, point, "E", sign and the exponent's digits.
        let exp_digits = exp.unsigned_abs().to_string().len().max(2);
        let room = width as isize - 4 - exp_digits as isize;
        if room < -1 {
            return None;
        }
        let decimals = room.clamp(0, 5) as usize;
        let (int, frac) = round_decimal(v / 10f64.powi(exp), decimals);
        if int.len() > 1 {
            exp += 1;
            continue;
        }
        let frac = frac.trim_end_matches('0');
        let mut s = if int.is_empty() { "0".into() } else { int };
        if !frac.is_empty() {
            s.push(locale.decimal);
            s.push_str(frac);
        }
        let sign = if exp < 0 { '-' } else { '+' };
        return Some(format!("{s}E{sign}{:02}", exp.abs()));
    }
}

fn render_general(sec: &Section, v: f64, locale: &Locale) -> (Parts, bool) {
    let mut parts = Parts::default();
    let mut shown = false;
    for t in &sec.toks {
        match t {
            Tok::General | Tok::At => {
                parts.text(&general(v, locale));
                shown = true;
            }
            other => parts.literal(other),
        }
    }
    if !shown {
        parts.text(&general(v, locale));
    }
    (parts, v != 0.0)
}

// ---------------------------------------------------------------------------
// Numbers

/// Placeholder digits right-aligned on `slots` (`0`, `#`, `?`): extra
/// digits go on the first; `0` pads with zeros, `?` with spaces.
fn fill_slots(digits: &str, slots: &[char]) -> Vec<String> {
    let k = slots.len();
    let d: Vec<char> = digits.chars().collect();
    let l = d.len();
    (0..k)
        .map(|i| {
            if i == 0 && l > k {
                return d[..=l - k].iter().collect();
            }
            let pos = i as isize - (k as isize - l as isize);
            if pos >= 0 {
                d[pos as usize].to_string()
            } else {
                match slots[i] {
                    '0' => "0".into(),
                    '?' => " ".into(),
                    _ => String::new(),
                }
            }
        })
        .collect()
}

fn render_number(sec: &Section, v: f64, locale: &Locale) -> (Parts, bool) {
    let toks = &sec.toks;
    let percent = toks.iter().filter(|t| **t == Tok::Percent).count() as i32;
    let mut v = v * 100f64.powi(percent);

    // A comma before a digit of the integer part groups; one after the
    // last digit placeholder of a part divides by 1000.
    let point = toks.iter().position(|t| *t == Tok::Point);
    let int_end = point
        .or_else(|| toks.iter().position(|t| matches!(t, Tok::Exp(_))))
        .unwrap_or(toks.len());
    let mut grouping = false;
    let mut scale = 0;
    for (i, t) in toks.iter().enumerate() {
        if *t != Tok::Comma {
            continue;
        }
        let digit_after = toks[i + 1..]
            .iter()
            .take_while(|t| !matches!(t, Tok::Point | Tok::Exp(_) | Tok::Slash))
            .any(|t| matches!(t, Tok::Digit(_)));
        let digit_before = toks[..i].iter().any(|t| matches!(t, Tok::Digit(_)));
        if i < int_end && digit_after && digit_before {
            grouping = true;
        } else if digit_before {
            scale += 1;
        }
    }
    v /= 1000f64.powi(scale);

    if toks.iter().any(|t| matches!(t, Tok::Exp(_))) {
        return render_exponent(sec, v, locale);
    }
    if let Some(slash) = toks.iter().position(|t| *t == Tok::Slash)
        && toks[..slash].iter().any(|t| matches!(t, Tok::Digit(_)))
    {
        return render_fraction(sec, slash, v);
    }

    let int_slots: Vec<char> = digit_slots(&toks[..int_end]);
    let frac_slots: Vec<char> = point.map_or(Vec::new(), |p| digit_slots(&toks[p + 1..]));
    let (int, frac) = round_decimal(v, frac_slots.len());
    let nonzero = int.bytes().chain(frac.bytes()).any(|b| b != b'0');

    let int_text: Vec<String> = if grouping {
        let min = int_slots.iter().filter(|c| **c == '0').count();
        let padded = format!("{int:0>min$}");
        let mut v = vec![String::new(); int_slots.len()];
        if let Some(first) = v.first_mut() {
            *first = group(&padded, locale.group);
        }
        v
    } else {
        fill_slots(&int, &int_slots)
    };
    let mut frac_text: Vec<String> = frac.chars().map(String::from).collect();
    for i in (0..frac_slots.len()).rev() {
        if frac_text[i] != "0" {
            break;
        }
        match frac_slots[i] {
            '#' => frac_text[i].clear(),
            '?' => frac_text[i] = " ".into(),
            _ => break,
        }
    }

    let mut parts = Parts::default();
    let (mut ii, mut fi) = (0, 0);
    for (i, t) in toks.iter().enumerate() {
        match t {
            Tok::Digit(_) if point.is_none_or(|p| i < p) => {
                parts.slot(&int_text[ii]);
                ii += 1;
            }
            Tok::Digit(_) => {
                parts.slot(&frac_text[fi]);
                fi += 1;
            }
            Tok::Point => {
                // `.00` has no integer placeholder: the integer still shows.
                if int_slots.is_empty() {
                    parts.text(&int);
                }
                parts.push(locale.decimal);
            }
            Tok::Comma => {}
            other => parts.literal(other),
        }
    }
    (parts, nonzero)
}

fn digit_slots(toks: &[Tok]) -> Vec<char> {
    toks.iter()
        .filter_map(|t| match t {
            Tok::Digit(c) => Some(*c),
            _ => None,
        })
        .collect()
}

/// `0.00E+00`: the exponent a multiple of the integer placeholders
/// (`##0.0E+0` is engineering notation); zero shows every placeholder as 0.
fn render_exponent(sec: &Section, v: f64, locale: &Locale) -> (Parts, bool) {
    let toks = &sec.toks;
    let e_at = toks
        .iter()
        .position(|t| matches!(t, Tok::Exp(_)))
        .expect("checked by the caller");
    let point = toks[..e_at].iter().position(|t| *t == Tok::Point);
    let int_end = point.unwrap_or(e_at);
    let int_slots = digit_slots(&toks[..int_end]);
    let frac_slots = point.map_or(Vec::new(), |p| digit_slots(&toks[p + 1..e_at]));
    let exp_slots = digit_slots(&toks[e_at + 1..]);
    let k = int_slots.len().max(1) as i32;

    let (int, frac, exp) = match sig_digits(v) {
        None => (String::new(), "0".repeat(frac_slots.len()), 0),
        Some((_, e10)) => {
            let mut exp = e10.div_euclid(k) * k;
            loop {
                let (int, frac) = round_decimal(v / 10f64.powi(exp), frac_slots.len());
                if int.len() as i32 > k {
                    exp += k;
                    continue;
                }
                break (int, frac, exp);
            }
        }
    };
    let zero = v == 0.0;
    let slots: Vec<char> = if zero {
        vec!['0'; int_slots.len()]
    } else {
        int_slots.clone()
    };
    let int_text = fill_slots(&int, &slots);
    let exp_digits = exp.unsigned_abs().to_string();
    let exp_text = fill_slots(&exp_digits, &exp_slots);
    let mut parts = Parts::default();
    let (mut ii, mut fi, mut ei) = (0, 0, 0);
    for (i, t) in toks.iter().enumerate() {
        match t {
            Tok::Digit(_) if i < int_end => {
                parts.slot(&int_text[ii]);
                ii += 1;
            }
            Tok::Digit(_) if i < e_at => {
                parts.text(&frac[fi..fi + 1]);
                fi += 1;
            }
            Tok::Digit(_) => {
                parts.slot(&exp_text[ei]);
                ei += 1;
            }
            Tok::Point => parts.push(locale.decimal),
            Tok::Exp(plus) => {
                parts.push('E');
                if exp < 0 {
                    parts.push('-');
                } else if *plus {
                    parts.push('+');
                }
            }
            other => parts.literal(other),
        }
    }
    (
        parts,
        !zero && int.bytes().chain(frac.bytes()).any(|b| b != b'0'),
    )
}

/// `# ?/?`, `# ??/??`, `# ?/8`, `?/?`: the closest fraction whose
/// denominator has at most as many digits as its placeholders, or the
/// fixed denominator. A zero fraction leaves blanks as wide as it.
fn render_fraction(sec: &Section, slash: usize, v: f64) -> (Parts, bool) {
    let toks = &sec.toks;
    // The numerator is the last run of digit placeholders before the
    // slash; any digit placeholder before that run is the integer part.
    let num_end = toks[..slash]
        .iter()
        .rposition(|t| matches!(t, Tok::Digit(_)))
        .expect("checked by the caller")
        + 1;
    let mut num_start = num_end;
    while num_start > 0 && matches!(toks[num_start - 1], Tok::Digit(_)) {
        num_start -= 1;
    }
    let int_slots = digit_slots(&toks[..num_start]);
    let num_slots = digit_slots(&toks[num_start..num_end]);
    let den_end = toks[slash + 1..]
        .iter()
        .position(|t| !matches!(t, Tok::Digit(_)) && !is_digit_lit(t))
        .map_or(toks.len(), |p| slash + 1 + p);
    let den_toks = &toks[slash + 1..den_end];
    let fixed: Option<u64> = {
        let s: String = den_toks
            .iter()
            .filter_map(|t| match t {
                Tok::Lit(s) => Some(s.as_str()),
                _ => None,
            })
            .collect();
        s.parse().ok().filter(|d| *d > 0)
    };
    let den_slots = digit_slots(den_toks);

    let has_int = !int_slots.is_empty();
    let (mut whole, f) = if has_int {
        (v.trunc(), v.fract())
    } else {
        (0.0, v)
    };
    let (mut num, den) = match fixed {
        Some(d) => ((f * d as f64).round() as u64, d),
        None => best_fraction(f, 10u64.pow(den_slots.len().clamp(1, 3) as u32) - 1),
    };
    if num >= den && den > 0 {
        whole += (num / den) as f64;
        num %= den;
    }
    if !has_int {
        num += whole as u64 * den;
        whole = 0.0;
    }
    let (whole_digits, _) = round_decimal(whole, 0);
    let zero_frac = num == 0;
    let int_text = if zero_frac && whole_digits.is_empty() {
        let mut t = fill_slots("", &int_slots);
        if let Some(last) = t.last_mut() {
            *last = "0".into();
        }
        t
    } else {
        fill_slots(&whole_digits, &int_slots)
    };
    let num_s = num.to_string();
    let den_s = den.to_string();
    let num_text = fill_slots(&num_s, &num_slots);
    let den_width = if fixed.is_some() {
        den_s.chars().count()
    } else {
        den_slots.len()
    };

    let mut parts = Parts::default();
    let mut ii = 0;
    for t in &toks[..num_start] {
        match t {
            Tok::Digit(_) => {
                parts.slot(&int_text[ii]);
                ii += 1;
            }
            other => parts.literal(other),
        }
    }
    if zero_frac {
        // Blanks as wide as the digits and the slash they stand for.
        let num_width = num_text.concat().chars().count();
        parts
            .0
            .extend(std::iter::repeat_n(Part::Space('0'), num_width));
        parts.0.push(Part::Space('/'));
        let den_blank = den_width.max(den_s.len());
        parts
            .0
            .extend(std::iter::repeat_n(Part::Space('0'), den_blank));
    } else {
        for t in &num_text {
            parts.slot(t);
        }
        parts.push('/');
        parts.text(&den_s);
        if fixed.is_none() {
            let pad = den_width.saturating_sub(den_s.len());
            parts.0.extend(std::iter::repeat_n(Part::Space('0'), pad));
        }
    }
    for t in &toks[den_end..] {
        parts.literal(t);
    }
    let nonzero = !zero_frac || whole_digits.bytes().any(|b| b != b'0');
    (parts, nonzero)
}

fn is_digit_lit(t: &Tok) -> bool {
    matches!(t, Tok::Lit(s) if s.bytes().all(|b| b.is_ascii_digit()))
}

/// The fraction closest to `f` (0 ≤ f < 1) with a denominator up to
/// `max_den`; the smallest denominator on ties.
fn best_fraction(f: f64, max_den: u64) -> (u64, u64) {
    let mut best = (0u64, 1u64, f);
    for d in 1..=max_den {
        let n = (f * d as f64).round();
        let err = (f - n / d as f64).abs();
        if err < best.2 - 1e-12 {
            best = (n as u64, d, err);
        }
    }
    (best.0, best.1)
}

// ---------------------------------------------------------------------------
// Dates and times

/// Serials past 9999-12-31 and below 0 show as `####`.
const MAX_SERIAL_1900: f64 = 2_958_466.0;
const MAX_SERIAL_1904: f64 = MAX_SERIAL_1900 - 1462.0;

pub(crate) fn days_from_civil(y: i64, m: i64, d: i64) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let mp = (m + 9) % 12;
    let doy = (153 * mp + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

fn civil_from_days(z: i64) -> (i64, u32, u32) {
    let z = z + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z - era * 146_097;
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let m = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    (yoe + era * 400 + i64::from(m <= 2), m, d)
}

/// Year, month, day and weekday (0 = Sunday) of a whole serial. In the
/// 1900 system serial 0 is 1900-01-00 and 60 the 1900-02-29 that Lotus
/// invented; weekdays count from serial 1 as a Sunday, as Excel does.
pub(crate) fn serial_date(days: i64, date1904: bool) -> (i64, u32, u32, usize) {
    if date1904 {
        let (y, m, d) = civil_from_days(days_from_civil(1904, 1, 1) + days);
        return (y, m, d, (days + 5).rem_euclid(7) as usize);
    }
    let weekday = (days + 6).rem_euclid(7) as usize;
    let (y, m, d) = match days {
        0 => (1900, 1, 0),
        60 => (1900, 2, 29),
        1..60 => civil_from_days(days_from_civil(1899, 12, 31) + days),
        _ => civil_from_days(days_from_civil(1899, 12, 30) + days),
    };
    (y, m, d, weekday)
}

/// A `t="d"` cell's ISO 8601 text as a serial.
pub(crate) fn iso_serial(iso: &str, date1904: bool) -> Option<f64> {
    let (date, time) = iso.split_once('T').unwrap_or((iso, ""));
    let mut ymd = date.splitn(3, '-').map(|p| p.parse::<i64>().ok());
    let (y, m, d) = (ymd.next()??, ymd.next()??, ymd.next()??);
    if !(1..=12).contains(&m) || !(1..=31).contains(&d) {
        return None;
    }
    let mut secs = 0.0;
    if !time.is_empty() {
        let time = time.trim_end_matches('Z');
        let mut hms = time.splitn(3, ':');
        let h: f64 = hms.next()?.parse().ok()?;
        let mi: f64 = hms.next().unwrap_or("0").parse().ok()?;
        let s: f64 = hms.next().unwrap_or("0").parse().ok()?;
        secs = h * 3600.0 + mi * 60.0 + s;
    }
    let days = days_from_civil(y, m, d);
    let serial = if date1904 {
        days - days_from_civil(1904, 1, 1)
    } else {
        let s = days - days_from_civil(1899, 12, 30);
        if s <= 60 { s - 1 } else { s }
    };
    Some(serial as f64 + secs / 86_400.0)
}

fn pad(n: i64, width: u8) -> String {
    format!("{n:0>w$}", w = usize::from(width.min(2)).max(1))
}

fn render_date(sec: &Section, serial: f64, date1904: bool, locale: &Locale) -> Option<Vec<Part>> {
    let max = if date1904 {
        MAX_SERIAL_1904
    } else {
        MAX_SERIAL_1900
    };
    if !(0.0..max).contains(&serial) {
        return None;
    }
    // Round to the finest unit shown: whole seconds, or the fraction digits.
    let sub = sec
        .toks
        .iter()
        .filter_map(|t| match t {
            Tok::SubSec(n) => Some(*n),
            _ => None,
        })
        .max()
        .unwrap_or(0);
    let per_sec = 10i64.pow(u32::from(sub));
    let units = (serial * 86_400.0 * per_sec as f64).round() as i64;
    let total_secs = units / per_sec;
    let fraction = units % per_sec;
    let days = total_secs / 86_400;
    if days as f64 >= max {
        return None;
    }
    let secs_of_day = total_secs % 86_400;
    let (y, mo, d, wd) = serial_date(days, date1904);
    let (hour, minute, second) = (secs_of_day / 3600, secs_of_day / 60 % 60, secs_of_day % 60);
    let twelve = sec.toks.iter().any(|t| matches!(t, Tok::AmPm(_)));

    let mut parts = Parts::default();
    for t in &sec.toks {
        match t {
            Tok::Date(dt) => {
                let s = match *dt {
                    DateTok::Year(n) if n <= 2 => pad(y % 100, 2),
                    DateTok::Year(_) => format!("{y:04}"),
                    DateTok::Month(n) | DateTok::M(n) => match n {
                        1 | 2 => pad(i64::from(mo), n),
                        3 => locale.months_short[mo as usize - 1].into(),
                        5 => locale.months[mo as usize - 1]
                            .chars()
                            .next()
                            .map(String::from)
                            .unwrap_or_default(),
                        _ => locale.months[mo as usize - 1].into(),
                    },
                    DateTok::Day(n) => match n {
                        1 | 2 => pad(i64::from(d), n),
                        3 => locale.days_short[wd].into(),
                        _ => locale.days[wd].into(),
                    },
                    DateTok::Hour(n) => {
                        let h = if twelve { (hour + 11) % 12 + 1 } else { hour };
                        pad(h, n)
                    }
                    DateTok::Minute(n) => pad(minute, n),
                    DateTok::Second(n) => pad(second, n),
                    DateTok::ElapsedH(n) => pad(total_secs / 3600, n),
                    DateTok::ElapsedM(n) => pad(total_secs / 60, n),
                    DateTok::ElapsedS(n) => pad(total_secs, n),
                };
                parts.text(&s);
            }
            Tok::SubSec(n) => {
                parts.push(locale.decimal);
                let digits = format!("{fraction:0>w$}", w = usize::from(sub));
                parts.text(&digits[..usize::from(*n).min(digits.len())]);
            }
            Tok::AmPm(full) => {
                let pm = hour >= 12;
                let s = match (full, pm) {
                    (true, false) => locale.am,
                    (true, true) => locale.pm,
                    (false, false) => "A",
                    (false, true) => "P",
                };
                parts.text(s);
            }
            other => parts.literal(other),
        }
    }
    Some(parts.0)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::strings::RichText;
    use std::sync::Arc;

    fn fmt(code: &str, v: f64) -> String {
        format_value(&CellValue::Number(v), code, false, &PT_BR).plain()
    }

    #[test]
    fn rounds_like_excel() {
        assert_eq!(round_decimal(0.125, 2), (String::new(), "13".into()));
        // The file stores 18.899999999999999, the same f64 as 18.9.
        assert_eq!(round_decimal(18.9, 2), ("18".into(), "90".into()));
        assert_eq!(round_decimal(1.005, 2), ("1".into(), "01".into()));
        assert_eq!(round_decimal(999.995, 2), ("1000".into(), "00".into()));
        assert_eq!(round_decimal(0.0004, 2), (String::new(), "00".into()));
        assert_eq!(round_decimal(0.005, 2), (String::new(), "01".into()));
        assert_eq!(
            round_decimal(1e20, 0),
            ("100000000000000000000".into(), String::new())
        );
    }

    #[test]
    fn sections_and_signs() {
        assert_eq!(fmt("0.00", -0.001), "0,00");
        assert_eq!(fmt("0;(0)", -3.0), "(3)");
        assert_eq!(fmt("0;-0;\"nada\"", 0.0), "nada");
        assert_eq!(fmt("[<0]\"neg\";[=0]\"zero\";0", 5.0), "5");
        assert_eq!(fmt("[<0]\"neg\";[=0]\"zero\";0", 0.0), "zero");
        let f = format_value(&CellValue::Number(-1.0), "[Blue]0;[Red]0", false, &PT_BR);
        assert_eq!(f.color, Some(FormatColor::Red));
        assert_eq!(fmt("[Color 10]0", 1.0), "1");
    }

    #[test]
    fn text_bool_and_errors() {
        let text = CellValue::Text(Arc::new(RichText::plain("a")));
        assert_eq!(format_value(&text, "0.00", false, &PT_BR).plain(), "a");
        assert_eq!(format_value(&text, "0;0;0;@", false, &PT_BR).plain(), "a");
        assert_eq!(
            format_value(&CellValue::Bool(false), "General", false, &PT_BR).plain(),
            "FALSO"
        );
        assert_eq!(
            format_value(&CellValue::Error("#REF!".into()), "0", false, &PT_BR).plain(),
            "#REF!"
        );
    }

    #[test]
    fn dates_from_iso_and_1904() {
        let d = CellValue::Date("2025-01-21T18:05:02".into());
        assert_eq!(
            format_value(&d, "dd/mm/yyyy hh:mm:ss", false, &PT_BR).plain(),
            "21/01/2025 18:05:02"
        );
        assert_eq!(
            format_value(&d, "dd/mm/yyyy", true, &PT_BR).plain(),
            "21/01/2025"
        );
        assert_eq!(fmt("dd/mm/yyyy", 59.0), "28/02/1900");
        let f = format_value(&CellValue::Number(0.0), "dd/mm/yyyy dddd", true, &PT_BR);
        assert_eq!(f.plain(), "01/01/1904 sexta-feira");
    }

    #[test]
    fn general_shortens_to_a_width() {
        // probe-cells row 6: what Excel shows in narrow columns.
        assert_eq!(
            general_number(0.123456789, 6, &PT_BR).as_deref(),
            Some("0,1235")
        );
        assert_eq!(
            general_number(12345678.9, 5, &PT_BR).as_deref(),
            Some("1E+07")
        );
        assert_eq!(
            general_number(12345678.9, 11, &PT_BR).as_deref(),
            Some("12345678,9")
        );
        assert_eq!(general_number(-0.5, 3, &PT_BR).as_deref(), Some("-0,5"));
        assert_eq!(general_number(123456.0, 3, &PT_BR), None);
        assert_eq!(general_number(0.0, 1, &PT_BR).as_deref(), Some("0"));
    }

    #[test]
    fn fills_and_spaces_are_parts() {
        let f = format_value(&CellValue::Number(5.0), "_(* 0_)", false, &PT_BR);
        assert_eq!(
            f.parts,
            [
                Part::Space('('),
                Part::Fill(' '),
                Part::Text("5".into()),
                Part::Space(')')
            ]
        );
    }

    #[test]
    fn malformed_codes_do_not_panic() {
        for code in [
            "",
            ";",
            ";;;;;",
            "\"",
            "[",
            "\\",
            "_",
            "*",
            "0/",
            "/0",
            "?/",
            "E+",
            "0E+",
            "[h",
            "[>]0",
            "0.0.0",
            "#,##,",
            "yyyyyyyyyyyy",
            "[$",
            "mmmmmmmm",
            "0,,,,,,,,,,,,,,,,,,",
            "0%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%",
            "# ???????/???????",
        ] {
            for v in [0.0, -1.5, 1e300, -1e-300, 45678.5, 3e6] {
                let _ = fmt(code, v);
            }
        }
    }
}
