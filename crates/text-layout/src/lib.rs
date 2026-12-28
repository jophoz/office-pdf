//! Simple paragraph layout for XLSX cells and PPTX text boxes, over
//! `office-fonts` measurements: greedy line breaking at UAX #14 opportunities
//! (or PowerPoint's or Excel's, [`BreakRules`]), alignment (with justification),
//! indents, paragraph spacing and line spacing, with advances exact or on
//! PowerPoint's grid ([`Span::advance_grid`]) or Excel's 600-dpi pixels
//! ([`Span::device_widths`]).
//!
//! This is not Word's layout engine (docxide-pdf `pdf/layout.rs`): there are
//! no floats, grids or CJK compression. Where Excel and PowerPoint
//! differ, the converters choose through [`ParagraphStyle`], [`LineBox`] and
//! the `wrap` flag.
//!
//! Coordinates: [`layout`] measures down from the paragraph's top edge;
//! [`draw_paragraph`] converts to PDF space (y up).

use std::collections::{HashMap, HashSet};
use std::ops::Range;

use office_fonts::FontEntry;
use pdf_out::canvas::{Content, TjItem};
use pdf_writer::types::TextRenderingMode;
use pdf_writer::{Name, Str};
use unicode_linebreak::{BreakOpportunity, linebreaks};

/// Tolerance when checking whether a line fits, against float noise in
/// summed widths.
const FIT_EPSILON: f32 = 0.01;

/// Arial's hhea box per em (ascender 1854, descender 434, lineGap 67 of
/// 2048 units), for a font with no measured metrics: the standard-14
/// Helvetica that stands in for it is metric-compatible with Arial.
const UNMEASURED_ASCENT: f32 = 1854.0 / 2048.0;
const UNMEASURED_LINE: f32 = (1854.0 + 434.0 + 67.0) / 2048.0;

/// The vertical extent a run of text takes in a line, in points: `ascent`
/// above the baseline and `descent` (including any line gap) below it.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct LineBox {
    pub ascent: f32,
    pub descent: f32,
}

impl LineBox {
    /// The font file's own line box (hhea or OS/2, as `office-fonts`
    /// measures it, without Word's East Asian leading) at `size` points.
    pub fn from_font(font: &FontEntry, size: f32) -> Self {
        let line = font
            .plain_line_h_ratio
            .or(font.line_h_ratio)
            .unwrap_or(UNMEASURED_LINE);
        let ascent = font
            .plain_ascender_ratio
            .or(font.ascender_ratio)
            .unwrap_or(UNMEASURED_ASCENT);
        Self {
            ascent: ascent * size,
            descent: (line - ascent) * size,
        }
    }

    /// PowerPoint's single line: 1.2 × `size`, split at `split`, the share
    /// above the baseline of the font's metrics ([`office_split`]). Measured with Arial and Times New Roman at 20 pt
    /// (first baselines 19.46 and 19.34 pt under the box top, 24 pt apart)
    /// and Calibri at 18 pt (16.81: its `usWin` split, 0.78, not its hhea
    /// 0.75); docs/MEASUREMENTS.md.
    pub fn office(size: f32, split: f32) -> Self {
        let line = OFFICE_LINE * size;
        Self {
            ascent: line * split,
            descent: line * (1.0 - split),
        }
    }

    pub fn height(&self) -> f32 {
        self.ascent + self.descent
    }
}

/// PowerPoint's single line spacing in ems, whatever the font.
const OFFICE_LINE: f32 = 1.2;

/// The share of a line above the baseline in [`LineBox::office`], from the
/// font's metrics ([`office_fonts::metrics::line_split`]), read once (cache
/// it per font) from its file or from the copy the document embeds. Arial's
/// when the font has neither.
pub fn office_split(font: &FontEntry) -> f32 {
    let measured = match (&font.font_path, &font.embedded_data) {
        (Some(path), _) => office_fonts::metrics::file_line_split(path, font.face_index),
        (None, Some(data)) => office_fonts::metrics::data_line_split(data, font.face_index),
        (None, None) => None,
    };
    measured.unwrap_or(UNMEASURED_SPLIT)
}

/// Arial's ascent / (ascent + descent) (its hhea and Windows metrics agree).
const UNMEASURED_SPLIT: f32 = 1854.0 / (1854.0 + 434.0);

/// A run of text in one font, size and colour.
#[derive(Clone)]
pub struct Span<'a> {
    pub text: &'a str,
    pub font: &'a FontEntry,
    /// Font size in points.
    pub size: f32,
    pub color: [u8; 3],
    pub line_box: LineBox,
    /// Apply the font's kerning pairs: Excel never does in cells,
    /// PowerPoint from a size on ([`powerpoint_kerns`]).
    pub kern: bool,
    /// Extra space after every character, in points (DrawingML `spc`;
    /// drawn with `Tc`).
    pub letter_spacing: f32,
    /// How far the text sits above the line's baseline, in points
    /// (superscript; negative for subscript). The line box is the caller's:
    /// shift it with the text.
    pub rise: f32,
    /// Units per point that every glyph advance and kerning move is rounded
    /// to: PowerPoint lays text out in its 576-dpi master units
    /// ([`POWERPOINT_ADVANCE_GRID`]). None: exact advances.
    pub advance_grid: Option<f32>,
    /// The line box of the face that draws the span when it is not the one
    /// `line_box` comes from: PowerPoint's rescue face. The line keeps the
    /// height of the `line_box`es but splits it as the tallest ascent and
    /// descent of both kinds of box do ([`POWERPOINT_FACE_SHIFT_GRID`]).
    pub face_box: Option<LineBox>,
    /// Excel's advances, as GDI gives them: the font's hinted advances at
    /// this size in [`Span::advance_grid`] units by character (the `hdmx`
    /// record for the size's ppem, empty when the font has none), and every
    /// other advance the outline's rounded to the grid
    /// (docs/MEASUREMENTS.md "Avanços no Excel"). None: PowerPoint's, the
    /// PDF width rounded.
    pub device_widths: Option<&'a HashMap<char, u8>>,
    /// Measured but not drawn: Excel's `_x` number format blank, as wide as
    /// the character.
    pub hidden: bool,
    /// Points of advance after the span's last character, unless the next
    /// span has some too, and at the end of a line that ends in the span:
    /// Excel's italic overhang (docs/MEASUREMENTS.md "Itálico no Excel").
    pub overhang: f32,
    /// The caller has set the fill (a pattern, an opacity), the stroke and
    /// the text rendering mode: [`draw_paragraph`] leaves them.
    pub inked: bool,
}

/// PowerPoint's layout grid: 8 units per point (576 dpi). Each advance
/// rounds to it (`pptx/probe-advance-grid`, docs/MEASUREMENTS.md "Avanços
/// no PowerPoint").
pub const POWERPOINT_ADVANCE_GRID: f32 = 8.0;

impl<'a> Span<'a> {
    /// Black, unkerned, with the font's own line box.
    pub fn new(text: &'a str, font: &'a FontEntry, size: f32) -> Self {
        Self {
            text,
            font,
            size,
            color: [0, 0, 0],
            line_box: LineBox::from_font(font, size),
            kern: false,
            letter_spacing: 0.0,
            rise: 0.0,
            advance_grid: None,
            face_box: None,
            device_widths: None,
            hidden: false,
            overhang: 0.0,
            inked: false,
        }
    }
}

/// `text` cut where `primary` lacks a character one of the `rescue` faces
/// draws: each piece with the index of the face that draws it, None for
/// `primary`. A character no face draws stays with `primary`.
pub fn rescue_pieces<'t>(
    text: &'t str,
    primary: &FontEntry,
    rescue: &[(FontEntry, HashSet<char>)],
) -> Vec<(&'t str, Option<usize>)> {
    let face_of = |c: char| {
        if !primary.missing_chars.contains(&c) {
            return None;
        }
        rescue.iter().position(|(_, chars)| chars.contains(&c))
    };
    let mut out: Vec<(&'t str, Option<usize>)> = Vec::new();
    let mut start = 0;
    let mut current = None;
    for (i, c) in text.char_indices() {
        let face = face_of(c);
        if i > start && face != current {
            out.push((&text[start..i], current));
            start = i;
        }
        current = face;
    }
    if start < text.len() || out.is_empty() {
        out.push((&text[start..], current));
    }
    out
}

/// Whether PowerPoint kerns a run of `sz` (`a:rPr sz`) with kerning from
/// `kern` (`a:rPr kern`, as inherited: 1200 in the default text styles),
/// both in hundredths of a point: from that size up, and never at 0.
/// Measured with Calibri at 10, 24 and 40 pt (docs/MEASUREMENTS.md,
/// "Kerning"): `kern` 2400 kerns at 24 pt, 3000 does not, 1200 does not at
/// 10 pt.
pub fn powerpoint_kerns(sz: u32, kern: u32) -> bool {
    kern > 0 && sz >= kern
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum Align {
    #[default]
    Left,
    Center,
    Right,
    /// Stretch the spaces of every line but the last and those ending in a
    /// hard break.
    Justify,
    /// Stretch every line, the last too, between all its characters.
    Distribute,
}

/// How text sits at a tab stop.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum TabAlign {
    #[default]
    Left,
    Center,
    Right,
    /// The decimal comma at the stop; text without one ends there.
    Decimal,
}

/// A paragraph's tab stops, measured from the box's left edge
/// (`pptx/probe-text-layout`, docs/MEASUREMENTS.md "Tabulações"): the next
/// of `stops`, the left indent while before it, and past the last stop the
/// multiples of `default`.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Tabs<'a> {
    pub stops: &'a [(f32, TabAlign)],
    pub default: f32,
}

impl Tabs<'_> {
    /// The stop a tab at `at` moves to, `indent` being the paragraph's left
    /// indent.
    fn next(&self, at: f32, indent: f32) -> (f32, TabAlign) {
        let past = at + FIT_EPSILON;
        let own = self
            .stops
            .iter()
            .filter(|(p, _)| *p > past)
            .min_by(|a, b| a.0.total_cmp(&b.0));
        let margin = (indent > past).then_some((indent, TabAlign::Left));
        let near = match (own, margin) {
            (Some(&o), Some(m)) if o.0 <= m.0 => Some(o),
            (_, Some(m)) => Some(m),
            (o, None) => o.copied(),
        };
        near.unwrap_or_else(|| {
            let step = self.default.max(1.0);
            (((past / step).floor() + 1.0) * step, TabAlign::Left)
        })
    }
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum LineSpacing {
    /// A multiple of the line's natural height (1.0 = single).
    Multiple(f32),
    /// Exactly this many points.
    Exact(f32),
    /// The natural height, but at least this many points.
    AtLeast(f32),
}

impl Default for LineSpacing {
    fn default() -> Self {
        Self::Multiple(1.0)
    }
}

#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct ParagraphStyle<'a> {
    pub align: Align,
    pub indent_left: f32,
    pub indent_right: f32,
    /// Added to the first line's indent; negative for a hanging indent.
    pub first_line: f32,
    pub space_before: f32,
    pub space_after: f32,
    pub line_spacing: LineSpacing,
    /// Where a line taller than its natural box puts its baseline, as a
    /// fraction of the line's height from its top. None: the extra height
    /// goes above the text (the descent stays at the bottom), which is also
    /// what PowerPoint does for lines at or below their natural height.
    /// PowerPoint: `Some(0.75)` (`POWERPOINT_TALL_LINE_BASELINE`), which
    /// also keeps the baseline of a line shorter than its natural box from
    /// rising above that fraction.
    pub tall_line_baseline: Option<f32>,
    /// Where a line may break.
    pub breaks: BreakRules,
    /// Count the spaces that end a line in its width, for alignment. Off,
    /// they hang past the edge (a wrapped line in Excel, PowerPoint); on, a
    /// line of Excel text that does not wrap ("Centro   " right aligned
    /// ends three spaces short of the edge: `xlsx/probe-center`,
    /// docs/MEASUREMENTS.md "Desenho das células").
    pub count_trailing_spaces: bool,
    /// None: a tab is as wide as a space.
    pub tabs: Option<Tabs<'a>>,
}

/// Where a line may break, besides mandatory breaks.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum BreakRules {
    /// The Unicode line breaking algorithm (UAX #14).
    #[default]
    Unicode,
    /// PowerPoint's: between Latin letters, digits and punctuation, only
    /// after spaces and after a hyphen or dash (`-`, `–`, `—`), also
    /// between digits ("1234-|5678"), never after `/`, `!`, `?`, `}`, `|`
    /// or `…`, nor before `—` (`pptx/probe-line-breaks`, docs/MEASUREMENTS.md
    /// "Quebra de linha no PowerPoint"). Other scripts keep UAX #14.
    PowerPoint,
    /// Excel's, in wrapped cells: as PowerPoint's, but `-` is the only dash
    /// ("aaaa-|bbbb", "1234-|5678"; never after `–` or `—`:
    /// `xlsx/probe-line-breaks`, docs/MEASUREMENTS.md "Quebra de texto no
    /// Excel").
    Excel,
}

/// The dashes a line may break after under `rules`.
fn is_break_dash(c: char, rules: BreakRules) -> bool {
    match rules {
        BreakRules::Unicode => false,
        BreakRules::PowerPoint => matches!(c, '-' | '\u{2013}' | '\u{2014}'),
        BreakRules::Excel => c == '-',
    }
}

/// Latin, Greek and Cyrillic letters, digits, Latin punctuation and the
/// general punctuation and symbol blocks: where PowerPoint's and Excel's
/// rules were measured.
fn is_western(c: char) -> bool {
    (c as u32) < 0x0590 || ('\u{2000}'..='\u{2BFF}').contains(&c)
}

/// The break opportunities of `text` under `rules`: (end of the segment,
/// mandatory).
fn break_opportunities(text: &str, rules: BreakRules) -> Vec<(usize, bool)> {
    let unicode = linebreaks(text).map(|(at, o)| (at, o == BreakOpportunity::Mandatory));
    if rules == BreakRules::Unicode {
        return unicode.collect();
    }
    let before = |at: usize| text[..at].chars().next_back();
    let after = |at: usize| text[at..].chars().next();
    let powerpoint = |at: usize| {
        let (Some(b), Some(a)) = (before(at), after(at)) else {
            return true;
        };
        if !(is_western(b) && is_western(a)) {
            return true;
        }
        b.is_whitespace() || is_break_dash(b, rules)
    };
    let mut out: Vec<(usize, bool)> = Vec::new();
    // A dash between letters or digits, which UAX #14 keeps from breaking
    // before a digit.
    let dashes = text.char_indices().filter_map(|(i, c)| {
        let end = i + c.len_utf8();
        let joined = before(i).is_some_and(char::is_alphanumeric)
            && after(end).is_some_and(|a| !a.is_whitespace());
        (is_break_dash(c, rules) && joined).then_some(end)
    });
    let mut dashes = dashes.peekable();
    for (at, mandatory) in unicode {
        while let Some(&d) = dashes.peek().filter(|&&d| d < at) {
            out.push((d, false));
            dashes.next();
        }
        if dashes.peek() == Some(&at) {
            dashes.next();
        }
        if mandatory || powerpoint(at) {
            out.push((at, mandatory));
        }
    }
    out
}

/// PowerPoint's baseline in a line taller than its natural one: 0.9 em of a
/// 1.2 em line, font-independent. Measured at 110%, 120%, 150%, 200% and
/// exactly 30 pt, Arial and Times New Roman (docs/MEASUREMENTS.md). In a
/// shorter line the baseline sits a natural descent above the bottom, but
/// never above this fraction (Calibri at 80 % and Calibri and Arial at 70 %
/// down to 50 %).
// Note for converters: PowerPoint skips the first paragraph's spcBef at the
// top of a text box (same measurement); pass `space_before: 0` for it.
pub const POWERPOINT_TALL_LINE_BASELINE: f32 = 0.75;

/// A piece of one span drawn at one place.
#[derive(Clone, Debug, PartialEq)]
pub struct Fragment {
    /// Index into the spans given to [`layout`].
    pub span: usize,
    /// Byte range of the span's text to draw (trailing whitespace and line
    /// breaks left out).
    pub range: Range<usize>,
    /// From the paragraph's left edge.
    pub x: f32,
    pub width: f32,
    /// Extra space after each character ([`Align::Distribute`]).
    pub spread: f32,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Line {
    pub fragments: Vec<Fragment>,
    /// Width of the text, trailing whitespace excluded unless the style
    /// counts it (`ParagraphStyle::count_trailing_spaces`).
    pub width: f32,
    /// Top of the line, down from the paragraph's top edge.
    pub top: f32,
    /// Baseline, down from the paragraph's top edge.
    pub baseline: f32,
    pub height: f32,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Paragraph {
    pub lines: Vec<Line>,
    /// Including the space before and after.
    pub height: f32,
}

impl Paragraph {
    /// The horizontal extent of the drawn text, from the paragraph's left
    /// edge: (left, right). Text can start left of zero (a centred or
    /// right-aligned line wider than the box) or end past the width.
    pub fn extent(&self) -> Option<(f32, f32)> {
        self.lines
            .iter()
            .flat_map(|l| l.fragments.iter())
            .filter(|f| !f.range.is_empty())
            .map(|f| (f.x, f.x + f.width))
            .reduce(|(l0, r0), (l1, r1)| (l0.min(l1), r0.max(r1)))
    }
}

/// A piece of a segment within one span.
#[derive(Clone, Debug)]
struct Piece {
    span: usize,
    /// Byte range in the span's text, trailing whitespace included.
    range: Range<usize>,
    /// Bytes of `range` that are drawn (trailing whitespace excluded).
    drawn_len: usize,
    visible: f32,
    trailing: f32,
    /// [`Span::overhang`], where the piece ends its span and the next span
    /// has none. It follows the drawn text, before the trailing whitespace.
    overhang: f32,
}

/// What a line may end after: a UAX #14 segment, or a single character of
/// one too wide for any line.
#[derive(Clone, Debug)]
struct Atom {
    pieces: Vec<Piece>,
    /// Width up to the trailing whitespace.
    visible: f32,
    /// The trailing whitespace's width.
    trailing: f32,
    /// Ends in a line break character.
    hard_break: bool,
    /// A tab character, as wide as `visible` once placed.
    tab: bool,
}

fn is_line_break(ch: char) -> bool {
    matches!(
        ch,
        '\n' | '\r' | '\u{0B}' | '\u{0C}' | '\u{85}' | '\u{2028}' | '\u{2029}'
    )
}

fn is_trailing_space(ch: char) -> bool {
    matches!(ch, ' ' | '\t' | '\u{3000}') || is_line_break(ch)
}

/// Width of whitespace that may hang past the line end, a tab as a space.
fn space_width(span: &Span, text: &str) -> f32 {
    text.chars()
        .map(|ch| match ch {
            '\t' => snap(span, span.font.space_width(span.size) + span.letter_spacing),
            ch if is_line_break(ch) => 0.0,
            ch => on_grid(
                span,
                ch,
                span.font.char_width_1000(ch) * span.size / 1000.0 + span.letter_spacing,
            ),
        })
        .sum()
}

/// `width` rounded to the span's advance grid.
fn snap(span: &Span, width: f32) -> f32 {
    match span.advance_grid {
        Some(g) if g > 0.0 => (width * g).round() / g,
        _ => width,
    }
}

/// The advance `width` of `ch` on the span's grid: its hinted width when
/// the span has them ([`Span::device_widths`]) plus the letter spacing,
/// else `width` rounded.
fn on_grid(span: &Span, ch: char, width: f32) -> f32 {
    if let (Some(widths), Some(g)) = (span.device_widths, span.advance_grid)
        && g > 0.0
        && let Some(&w) = widths.get(&ch)
    {
        return f32::from(w) / g + span.letter_spacing;
    }
    snap(span, width)
}

/// The advance of the one character `ch` on the span's grid. With
/// [`Span::device_widths`] (Excel), the outline's own advance rounded, not
/// the PDF width (rounded to thousandths of an em first; the TJ
/// adjustments make up the gap); without (PowerPoint), the PDF width.
fn grid_advance(span: &Span, ch: &str) -> f32 {
    let mut chars = ch.chars();
    match (chars.next(), chars.next(), span.device_widths) {
        (Some(c), None, Some(_)) => on_grid(
            span,
            c,
            span.font.char_width_1000(c) * span.size / 1000.0 + span.letter_spacing,
        ),
        _ => snap(span, pen_advance(span, ch)),
    }
}

/// The advance of `ch` as drawn before kerning: its width in the PDF's
/// font dictionary plus the letter spacing (`Tc`).
fn pen_advance(span: &Span, ch: &str) -> f32 {
    let w: f32 = ch.chars().map(|c| span.font.pen_width_1000(c)).sum();
    w * span.size / 1000.0 + span.letter_spacing
}

/// Width of `text` as [`draw_paragraph`] draws it: the widths the PDF's
/// font dictionary holds (`FontEntry::pen_width_1000`) plus the kerning
/// adjustments of [`kern_moves`].
fn measure(span: &Span, text: &str) -> f32 {
    if span.advance_grid.is_some() {
        return kern_moves(span, text)
            .map(|(ch, adjust)| grid_advance(span, ch) + snap(span, -adjust * span.size / 1000.0))
            .sum();
    }
    let advances: f32 = text.chars().map(|ch| span.font.pen_width_1000(ch)).sum();
    let adjusts: f32 = kern_moves(span, text).map(|(_, adjust)| adjust).sum();
    (advances - adjusts) * span.size / 1000.0 + span.letter_spacing * text.chars().count() as f32
}

/// Each character of `text` with the TJ adjustment its pair kerning puts
/// before it, zero when the span is not kerned. TJ subtracts: a negative
/// kern (tighter) is a positive adjustment.
fn kern_moves<'a>(span: &'a Span, text: &'a str) -> impl Iterator<Item = (&'a str, f32)> + 'a {
    let mut prev: Option<char> = None;
    text.char_indices().map(move |(i, ch)| {
        let kern = match prev {
            Some(p) if span.kern => span.font.kern_1000(p, ch),
            _ => 0.0,
        };
        prev = Some(ch);
        (&text[i..i + ch.len_utf8()], -kern)
    })
}

/// Shows `text` with its kerning as TJ adjustments, or as a plain Tj when
/// no pair applies.
fn show_kerned(content: &mut Content, span: &Span, text: &str) {
    let mut items = Vec::new();
    let mut start = 0;
    let mut at = 0;
    // On a grid, each move also takes the previous glyph's rounding.
    let mut prev: Option<&str> = None;
    for (ch, kern_adjust) in kern_moves(span, text) {
        let adjust = match (span.advance_grid, prev) {
            (Some(_), Some(p)) if span.size > 0.0 => {
                let pen = pen_advance(span, p);
                let wanted = grid_advance(span, p) + snap(span, -kern_adjust * span.size / 1000.0);
                let tj = (pen - wanted) * 1000.0 / span.size;
                if tj.abs() < 1e-3 { 0.0 } else { tj }
            }
            _ => kern_adjust,
        };
        prev = Some(ch);
        if adjust != 0.0 {
            items.push(TjItem::Text(span.font.encode(&text[start..at])));
            items.push(TjItem::Adjust(adjust));
            start = at;
        }
        at += ch.len();
    }
    if items.is_empty() {
        content.show(Str(&span.font.encode(text)));
    } else {
        items.push(TjItem::Text(span.font.encode(&text[start..])));
        content.show_array(&items);
    }
}

/// A piece of `span` covering `range`, split into drawn text and trailing
/// whitespace.
fn piece(spans: &[Span], span: usize, range: Range<usize>) -> Piece {
    let s = &spans[span];
    let text = &s.text[range.clone()];
    let drawn = text.trim_end_matches(is_trailing_space);
    let ends_group =
        range.end == s.text.len() && spans.get(span + 1).is_none_or(|next| next.overhang <= 0.0);
    Piece {
        span,
        drawn_len: drawn.len(),
        visible: measure(s, drawn),
        trailing: space_width(s, &text[drawn.len()..]),
        overhang: if ends_group { s.overhang.max(0.0) } else { 0.0 },
        range,
    }
}

fn atom(pieces: Vec<Piece>, hard_break: bool) -> Atom {
    // Whitespace counts as trailing only after the last drawn text.
    let last_drawn = pieces.iter().rposition(|p| p.drawn_len > 0);
    let (mut visible, mut trailing) = (0.0, 0.0);
    for (i, p) in pieces.iter().enumerate() {
        let (v, t) = (p.visible + p.overhang, p.trailing);
        if last_drawn.is_some_and(|l| i < l) {
            visible += v + t;
        } else if Some(i) == last_drawn {
            visible += v;
            trailing += t;
        } else {
            trailing += v + t;
        }
    }
    Atom {
        pieces,
        visible,
        trailing,
        hard_break,
        tab: false,
    }
}

/// `atoms` with every tab character in an atom of its own.
fn split_tabs(spans: &[Span], atoms: Vec<Atom>) -> Vec<Atom> {
    let mut out = Vec::with_capacity(atoms.len());
    for a in atoms {
        let text = |p: &Piece| &spans[p.span].text[p.range.clone()];
        if !a.pieces.iter().any(|p| text(p).contains('\t')) {
            out.push(a);
            continue;
        }
        let mut held: Vec<Piece> = Vec::new();
        for p in &a.pieces {
            let mut start = p.range.start;
            for (i, _) in text(p).match_indices('\t') {
                let at = p.range.start + i;
                if at > start {
                    held.push(piece(spans, p.span, start..at));
                }
                if !held.is_empty() {
                    out.push(atom(std::mem::take(&mut held), false));
                }
                out.push(Atom {
                    trailing: 0.0,
                    tab: true,
                    ..atom(vec![piece(spans, p.span, at..at + 1)], false)
                });
                start = at + 1;
            }
            if start < p.range.end {
                held.push(piece(spans, p.span, start..p.range.end));
            }
        }
        if !held.is_empty() {
            out.push(atom(held, a.hard_break));
        }
    }
    out
}

/// The text after a tab, up to the next tab or line break, as an aligned
/// stop places it: its width, and the width before its decimal comma.
fn tabbed_width(spans: &[Span], following: &std::collections::VecDeque<Atom>) -> (f32, f32) {
    let (mut width, mut pending) = (0.0, 0.0);
    let mut comma = None;
    for a in following {
        if a.tab {
            break;
        }
        for p in &a.pieces {
            let drawn = &spans[p.span].text[p.range.start..p.range.start + p.drawn_len];
            if comma.is_none()
                && let Some(i) = drawn.rfind(',')
            {
                comma = Some(width + pending + measure(&spans[p.span], &drawn[..i]));
            }
        }
        width += pending + a.visible;
        pending = a.trailing;
        if a.hard_break {
            break;
        }
    }
    (width, comma.unwrap_or(width))
}

/// The text split at its break opportunities.
fn segments(spans: &[Span], rules: BreakRules) -> Vec<Atom> {
    let text: String = spans.iter().map(|s| s.text).collect();
    let mut starts = Vec::with_capacity(spans.len());
    let mut at = 0;
    for s in spans {
        starts.push(at);
        at += s.text.len();
    }
    let mut out = Vec::new();
    let mut prev = 0;
    for (end, mandatory) in break_opportunities(&text, rules) {
        if end == prev {
            continue;
        }
        let pieces = (0..spans.len())
            .filter_map(|i| {
                let (s0, s1) = (starts[i], starts[i] + spans[i].text.len());
                let (a, b) = (prev.max(s0), end.min(s1));
                (a < b).then(|| piece(spans, i, a - s0..b - s0))
            })
            .collect();
        let hard_break = mandatory && text[prev..end].ends_with(is_line_break);
        out.push(atom(pieces, hard_break));
        prev = end;
    }
    out
}

/// One atom per character of `atom`, its trailing whitespace on the last.
fn split_chars(spans: &[Span], atom_in: &Atom) -> Vec<Atom> {
    let mut out: Vec<Atom> = Vec::new();
    for p in &atom_in.pieces {
        let text = &spans[p.span].text[p.range.clone()];
        for (i, ch) in text[..p.drawn_len].char_indices() {
            let start = p.range.start + i;
            out.push(atom(
                vec![piece(spans, p.span, start..start + ch.len_utf8())],
                false,
            ));
        }
        if p.drawn_len < text.len() {
            let tail = p.range.start + p.drawn_len..p.range.end;
            match out.last_mut() {
                Some(last) => {
                    let mut pieces = std::mem::take(&mut last.pieces);
                    // The last character's piece takes the whitespace after it.
                    match pieces.last_mut() {
                        Some(lp) if lp.span == p.span && lp.range.end == tail.start => {
                            *lp = piece(spans, p.span, lp.range.start..tail.end);
                        }
                        _ => pieces.push(piece(spans, p.span, tail)),
                    }
                    *last = atom(pieces, false);
                }
                None => out.push(atom(vec![piece(spans, p.span, tail)], false)),
            }
        }
    }
    if let Some(last) = out.last_mut() {
        last.hard_break = atom_in.hard_break;
    }
    out
}

/// Lay `spans` out as one paragraph `width` points wide. With `wrap` false,
/// lines end only at line break characters and may run past the width
/// (Excel's overflowing cells); alignment still uses the width.
pub fn layout(spans: &[Span], width: f32, wrap: bool, style: &ParagraphStyle<'_>) -> Paragraph {
    let mut lines: Vec<Vec<Atom>> = Vec::new();
    let avail = |line: usize| {
        let first = if line == 0 { style.first_line } else { 0.0 };
        width - style.indent_left - style.indent_right - first
    };
    let mut current: Vec<Atom> = Vec::new();
    // Width of the atoms in `current`, trailing whitespace included.
    let mut used = 0.0;
    let mut atoms = segments(spans, style.breaks);
    if style.tabs.is_some() {
        atoms = split_tabs(spans, atoms);
    }
    let mut queue: std::collections::VecDeque<Atom> = atoms.into();
    while let Some(mut a) = queue.pop_front() {
        let room = avail(lines.len());
        if a.tab
            && let Some(tabs) = &style.tabs
        {
            let first = if lines.is_empty() {
                style.first_line
            } else {
                0.0
            };
            let at = style.indent_left + first + used;
            let (stop, align) = tabs.next(at, style.indent_left);
            let (all, whole) = match align {
                TabAlign::Left => (0.0, 0.0),
                _ => tabbed_width(spans, &queue),
            };
            let before = match align {
                TabAlign::Left => 0.0,
                TabAlign::Center => all / 2.0,
                TabAlign::Right => all,
                TabAlign::Decimal => whole,
            };
            a.visible = (stop - at - before).max(0.0);
            for p in &mut a.pieces {
                (p.visible, p.trailing) = (a.visible, 0.0);
            }
        }
        let fits = !wrap || used + a.visible <= room + FIT_EPSILON;
        if !fits && !current.is_empty() {
            lines.push(std::mem::take(&mut current));
            used = 0.0;
            queue.push_front(a);
            continue;
        }
        if !fits && a.pieces.iter().map(|p| p.drawn_len).sum::<usize>() > 1 {
            // Too wide for an empty line: break it between characters.
            let chars = split_chars(spans, &a);
            if chars.len() > 1 {
                for c in chars.into_iter().rev() {
                    queue.push_front(c);
                }
                continue;
            }
        }
        used += a.visible + a.trailing;
        let hard = a.hard_break;
        current.push(a);
        if hard {
            lines.push(std::mem::take(&mut current));
            used = 0.0;
        }
    }
    // Text ending in a line break gets the empty line after it, as in Excel
    // and PowerPoint; so does a paragraph of empty spans.
    let ends_in_break = lines
        .last()
        .is_some_and(|l| l.last().is_some_and(|a| a.hard_break));
    if !current.is_empty() || ends_in_break || (lines.is_empty() && !spans.is_empty()) {
        lines.push(current);
    }

    let mut top = style.space_before;
    let count = lines.len();
    let mut out = Vec::with_capacity(count);
    for (i, atoms) in lines.into_iter().enumerate() {
        let line = place_line(spans, &atoms, i, count, top, avail(i), style);
        top += line.height;
        out.push(line);
    }
    Paragraph {
        lines: out,
        height: top + style.space_after,
    }
}

/// How finely PowerPoint moves the baseline of a line that a rescue face
/// draws in: whole 600-dpi dots, 12 per 100 points
/// (`pptx/probe-fallback-line`, docs/MEASUREMENTS.md "Fonte para o que
/// falta").
pub const POWERPOINT_FACE_SHIFT_GRID: f32 = 600.0 / 72.0;

/// The line box of a line: the tallest ascent and descent of the spans it
/// holds, or of the span its empty text sits in. With [`Span::face_box`]es
/// the height stays and the baseline moves to split it as the tallest
/// ascent and descent of all the boxes do, by whole
/// [`POWERPOINT_FACE_SHIFT_GRID`] dots.
fn line_box(spans: &[Span], atoms: &[Atom], line: usize) -> LineBox {
    let mut used = atoms.iter().flat_map(|a| a.pieces.iter().map(|p| p.span));
    let lined: Vec<&Span> = match used.next() {
        Some(first) => std::iter::once(first)
            .chain(used)
            .filter_map(|i| spans.get(i))
            .collect(),
        // An empty line: after a break, the last span's; else the first's.
        None if line > 0 => spans.last().into_iter().collect(),
        None => spans.first().into_iter().collect(),
    };
    let tallest = |boxes: &mut dyn Iterator<Item = LineBox>| {
        boxes.fold(
            LineBox {
                ascent: 0.0,
                descent: 0.0,
            },
            |acc, b| LineBox {
                ascent: acc.ascent.max(b.ascent),
                descent: acc.descent.max(b.descent),
            },
        )
    };
    let natural = tallest(&mut lined.iter().map(|s| s.line_box));
    if lined.iter().all(|s| s.face_box.is_none()) {
        return natural;
    }
    let all = tallest(
        &mut lined
            .iter()
            .flat_map(|s| std::iter::once(s.line_box).chain(s.face_box)),
    );
    let height = natural.height();
    if all.height() <= 0.0 {
        return natural;
    }
    let shift = natural.ascent - height * all.ascent / all.height();
    let shift = (shift * POWERPOINT_FACE_SHIFT_GRID).round() / POWERPOINT_FACE_SHIFT_GRID;
    LineBox {
        ascent: natural.ascent - shift,
        descent: natural.descent + shift,
    }
}

fn place_line(
    spans: &[Span],
    atoms: &[Atom],
    index: usize,
    count: usize,
    top: f32,
    avail: f32,
    style: &ParagraphStyle,
) -> Line {
    let natural = line_box(spans, atoms, index);
    let height = match style.line_spacing {
        LineSpacing::Multiple(m) => natural.height() * m,
        LineSpacing::Exact(h) => h,
        LineSpacing::AtLeast(h) => natural.height().max(h),
    };
    let baseline = match style.tall_line_baseline {
        Some(at) if height > natural.height() + FIT_EPSILON => top + height * at,
        Some(at) if height < natural.height() - FIT_EPSILON => {
            top + (height - natural.descent).max(height * at)
        }
        _ => top + height - natural.descent,
    };

    let width = match atoms.split_last() {
        Some((last, rest)) => {
            let counts_end = style.count_trailing_spaces && !last.hard_break;
            let end = if counts_end { last.trailing } else { 0.0 };
            // A line that ends inside a span with an overhang has it too.
            let overhang = last.pieces.last().map_or(0.0, |p| {
                if p.overhang > 0.0 {
                    0.0
                } else {
                    spans[p.span].overhang.max(0.0)
                }
            });
            rest.iter().map(|a| a.visible + a.trailing).sum::<f32>() + last.visible + end + overhang
        }
        None => 0.0,
    };
    let extra = avail - width;
    let last_line = index + 1 == count || atoms.last().is_some_and(|a| a.hard_break);
    let gaps = atoms.split_last().map_or(0, |(_, rest)| {
        rest.iter().filter(|a| a.trailing > 0.0).count()
    });
    let (shift, gap_extra) = match style.align {
        Align::Left => (0.0, 0.0),
        Align::Center => (extra / 2.0, 0.0),
        Align::Right => (extra, 0.0),
        Align::Justify if !last_line && gaps > 0 && extra > 0.0 => (0.0, extra / gaps as f32),
        Align::Justify | Align::Distribute => (0.0, 0.0),
    };
    // The characters that show, and the spaces between them.
    let count_chars = |p: &Piece, len: usize| {
        let text = &spans[p.span].text[p.range.clone()];
        text[..len.min(text.len())].chars().count()
    };
    let spread = match (style.align, atoms.split_last()) {
        (Align::Distribute, Some((last, rest))) if extra > 0.0 => {
            let whole = rest.iter().flat_map(|a| &a.pieces);
            let chars = whole.map(|p| count_chars(p, usize::MAX)).sum::<usize>()
                + last
                    .pieces
                    .iter()
                    .map(|p| count_chars(p, p.drawn_len))
                    .sum::<usize>();
            if chars > 1 {
                extra / (chars - 1) as f32
            } else {
                0.0
            }
        }
        _ => 0.0,
    };
    let indent = style.indent_left + if index == 0 { style.first_line } else { 0.0 };

    let mut x = indent + shift;
    let mut fragments = Vec::new();
    for (i, a) in atoms.iter().enumerate() {
        for p in &a.pieces {
            fragments.push(Fragment {
                span: p.span,
                range: p.range.start..p.range.start + p.drawn_len,
                x,
                width: p.visible,
                spread,
            });
            x += p.visible + p.overhang + p.trailing;
            if spread > 0.0 {
                x += spread * count_chars(p, usize::MAX) as f32;
            }
        }
        if i + 1 < atoms.len() && a.trailing > 0.0 {
            x += gap_extra;
        }
    }
    Line {
        fragments,
        width,
        top,
        baseline,
        height,
    }
}

/// The outline stroked around a synthetic bold glyph, per point of size:
/// PowerPoint and Excel both stroke size / 35 in the text colour
/// (docs/MEASUREMENTS.md, "Negrito e itálico sintéticos").
const SYNTHETIC_BOLD_STROKE: f32 = 1.0 / 35.0;

/// The shear of a synthetic italic glyph about its baseline (x per y), in
/// PowerPoint and Excel.
const SYNTHETIC_ITALIC_SHEAR: f32 = 1.0 / 3.0;

/// Draw `paragraph` with its top-left corner at (`x`, `top`) in PDF space
/// (y up). The fonts must be in the page's resources under their `pdf_name`.
/// A font that stands in for a missing bold face is drawn filled and
/// stroked, one for a missing italic sheared.
pub fn draw_paragraph(
    content: &mut Content,
    paragraph: &Paragraph,
    spans: &[Span],
    x: f32,
    top: f32,
) {
    let mut color: Option<[u8; 3]> = None;
    let mut spacing = 0.0;
    // The stroke of synthetic bold (colour and size), while drawing it. The
    // text rendering mode and line width are graphics state: kept inside a
    // saved state.
    let mut outline: Option<([u8; 3], f32)> = None;
    let bold =
        paragraph.lines.iter().flat_map(|l| &l.fragments).any(|f| {
            !f.range.is_empty() && spans[f.span].font.synthetic_bold && !spans[f.span].inked
        });
    if bold {
        content.save_state();
    }
    for line in &paragraph.lines {
        let drawn: Vec<&Fragment> = line
            .fragments
            .iter()
            .filter(|f| !f.range.is_empty() && !spans[f.span].hidden)
            .collect();
        if drawn.is_empty() {
            continue;
        }
        content.begin_text();
        let mut font: Option<(&str, f32)> = None;
        for f in drawn {
            let span = &spans[f.span];
            if !span.inked && color != Some(span.color) {
                let [r, g, b] = span.color.map(|c| f32::from(c) / 255.0);
                content.set_fill_rgb(r, g, b);
                color = Some(span.color);
            }
            let wanted = (span.font.pdf_name.as_str(), span.size);
            if font != Some(wanted) {
                content.set_font(Name(wanted.0.as_bytes()), wanted.1);
                font = Some(wanted);
            }
            if spacing != span.letter_spacing + f.spread {
                spacing = span.letter_spacing + f.spread;
                content.set_char_spacing(spacing);
            }
            if span.inked {
            } else if span.font.synthetic_bold {
                let wanted = (span.color, span.size);
                if outline != Some(wanted) {
                    let [r, g, b] = span.color.map(|c| f32::from(c) / 255.0);
                    content.set_stroke_rgb(r, g, b);
                    content.set_line_width(span.size * SYNTHETIC_BOLD_STROKE);
                    if outline.is_none() {
                        content.set_text_rendering_mode(TextRenderingMode::FillStroke);
                    }
                    outline = Some(wanted);
                }
            } else if outline.take().is_some() {
                content.set_text_rendering_mode(TextRenderingMode::Fill);
            }
            let shear = if span.font.synthetic_italic {
                SYNTHETIC_ITALIC_SHEAR
            } else {
                0.0
            };
            content.set_text_matrix([
                1.0,
                0.0,
                shear,
                1.0,
                x + f.x,
                top - line.baseline + span.rise,
            ]);
            show_kerned(content, span, &span.text[f.range.clone()]);
        }
        content.end_text();
    }
    // The character spacing is graphics state: leave it as found.
    if spacing != 0.0 {
        content.set_char_spacing(0.0);
    }
    if bold {
        content.restore_state();
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    /// Every glyph is 500 units wide: at 10pt each character is 5pt.
    fn font() -> FontEntry {
        FontEntry::stub()
    }

    fn span<'a>(text: &'a str, font: &'a FontEntry) -> Span<'a> {
        Span {
            line_box: LineBox {
                ascent: 8.0,
                descent: 2.0,
            },
            ..Span::new(text, font, 10.0)
        }
    }

    fn texts(p: &Paragraph, spans: &[Span]) -> Vec<String> {
        p.lines
            .iter()
            .map(|l| {
                l.fragments
                    .iter()
                    .map(|f| &spans[f.span].text[f.range.clone()])
                    .collect::<Vec<_>>()
                    .join("|")
            })
            .collect()
    }

    #[test]
    fn greedy_wrap_hangs_trailing_spaces() {
        let f = font();
        let spans = [span("aaa bbb ccc", &f)];
        // "aaa bbb" is 35pt: fits 35 exactly, its trailing space hangs.
        let p = layout(&spans, 35.0, true, &ParagraphStyle::default());
        assert_eq!(texts(&p, &spans), ["aaa|bbb", "ccc"]);
        assert_eq!(p.lines[0].width, 35.0);
        assert_eq!(p.lines[1].fragments[0].x, 0.0);
        assert_eq!(p.height, 20.0);
        assert_eq!((p.lines[1].top, p.lines[1].baseline), (10.0, 18.0));
    }

    #[test]
    fn tabs_go_to_the_next_stop() {
        let f = font();
        let stops = [(50.0, TabAlign::Right), (70.0, TabAlign::Decimal)];
        let tabs = |stops| ParagraphStyle {
            tabs: Some(Tabs {
                stops,
                default: 20.0,
            }),
            ..ParagraphStyle::default()
        };
        let xs = |p: &Paragraph, line: usize| -> Vec<f32> {
            let shown = p.lines[line].fragments.iter();
            shown.filter(|f| !f.range.is_empty()).map(|f| f.x).collect()
        };
        // 20 pt stops: a at 0, bb at 20, cc past them at 40.
        let spans = [span("a\tbb\tcc", &f)];
        let p = layout(&spans, 100.0, true, &tabs(&[]));
        assert_eq!(xs(&p, 0), [0.0, 20.0, 40.0]);
        // 45 pt hold no stop at 40 with 10 pt after it: the line ends
        // before the text; a stop past the width takes the tab along.
        let p = layout(&spans, 35.0, true, &tabs(&[]));
        assert_eq!((xs(&p, 0), xs(&p, 1)), (vec![0.0, 20.0], vec![20.0]));
        // Right at 50, the comma at 70, then the default stops.
        let spans = [span("a\tbbb\t1,5\tz", &f)];
        let p = layout(&spans, 120.0, true, &tabs(&stops));
        assert_eq!(xs(&p, 0), [0.0, 35.0, 65.0, 100.0]);
        // A hanging indent is a stop.
        let hanging = ParagraphStyle {
            indent_left: 15.0,
            first_line: -15.0,
            ..tabs(&[])
        };
        let spans = [span("1\tb", &f)];
        assert_eq!(xs(&layout(&spans, 100.0, true, &hanging), 0), [0.0, 15.0]);
    }

    #[test]
    fn distributed_lines_spread_every_character() {
        let f = font();
        let spans = [span("ab c", &f)];
        let style = ParagraphStyle {
            align: Align::Distribute,
            ..ParagraphStyle::default()
        };
        let p = layout(&spans, 50.0, true, &style);
        let l = &p.lines[0].fragments;
        assert_eq!(l[0].spread, 10.0);
        assert_eq!(l[1].x, 45.0);
    }

    #[test]
    fn no_wrap_overflows_and_keeps_hard_breaks() {
        let f = font();
        let spans = [span("aaa bbb\nc", &f)];
        let p = layout(&spans, 10.0, false, &ParagraphStyle::default());
        assert_eq!(texts(&p, &spans), ["aaa|bbb", "c"]);
        assert_eq!(p.lines[0].width, 35.0);
    }

    #[test]
    fn trailing_break_adds_an_empty_line() {
        let f = font();
        let spans = [span("a\r\n", &f)];
        let p = layout(&spans, 100.0, true, &ParagraphStyle::default());
        assert_eq!(texts(&p, &spans), ["a", ""]);
        assert_eq!(p.height, 20.0);
        let empty = [span("", &f)];
        let p = layout(&empty, 100.0, true, &ParagraphStyle::default());
        assert_eq!(p.lines.len(), 1);
        assert_eq!(p.height, 10.0);
        assert_eq!(
            layout(&[], 100.0, true, &ParagraphStyle::default())
                .lines
                .len(),
            0
        );
    }

    #[test]
    fn powerpoint_short_lines_keep_the_baseline_low() {
        let f = font();
        // A natural line of 10 pt split 8/2.
        let spans = [span("a", &f)];
        let style = |m| ParagraphStyle {
            line_spacing: LineSpacing::Multiple(m),
            tall_line_baseline: Some(POWERPOINT_TALL_LINE_BASELINE),
            ..Default::default()
        };
        // 90 %: a natural descent above the bottom (9 - 2), above 0.75.
        let p = layout(&spans, 100.0, true, &style(0.9));
        assert!((p.lines[0].baseline - 7.0).abs() < 1e-4);
        // 60 %: 6 - 2 = 4 would rise above 0.75 × 6.
        let p = layout(&spans, 100.0, true, &style(0.6));
        assert!((p.lines[0].baseline - 4.5).abs() < 1e-4);
        // 150 %: 0.75 of the line.
        let p = layout(&spans, 100.0, true, &style(1.5));
        assert!((p.lines[0].baseline - 11.25).abs() < 1e-4);
        // Natural height: the natural descent, even if a deep run makes
        // the descent large.
        let deep = [Span {
            line_box: LineBox {
                ascent: 4.0,
                descent: 6.0,
            },
            ..span("a", &f)
        }];
        let p = layout(&deep, 100.0, true, &style(1.0));
        assert!((p.lines[0].baseline - 4.0).abs() < 1e-4);
    }

    #[test]
    fn letter_spacing_widens_every_character() {
        let f = font();
        let spaced = [Span {
            letter_spacing: 1.0,
            ..span("ab cd", &f)
        }];
        let p = layout(&spaced, 100.0, true, &ParagraphStyle::default());
        // "ab" 10 + 2, the space 5 + 1, "cd" 10 + 2.
        assert_eq!(p.lines[0].width, 30.0);
        assert_eq!(p.lines[0].fragments[1].x, 18.0);
    }

    #[test]
    fn runs_split_where_a_rescue_face_draws() {
        let mut arial = FontEntry::stub();
        arial.missing_chars = ['‱', '★', '中'].into();
        let rescue = [
            (FontEntry::stub(), HashSet::from(['‱'])),
            (FontEntry::stub(), HashSet::from(['★'])),
        ];
        assert_eq!(
            rescue_pieces("a‱★b", &arial, &rescue),
            [("a", None), ("‱", Some(0)), ("★", Some(1)), ("b", None)]
        );
        // A character nothing rescues stays with the run's font.
        assert_eq!(rescue_pieces("中a", &arial, &rescue), [("中a", None)]);
        assert_eq!(rescue_pieces("", &arial, &rescue), [("", None)]);
    }

    #[test]
    fn powerpoint_breaks_only_after_spaces_and_dashes() {
        let f = font();
        let unicode = ParagraphStyle::default();
        let powerpoint = ParagraphStyle {
            breaks: BreakRules::PowerPoint,
            ..ParagraphStyle::default()
        };
        // UAX #14 breaks after the slash; PowerPoint keeps "aaaa/bbbb".
        let spans = [span("xx aaaa/bbbb", &f)];
        let p = layout(&spans, 45.0, true, &unicode);
        assert_eq!(texts(&p, &spans), ["xx|aaaa/", "bbbb"]);
        let p = layout(&spans, 45.0, true, &powerpoint);
        assert_eq!(texts(&p, &spans), ["xx", "aaaa/bbbb"]);
        // A hyphen between digits, where UAX #14 does not break.
        let spans = [span("xx 1234-5678", &f)];
        let p = layout(&spans, 40.0, true, &powerpoint);
        assert_eq!(texts(&p, &spans), ["xx|1234-", "5678"]);
        // Nor before an em dash.
        let spans = [span("xx aaaa\u{2014}bb", &f)];
        let p = layout(&spans, 35.0, true, &powerpoint);
        assert_eq!(texts(&p, &spans)[0], "xx");
    }

    #[test]
    fn excel_breaks_only_after_spaces_and_hyphens() {
        let f = font();
        let excel = ParagraphStyle {
            breaks: BreakRules::Excel,
            ..ParagraphStyle::default()
        };
        let powerpoint = ParagraphStyle {
            breaks: BreakRules::PowerPoint,
            ..ParagraphStyle::default()
        };
        let spans = [span("xx 1234-5678", &f)];
        let p = layout(&spans, 40.0, true, &excel);
        assert_eq!(texts(&p, &spans), ["xx|1234-", "5678"]);
        // PowerPoint breaks after an en dash, Excel does not.
        let spans = [span("xx aaaa\u{2013}bbbb", &f)];
        let p = layout(&spans, 45.0, true, &powerpoint);
        assert_eq!(texts(&p, &spans), ["xx|aaaa\u{2013}", "bbbb"]);
        let p = layout(&spans, 45.0, true, &excel);
        assert_eq!(texts(&p, &spans), ["xx", "aaaa\u{2013}bbbb"]);
        let spans = [span("xx aaaa/bbbb", &f)];
        let p = layout(&spans, 45.0, true, &excel);
        assert_eq!(texts(&p, &spans), ["xx", "aaaa/bbbb"]);
    }

    #[test]
    fn advances_round_to_the_grid() {
        let f = font();
        // 500/1000 of 9.1 pt is 4.55 pt: 36.4 eighths, drawn as 36.
        let exact = [Span::new("abcd", &f, 9.1)];
        let p = layout(&exact, 100.0, true, &ParagraphStyle::default());
        assert!((p.lines[0].width - 18.2).abs() < 1e-4);
        let snapped = [Span {
            advance_grid: Some(POWERPOINT_ADVANCE_GRID),
            ..Span::new("abcd", &f, 9.1)
        }];
        let p = layout(&snapped, 100.0, true, &ParagraphStyle::default());
        assert!((p.lines[0].width - 18.0).abs() < 1e-4);
        // The drawing moves each glyph back by the rounding: 0.05 pt of
        // 9.1 pt is 5.49/1000 em.
        let mut content = Content::new();
        draw_paragraph(&mut content, &p, &snapped, 0.0, 100.0);
        let ops = String::from_utf8_lossy(&content.finish()).into_owned();
        assert!(ops.contains("5.49"), "{ops}");
    }

    #[test]
    fn excel_takes_hinted_advances_where_the_font_has_them() {
        let f = font();
        // 'a' hinted to 40 eighths (5 pt); the others 4.55 pt rounded to 4.5.
        let hinted = HashMap::from([('a', 40)]);
        let spans = [Span {
            advance_grid: Some(8.0),
            device_widths: Some(&hinted),
            ..Span::new("abcd", &f, 9.1)
        }];
        let p = layout(&spans, 100.0, true, &ParagraphStyle::default());
        assert!(
            (p.lines[0].width - 18.5).abs() < 1e-4,
            "{}",
            p.lines[0].width
        );
    }

    #[test]
    fn excel_counts_trailing_spaces_when_asked() {
        let f = font();
        let spans = [span("ab  ", &f)];
        let right = ParagraphStyle {
            align: Align::Right,
            ..ParagraphStyle::default()
        };
        let hung = layout(&spans, 100.0, false, &right);
        let counted = layout(
            &spans,
            100.0,
            false,
            &ParagraphStyle {
                count_trailing_spaces: true,
                ..right
            },
        );
        let space = hung.lines[0].fragments[0].x - counted.lines[0].fragments[0].x;
        assert!(space > 0.0, "{space}");
        assert!((counted.lines[0].width - hung.lines[0].width - space).abs() < 1e-4);
    }

    #[test]
    fn overhang_follows_a_run_and_ends_a_line() {
        let f = font();
        let slanted = |text| Span {
            overhang: 2.0,
            ..span(text, &f)
        };
        let plain = layout(
            &[span("ab ", &f), span("cd", &f)],
            100.0,
            false,
            &ParagraphStyle::default(),
        );
        // After the drawn text of the run, before its trailing space.
        let spans = [slanted("ab "), span("cd", &f)];
        let p = layout(&spans, 100.0, false, &ParagraphStyle::default());
        let (a, b) = (&p.lines[0].fragments, &plain.lines[0].fragments);
        assert!((a[1].x - b[1].x - 2.0).abs() < 1e-4);
        assert!((a[0].width - b[0].width).abs() < 1e-4);
        assert!((p.lines[0].width - plain.lines[0].width - 2.0).abs() < 1e-4);
        // Once for runs that follow each other, and at the end of the line.
        let spans = [slanted("ab"), slanted("cd")];
        let p = layout(&spans, 100.0, false, &ParagraphStyle::default());
        let joined = layout(
            &[span("abcd", &f)],
            100.0,
            false,
            &ParagraphStyle::default(),
        );
        assert!((p.lines[0].fragments[1].x - p.lines[0].fragments[0].width).abs() < 1e-4);
        assert!((p.lines[0].width - joined.lines[0].width - 2.0).abs() < 1e-4);
        // A line broken inside the run ends with it too.
        let spans = [slanted("ab\ncd")];
        let p = layout(&spans, 100.0, false, &ParagraphStyle::default());
        let one = layout(&[span("ab", &f)], 100.0, false, &ParagraphStyle::default());
        assert!((p.lines[0].width - one.lines[0].width - 2.0).abs() < 1e-4);
    }

    #[test]
    fn long_word_breaks_between_characters() {
        let f = font();
        let spans = [span("abcdefg hi", &f)];
        let p = layout(&spans, 15.0, true, &ParagraphStyle::default());
        assert_eq!(texts(&p, &spans), ["a|b|c", "d|e|f", "g", "hi"]);
        // Even narrower than one character: one per line, never none.
        let p = layout(&spans[..1], 1.0, true, &ParagraphStyle::default());
        assert_eq!(p.lines.len(), 9);
    }

    #[test]
    fn spans_split_inside_a_word() {
        let f = font();
        let spans = [span("ab", &f), span("cd ef", &f)];
        let p = layout(&spans, 22.0, true, &ParagraphStyle::default());
        assert_eq!(texts(&p, &spans), ["ab|cd", "ef"]);
        let line = &p.lines[0];
        assert_eq!((line.fragments[1].span, line.fragments[1].x), (1, 10.0));
    }

    #[test]
    fn alignment_and_indents() {
        let f = font();
        let spans = [span("aa bb", &f)];
        let at = |align, indent| {
            let style = ParagraphStyle {
                align,
                indent_left: indent,
                ..Default::default()
            };
            layout(&spans, 100.0, true, &style).lines[0].fragments[0].x
        };
        assert_eq!(at(Align::Left, 0.0), 0.0);
        assert_eq!(at(Align::Center, 0.0), 37.5);
        assert_eq!(at(Align::Right, 0.0), 75.0);
        assert_eq!(at(Align::Right, 10.0), 75.0);
        assert_eq!(at(Align::Left, 10.0), 10.0);
        // Centred text wider than its box spills out on both sides.
        let p = layout(
            &spans,
            5.0,
            false,
            &ParagraphStyle {
                align: Align::Center,
                ..Default::default()
            },
        );
        assert_eq!(p.extent(), Some((-10.0, 15.0)));
    }

    #[test]
    fn justify_stretches_all_lines_but_the_last() {
        let f = font();
        let spans = [span("aa bb cc dd", &f)];
        let style = ParagraphStyle {
            align: Align::Justify,
            ..Default::default()
        };
        let p = layout(&spans, 45.0, true, &style);
        assert_eq!(texts(&p, &spans), ["aa|bb|cc", "dd"]);
        let xs: Vec<f32> = p.lines[0].fragments.iter().map(|f| f.x).collect();
        // 40pt of text in 45pt: the two gaps grow by 2.5pt.
        assert_eq!(xs, [0.0, 17.5, 35.0]);
        assert_eq!(p.lines[1].fragments[0].x, 0.0);
    }

    #[test]
    fn hanging_first_line() {
        let f = font();
        let spans = [span("aa bb cc", &f)];
        let style = ParagraphStyle {
            indent_left: 10.0,
            first_line: -10.0,
            ..Default::default()
        };
        let p = layout(&spans, 35.0, true, &style);
        assert_eq!(texts(&p, &spans), ["aa|bb", "cc"]);
        assert_eq!(p.lines[0].fragments[0].x, 0.0);
        assert_eq!(p.lines[1].fragments[0].x, 10.0);
    }

    #[test]
    fn line_and_paragraph_spacing() {
        let f = font();
        let spans = [span("aa bb", &f)];
        let lines = |line_spacing| {
            let style = ParagraphStyle {
                space_before: 3.0,
                space_after: 4.0,
                line_spacing,
                ..Default::default()
            };
            let p = layout(&spans, 15.0, true, &style);
            (p.lines[1].top, p.lines[1].baseline, p.height)
        };
        assert_eq!(lines(LineSpacing::Multiple(1.0)), (13.0, 21.0, 27.0));
        // 1.5 lines: 15pt each, the extra 5pt above the text.
        assert_eq!(lines(LineSpacing::Multiple(1.5)), (18.0, 31.0, 37.0));
        assert_eq!(lines(LineSpacing::Exact(12.0)), (15.0, 25.0, 31.0));
        assert_eq!(lines(LineSpacing::AtLeast(6.0)), (13.0, 21.0, 27.0));
    }

    /// A rescue face moves the baseline of its own line only, keeping the
    /// height: the steps between "x", "x‱" and "x" at 24 pt in PowerPoint
    /// (pptx/probe-fallback-line).
    #[test]
    fn rescue_faces_move_the_baseline_of_their_line() {
        let f = font();
        let steps = |run: f32, face: f32| {
            let line_box = LineBox::office(24.0, run);
            let spans = [
                Span {
                    line_box,
                    ..Span::new("x\nx", &f, 24.0)
                },
                Span {
                    line_box,
                    face_box: Some(LineBox::office(24.0, face)),
                    ..Span::new("‱", &f, 24.0)
                },
                Span {
                    line_box,
                    ..Span::new("\nx", &f, 24.0)
                },
            ];
            let style = ParagraphStyle {
                tall_line_baseline: Some(POWERPOINT_TALL_LINE_BASELINE),
                ..Default::default()
            };
            let p = layout(&spans, 500.0, true, &style);
            let b: Vec<f32> = p.lines.iter().map(|l| l.baseline).collect();
            (b[1] - b[0], b[2] - b[1])
        };
        // Within a 600-dpi dot: PowerPoint's plain Arial line already sits
        // 0.08 pt lower than its split gives.
        let dot = 1.0 / POWERPOINT_FACE_SHIFT_GRID + 0.01;
        let close = |(a, b): (f32, f32), (x, y): (f32, f32)| {
            assert!(
                (a - x).abs() < dot && (b - y).abs() < dot && (a + b - 57.6).abs() < 0.01,
                "{a} {b}, measured {x} {y}"
            );
        };
        let (arial, calibri) = (1854.0 / 2288.0, 1950.0 / 2500.0);
        let sans_serif_collection = 1621.0 / 2651.0;
        let cambria_math = (1593.0 + 353.0) / (1593.0 + 455.0 + 353.0);
        close(steps(arial, sans_serif_collection), (24.84, 32.76));
        close(steps(calibri, sans_serif_collection), (25.56, 32.04));
        close(steps(arial, cambria_math), (28.8, 28.8));
        close(steps(calibri, cambria_math), (29.04, 28.56));
    }

    /// First baseline under the box top and the step between three lines in
    /// PowerPoint, Arial 20 pt (pptx/probe-line-spacing).
    #[test]
    fn powerpoint_line_spacing_matches_measurements() {
        let f = font();
        let arial = 1854.0 / (1854.0 + 434.0);
        let span = Span {
            line_box: LineBox::office(20.0, arial),
            ..Span::new(
                "a
b
c", &f, 20.0,
            )
        };
        let measure = |line_spacing| {
            let style = ParagraphStyle {
                line_spacing,
                tall_line_baseline: Some(POWERPOINT_TALL_LINE_BASELINE),
                ..Default::default()
            };
            let p = layout(std::slice::from_ref(&span), 500.0, true, &style);
            (
                p.lines[0].baseline,
                p.lines[1].baseline - p.lines[0].baseline,
            )
        };
        use LineSpacing::{Exact, Multiple};
        let measured = [
            (Multiple(0.8), 14.66, 19.2),
            (Multiple(0.9), 17.06, 21.6),
            (Multiple(1.0), 19.46, 24.0),
            (Multiple(1.1), 19.82, 26.4),
            (Multiple(1.2), 21.62, 28.8),
            (Multiple(1.5), 27.02, 36.0),
            (Multiple(2.0), 36.02, 48.0),
            (Exact(30.0), 22.58, 30.0),
            (Exact(18.0), 13.58, 18.0),
        ];
        for (rule, first, step) in measured {
            let (b, s) = measure(rule);
            assert!(
                (b - first).abs() < 0.15,
                "{rule:?}: first baseline {b}, measured {first}"
            );
            assert!(
                (s - step).abs() < 0.01,
                "{rule:?}: step {s}, measured {step}"
            );
        }
    }

    #[test]
    fn powerpoint_mixed_sizes() {
        // "pequeno" at 20 pt, then 40 pt lines, then 20 pt: steps 43.47,
        // 48.00 and 28.56 pt in PowerPoint.
        let f = font();
        let arial = 1854.0 / (1854.0 + 434.0);
        let at = |text, size| Span {
            line_box: LineBox::office(size, arial),
            ..Span::new(text, &f, size)
        };
        let spans = [
            at(
                "a
", 20.0,
            ),
            at(
                "B
B
", 40.0,
            ),
            at("c", 20.0),
        ];
        let p = layout(&spans, 500.0, true, &ParagraphStyle::default());
        let steps: Vec<f32> = p
            .lines
            .windows(2)
            .map(|w| w[1].baseline - w[0].baseline)
            .collect();
        for (got, want) in steps.iter().zip([43.47, 48.0, 28.56]) {
            assert!((got - want).abs() < 0.05, "{steps:?}");
        }
    }

    #[test]
    fn mixed_sizes_take_the_tallest_box() {
        let f = font();
        let big = Span {
            line_box: LineBox {
                ascent: 16.0,
                descent: 4.0,
            },
            ..span("B", &f)
        };
        let spans = [span("a ", &f), big];
        let p = layout(&spans, 100.0, true, &ParagraphStyle::default());
        assert_eq!((p.lines[0].height, p.lines[0].baseline), (20.0, 16.0));
    }

    #[test]
    fn tabs_and_line_breaks_are_not_drawn() {
        let f = font();
        let spans = [span("a\tb\nc", &f)];
        let p = layout(&spans, 100.0, true, &ParagraphStyle::default());
        assert_eq!(texts(&p, &spans), ["a|b", "c"]);
        // The tab is a space wide.
        assert_eq!(p.lines[0].fragments[1].x, 10.0);
    }

    #[test]
    fn unmeasured_font_uses_arial_box() {
        let f = font();
        let b = LineBox::from_font(&f, 2048.0);
        assert_eq!((b.ascent, b.descent), (1854.0, 501.0));
        assert_eq!(office_split(&f), UNMEASURED_SPLIT);
    }

    #[test]
    fn draws_one_text_object_per_line() {
        let f = font();
        let spans = [span("aa bb", &f)];
        let p = layout(&spans, 15.0, true, &ParagraphStyle::default());
        let mut c = Content::new();
        draw_paragraph(&mut c, &p, &spans, 100.0, 700.0);
        let s = String::from_utf8_lossy(&c.finish()).into_owned();
        assert_eq!(s.matches("BT").count(), 2, "{s}");
        assert!(s.contains("1 0 0 1 100 692 Tm"), "{s}");
        assert!(s.contains("1 0 0 1 100 682 Tm"), "{s}");
        assert_eq!(s.matches("/F1 10 Tf").count(), 2, "{s}");
    }

    #[test]
    fn missing_faces_are_stroked_and_sheared() {
        let plain = font();
        let mut bold = font();
        bold.synthetic_bold = true;
        let mut italic = font();
        italic.synthetic_italic = true;
        let mut spans = [span("aa ", &bold), span("bb ", &italic), span("cc", &plain)];
        spans[0].size = 35.0;
        spans[0].color = [255, 0, 0];
        let p = layout(&spans, 1000.0, true, &ParagraphStyle::default());
        let mut c = Content::new();
        draw_paragraph(&mut c, &p, &spans, 0.0, 700.0);
        let s = String::from_utf8_lossy(&c.finish()).into_owned();
        // Bold: filled and stroked size / 35 in the text colour, the mode
        // back to fill after it, all inside a saved state.
        assert!(s.starts_with("q\n"), "{s}");
        assert!(s.contains("1 0 0 RG\n1 w\n2 Tr"), "{s}");
        assert_eq!(s.matches(" Tr").count(), 2, "{s}");
        assert!(s.contains("0 Tr"), "{s}");
        assert!(s.trim_end().ends_with('Q'), "{s}");
        // Italic: sheared a third about the baseline; the plain run is not.
        assert!(s.contains("1 0 0.33333334 1 "), "{s}");
        assert_eq!(s.matches("1 0 0 1 ").count(), 2, "{s}");
    }

    #[test]
    fn plain_text_keeps_the_graphics_state() {
        let f = font();
        let spans = [span("aa", &f)];
        let p = layout(&spans, 100.0, true, &ParagraphStyle::default());
        let mut c = Content::new();
        draw_paragraph(&mut c, &p, &spans, 0.0, 700.0);
        let s = String::from_utf8_lossy(&c.finish()).into_owned();
        assert!(!s.contains(" Tr") && !s.contains('q'), "{s}");
    }

    /// A stub with glyph ids, a kerned pair "AV" (-80) and a width the
    /// PDF's `/W` array rounds ("V" 500.4 → 500).
    fn kerned_font() -> FontEntry {
        let mut f = FontEntry::stub();
        f.char_to_gid = Some([('A', 1), ('V', 2), (' ', 3)].into());
        f.char_widths_1000 = Some([('A', 500.0), ('V', 500.4), (' ', 500.0)].into());
        f.kern_pairs = Some([((1, 2), -80.0)].into());
        f
    }

    #[test]
    fn powerpoint_kerns_from_its_threshold() {
        assert!(powerpoint_kerns(2400, 1200));
        assert!(powerpoint_kerns(2400, 2400));
        assert!(!powerpoint_kerns(2400, 3000));
        assert!(!powerpoint_kerns(1000, 1200));
        assert!(!powerpoint_kerns(2400, 0));
    }

    #[test]
    fn measures_what_it_draws_with_kerning() {
        let f = kerned_font();
        let spans = [Span {
            kern: true,
            ..span("AVA VA", &f)
        }];
        let style = ParagraphStyle {
            align: Align::Right,
            ..ParagraphStyle::default()
        };
        let p = layout(&spans, 100.0, true, &style);
        // "AVA": 1500 - 80 = 1420 units; "VA" is not a pair: 1000.
        let fr = &p.lines[0].fragments;
        assert_eq!((fr[0].width, fr[1].width), (14.2, 10.0));
        assert!((fr[1].x + fr[1].width - 100.0).abs() < 1e-4);
        let mut c = Content::new();
        draw_paragraph(&mut c, &p, &spans, 0.0, 700.0);
        let s = String::from_utf8_lossy(&c.finish()).into_owned();
        assert_eq!(s.matches("TJ").count(), 1, "{s}");
        assert!(s.contains(")80("), "{s}");

        let plain = [span("AVA", &f)];
        let p = layout(&plain, 100.0, true, &ParagraphStyle::default());
        assert_eq!(p.lines[0].fragments[0].width, 15.0);
    }
}
