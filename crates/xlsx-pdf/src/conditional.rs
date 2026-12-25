//! Conditional formatting applied before drawing: each cell a rule takes
//! gets a cell format of its own, its format with the rules' differential
//! formats (`dxf`) laid over it, so the drawing reads one format per cell
//! as for any other (`xlsx/probe-conditional`, docs/MEASUREMENTS.md
//! "Formatação condicional").
//!
//! Data bars and icons are not a format: they come out per cell beside the
//! workbook ([`Bar`], `xlsx/probe-data-bars`, "Barras de dados"; [`Icon`],
//! `xlsx/probe-icon-sets`, "Conjuntos de ícones").
//!
//! Read: comparisons with a number, a text or a cell (`cellIs`), text that
//! contains, begins or ends with another, blanks, errors, duplicates,
//! top and bottom ranks, averages, colour scales, data bars and icon sets.
//! Formulas (`expression`) and time periods are not applied.

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap};

use drawingml::Theme;
use xlsx::conditional::{
    AxisPosition, Condition, ConditionalFormat, DataBar, Dxf, IconSet, Operator, Rule, Threshold,
};
use xlsx::sheet::SheetData;
use xlsx::styles::{Color, ColorKind, Edge, Fill, Pattern};
use xlsx::{Cell, CellRange, CellRef, CellValue, Styles, Workbook};

/// Most cells of a sheet a rule tests one by one, blanks included; past it
/// only the cells the sheet stores are tested.
const MAX_TESTED: u64 = 2_000_000;

/// The format of the cell at `at`: its own, else its row's, else its
/// column's, else the first.
pub(crate) fn base_style(sheet: &SheetData, at: CellRef) -> u32 {
    if let Some(c) = sheet.cell(at) {
        return c.style;
    }
    sheet
        .rows
        .get(&at.row)
        .and_then(|r| r.style)
        .or_else(|| sheet.col(at.col).and_then(|c| c.style))
        .unwrap_or(0)
}

/// A data bar in a cell, in fractions of the cell's inside (the cell less
/// its margins).
#[derive(Clone, Debug, PartialEq)]
pub struct Bar {
    /// Where the bar grows from: 0 the inside's left, 1 its right, or the
    /// axis.
    pub origin: f64,
    /// The axis's colour when it is drawn at `origin`.
    pub axis: Option<[u8; 3]>,
    /// Rightward positive; with an axis it counts from the axis's edge,
    /// and the bar stops at the cell's.
    pub length: f64,
    pub fill: [u8; 3],
    /// From `fill` at the origin to its light tint at the tip.
    pub gradient: bool,
    pub border: Option<[u8; 3]>,
    /// The cell's value shows over the bar.
    pub show_value: bool,
}

/// An icon in a cell: one of a set's, as Excel names the set.
#[derive(Clone, Debug, PartialEq)]
pub struct Icon {
    pub set: String,
    pub index: u32,
    /// The cell's value shows beside the icon.
    pub show_value: bool,
}

/// What the rules draw in a sheet's cells besides their formats.
#[derive(Clone, Debug, Default)]
pub struct Marks {
    pub bars: BTreeMap<CellRef, Bar>,
    pub icons: BTreeMap<CellRef, Icon>,
}

impl Marks {
    /// Whether the cell's value is hidden by a bar or an icon rule.
    pub fn hides_value(&self, at: CellRef) -> bool {
        self.bars.get(&at).is_some_and(|b| !b.show_value)
            || self.icons.get(&at).is_some_and(|i| !i.show_value)
    }
}

/// The workbook with its conditional formats laid into the cells' own,
/// and the bars and icons of each sheet (by index).
pub struct Applied<'a> {
    pub wb: Cow<'a, Workbook>,
    pub marks: HashMap<usize, Marks>,
}

/// The workbook with its conditional formatting applied to the cells'
/// formats; borrowed as is when no sheet has any.
pub fn apply(wb: &Workbook) -> Applied<'_> {
    let mut marks = HashMap::new();
    if wb.sheets.iter().all(|s| s.data.conditional.is_empty()) {
        return Applied {
            wb: Cow::Borrowed(wb),
            marks,
        };
    }
    let mut out = wb.clone();
    let mut made: HashMap<String, u32> = HashMap::new();
    for i in 0..out.sheets.len() {
        if out.sheets[i].data.conditional.is_empty() {
            continue;
        }
        let (overlays, sheet_marks) = sheet_overlays(&out.sheets[i].data, &wb.styles, &wb.theme);
        if !sheet_marks.bars.is_empty() || !sheet_marks.icons.is_empty() {
            marks.insert(i, sheet_marks);
        }
        for (at, overlay) in overlays {
            let base = base_style(&out.sheets[i].data, at);
            let key = format!("{base}|{overlay:?}");
            let style = match made.get(&key) {
                Some(&s) => s,
                None => {
                    let s = merged_style(&mut out.styles, base, &overlay);
                    made.insert(key, s);
                    s
                }
            };
            out.sheets[i]
                .data
                .cells
                .entry(at)
                .and_modify(|c| c.style = style)
                .or_insert(Cell {
                    value: CellValue::Empty,
                    style,
                    formula: false,
                });
        }
    }
    Applied {
        wb: Cow::Owned(out),
        marks,
    }
}

/// What the rules that take a cell change in its format, the higher
/// priority first: each property comes from the first rule that sets it.
#[derive(Clone, Debug, Default, PartialEq)]
struct Overlay {
    bold: Option<bool>,
    italic: Option<bool>,
    strike: Option<bool>,
    underline: Option<xlsx::styles::Underline>,
    color: Option<Color>,
    fill: Option<Fill>,
    /// Left, right, top, bottom.
    edges: [Option<Edge>; 4],
    num_fmt: Option<(u32, String)>,
}

impl Overlay {
    fn is_empty(&self) -> bool {
        *self == Self::default()
    }

    fn take_dxf(&mut self, dxf: &Dxf) {
        if let Some(f) = &dxf.font {
            self.bold = self.bold.or(f.bold);
            self.italic = self.italic.or(f.italic);
            self.strike = self.strike.or(f.strike);
            self.underline = self.underline.or(f.underline);
            self.color = self.color.or(f.color);
        }
        if self.fill.is_none() {
            self.fill.clone_from(&dxf.fill);
        }
        if let Some(b) = &dxf.border {
            for (slot, edge) in self
                .edges
                .iter_mut()
                .zip([b.left, b.right, b.top, b.bottom])
            {
                if slot.is_none() && edge.style != xlsx::styles::BorderStyle::None {
                    *slot = Some(edge);
                }
            }
        }
        if self.num_fmt.is_none() {
            self.num_fmt.clone_from(&dxf.num_fmt);
        }
    }

    fn take_color(&mut self, rgb: [u8; 3]) {
        if self.fill.is_none() {
            self.fill = Some(Fill::Pattern {
                pattern: Pattern::Solid,
                fg: Some(Color {
                    kind: ColorKind::Argb([0xFF, rgb[0], rgb[1], rgb[2]]),
                    tint: 0.0,
                }),
                bg: None,
            });
        }
    }
}

/// A cell format: `base` with `overlay` laid over it, appended to `styles`.
fn merged_style(styles: &mut Styles, base: u32, overlay: &Overlay) -> u32 {
    let mut xf = styles.xf(base).clone();
    let font_changes = overlay.bold.is_some()
        || overlay.italic.is_some()
        || overlay.strike.is_some()
        || overlay.underline.is_some()
        || overlay.color.is_some();
    if font_changes {
        let mut font = styles.font(xf.font_id).cloned().unwrap_or_default();
        font.bold = overlay.bold.unwrap_or(font.bold);
        font.italic = overlay.italic.unwrap_or(font.italic);
        font.strike = overlay.strike.unwrap_or(font.strike);
        font.underline = overlay.underline.unwrap_or(font.underline);
        font.color = overlay.color.or(font.color);
        styles.fonts.push(font);
        xf.font_id = (styles.fonts.len() - 1) as u32;
    }
    if let Some(fill) = &overlay.fill {
        styles.fills.push(fill.clone());
        xf.fill_id = (styles.fills.len() - 1) as u32;
    }
    if overlay.edges.iter().any(Option::is_some) {
        let mut border = styles.border(xf.border_id).cloned().unwrap_or_default();
        let [l, r, t, b] = overlay.edges;
        border.left = l.unwrap_or(border.left);
        border.right = r.unwrap_or(border.right);
        border.top = t.unwrap_or(border.top);
        border.bottom = b.unwrap_or(border.bottom);
        styles.borders.push(border);
        xf.border_id = (styles.borders.len() - 1) as u32;
    }
    if let Some((id, code)) = &overlay.num_fmt {
        // A dxf's format id can clash with the workbook's: give it its own.
        let id = match styles.num_fmts.get(id) {
            Some(c) if c != code => {
                let free = (1000..)
                    .find(|i| !styles.num_fmts.contains_key(i))
                    .unwrap_or(*id);
                styles.num_fmts.insert(free, code.clone());
                free
            }
            Some(_) => *id,
            None if code.is_empty() => *id,
            None => {
                styles.num_fmts.insert(*id, code.clone());
                *id
            }
        };
        xf.num_fmt_id = id;
    }
    styles.cell_xfs.push(xf);
    (styles.cell_xfs.len() - 1) as u32
}

/// A cell's value as the rules see it.
#[derive(Clone, Debug, PartialEq)]
enum Value {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Error,
}

impl Value {
    fn of(cell: Option<&Cell>) -> Self {
        match cell.map(|c| &c.value) {
            None | Some(CellValue::Empty) => Value::Blank,
            Some(CellValue::Number(n)) => Value::Number(*n),
            Some(CellValue::Text(t)) => {
                Value::Text(t.runs.iter().map(|r| r.text.as_str()).collect())
            }
            Some(CellValue::Bool(b)) => Value::Bool(*b),
            Some(CellValue::Error(_)) => Value::Error,
            Some(CellValue::Date(d)) => Value::Text(d.clone()),
        }
    }

    /// As `SEARCH` and `LEFT` read it.
    fn text(&self) -> String {
        match self {
            Value::Blank | Value::Error => String::new(),
            Value::Number(n) => format_number(*n),
            Value::Text(t) => t.clone(),
            Value::Bool(b) => if *b { "TRUE" } else { "FALSE" }.into(),
        }
    }
}

fn format_number(n: f64) -> String {
    let s = format!("{n}");
    s.strip_suffix(".0").map_or(s.clone(), str::to_string)
}

/// The cells of a sheet the rules change, with what they change, and the
/// cells' bars and icons.
fn sheet_overlays(
    sheet: &SheetData,
    styles: &Styles,
    theme: &Theme,
) -> (BTreeMap<CellRef, Overlay>, Marks) {
    let mut marks = Marks::default();
    let Some(bounds) = stored_bounds(sheet) else {
        return (BTreeMap::new(), marks);
    };
    // Every rule with the cells it applies to, by priority.
    let mut rules: Vec<(&Rule, &ConditionalFormat)> = sheet
        .conditional
        .iter()
        .flat_map(|cf| cf.rules.iter().map(move |r| (r, cf)))
        .collect();
    rules.sort_by_key(|(r, _)| r.priority);
    let mut overlays: BTreeMap<CellRef, Overlay> = BTreeMap::new();
    let mut stopped: std::collections::HashSet<CellRef> = Default::default();
    for (rule, cf) in rules {
        let cells = rule_cells(sheet, &cf.ranges, bounds);
        let Some(test) = Test::new(rule, cf, sheet, &cells, styles, theme) else {
            continue;
        };
        for &at in &cells {
            if stopped.contains(&at) {
                continue;
            }
            let value = Value::of(sheet.cell(at));
            let Some(effect) = test.check(at, &value, sheet) else {
                continue;
            };
            match effect {
                Effect::Dxf => {
                    if let Some(dxf) = rule.dxf.and_then(|d| styles.dxfs.get(d as usize)) {
                        overlays.entry(at).or_default().take_dxf(dxf);
                    }
                }
                Effect::Color(rgb) => overlays.entry(at).or_default().take_color(rgb),
                // The first bar rule of a cell draws its bar.
                Effect::Bar(bar) => {
                    marks.bars.entry(at).or_insert(bar);
                }
                // The first icon rule of a cell draws its icon.
                Effect::Icon(icon) => {
                    marks.icons.entry(at).or_insert(icon);
                }
            }
            if rule.stop_if_true {
                stopped.insert(at);
            }
        }
    }
    overlays.retain(|_, o| !o.is_empty());
    (overlays, marks)
}

/// The rectangle of the cells the sheet stores.
fn stored_bounds(sheet: &SheetData) -> Option<CellRange> {
    let first = sheet.cells.keys().next()?;
    let last = sheet.cells.keys().next_back()?;
    let (min_col, max_col) = sheet
        .cells
        .keys()
        .fold((u32::MAX, 0), |(lo, hi), c| (lo.min(c.col), hi.max(c.col)));
    Some(CellRange {
        first: CellRef::new(first.row, min_col),
        last: CellRef::new(last.row, max_col),
    })
}

/// The cells of `ranges` within `bounds`, each once, blanks included
/// unless there are too many.
fn rule_cells(sheet: &SheetData, ranges: &[CellRange], bounds: CellRange) -> Vec<CellRef> {
    let mut cells = Vec::new();
    let mut seen = std::collections::HashSet::new();
    for r in ranges {
        let (r0, r1) = (
            r.first.row.max(bounds.first.row),
            r.last.row.min(bounds.last.row),
        );
        let (c0, c1) = (
            r.first.col.max(bounds.first.col),
            r.last.col.min(bounds.last.col),
        );
        if r0 > r1 || c0 > c1 {
            continue;
        }
        let area = u64::from(r1 - r0 + 1) * u64::from(c1 - c0 + 1);
        if area <= MAX_TESTED {
            for row in r0..=r1 {
                for col in c0..=c1 {
                    let at = CellRef::new(row, col);
                    if seen.insert(at) {
                        cells.push(at);
                    }
                }
            }
        } else {
            let range = CellRange {
                first: CellRef::new(r0, c0),
                last: CellRef::new(r1, c1),
            };
            for at in sheet.cells.keys().filter(|at| range.contains(**at)) {
                if seen.insert(*at) {
                    cells.push(*at);
                }
            }
        }
    }
    cells
}

/// What a rule does to a cell it takes.
enum Effect {
    Dxf,
    Color([u8; 3]),
    Bar(Bar),
    Icon(Icon),
}

/// A rule ready to test cells: what it needs of the whole range worked
/// out once.
enum Test<'r> {
    CellIs {
        operator: Operator,
        formulas: &'r [String],
        /// The top-left cell of the rule's first range: relative references
        /// count from it.
        origin: CellRef,
    },
    Text(&'r Condition),
    Blanks(bool),
    Errors(bool),
    /// Duplicate (true) or unique: the count of each value.
    Repeats(bool, HashMap<String, u32>),
    /// Numbers at or past the threshold, from above or below.
    Threshold {
        at: f64,
        above: bool,
        inclusive: bool,
    },
    Scale(Vec<(f64, [u8; 3])>),
    Bars(BarScale),
    Icons(IconScale<'r>),
}

/// An icon set rule worked out over its cells: each threshold's value.
struct IconScale<'r> {
    set: &'r IconSet,
    thresholds: Vec<(f64, bool)>,
}

impl IconScale<'_> {
    /// The icon of a number: the highest threshold it reaches.
    fn icon(&self, value: &Value) -> Option<Icon> {
        let Value::Number(n) = value else {
            return None;
        };
        let reached = self
            .thresholds
            .iter()
            .enumerate()
            .skip(1)
            .rev()
            .find(|(_, (t, gte))| if *gte { n >= t } else { n > t })
            .map_or(0, |(i, _)| i);
        let count = self.thresholds.len();
        let (set, index) = match self.set.icons.get(reached) {
            Some((set, index)) => (set.clone(), *index),
            None => {
                let index = if self.set.reverse {
                    count - 1 - reached
                } else {
                    reached
                };
                (self.set.name.clone(), index as u32)
            }
        };
        Some(Icon {
            set,
            index,
            show_value: self.set.show_value,
        })
    }
}

/// A data bar rule worked out over its cells.
struct BarScale {
    /// The values at the bar's ends.
    lo: f64,
    hi: f64,
    /// The axis's place (fraction of the inside) and the length of one
    /// unit from it; None grows from the start, by `lengths` in percent.
    axis: Option<(f64, f64)>,
    lengths: (f64, f64),
    fill: [u8; 3],
    negative_fill: [u8; 3],
    border: Option<[u8; 3]>,
    negative_border: Option<[u8; 3]>,
    axis_color: [u8; 3],
    gradient: bool,
    show_value: bool,
    right_to_left: bool,
}

impl BarScale {
    fn new(
        bar: &DataBar,
        origin: CellRef,
        sheet: &SheetData,
        sorted: &[f64],
        styles: &Styles,
        theme: &Theme,
    ) -> Option<Self> {
        let (min, max) = (*sorted.first()?, *sorted.last()?);
        let end = |t: &Threshold| -> Option<f64> {
            Some(match t {
                Threshold::Min => min,
                Threshold::Max => max,
                Threshold::AutoMin => min.min(0.0),
                Threshold::AutoMax => max.max(0.0),
                Threshold::Number(s) | Threshold::Formula(s) => {
                    match operand(s, origin, origin, sheet)? {
                        Value::Number(n) => n,
                        _ => return None,
                    }
                }
                Threshold::Percent(s) => {
                    min + (max - min) * parse_number(s)?.clamp(0.0, 100.0) / 100.0
                }
                Threshold::Percentile(s) => {
                    percentile(sorted, parse_number(s)?.clamp(0.0, 100.0) / 100.0)
                }
            })
        };
        let lo = end(&bar.min)?;
        let hi = end(&bar.max)?.max(lo);
        let span = hi - lo;
        let axis = match bar.axis {
            AxisPosition::Middle => {
                let reach = lo.abs().max(hi.abs());
                Some((0.5, if reach > 0.0 { 0.5 / reach } else { 0.0 }))
            }
            AxisPosition::Automatic if lo < 0.0 => {
                if hi > 0.0 {
                    Some((-lo / span, 1.0 / span))
                } else {
                    Some((1.0, 1.0 / -lo))
                }
            }
            _ => None,
        };
        let rgb = |c: &xlsx::styles::Color| {
            crate::color::resolve(Some(c), crate::color::Role::Foreground, styles, theme)
        };
        let fill = rgb(&bar.color);
        let border = bar.border.as_ref().map(rgb);
        Some(Self {
            lo,
            hi,
            axis,
            lengths: (
                f64::from(bar.min_length),
                f64::from(bar.max_length.max(bar.min_length)),
            ),
            fill,
            negative_fill: bar.negative_fill.as_ref().map_or(fill, rgb),
            border,
            negative_border: bar.negative_border.as_ref().map(rgb).or(border),
            axis_color: rgb(&bar.axis_color),
            gradient: bar.gradient,
            show_value: bar.show_value,
            right_to_left: bar.right_to_left,
        })
    }

    /// The bar of a cell: a number's, or the bare axis in other cells.
    fn bar(&self, value: &Value) -> Option<Bar> {
        let n = match value {
            Value::Number(n) => Some(n.clamp(self.lo, self.hi)),
            _ if self.axis.is_some() => None,
            _ => return None,
        };
        let v = n.unwrap_or(0.0);
        let (origin, length) = match self.axis {
            Some((at, unit)) => (at, v * unit),
            None => {
                let t = if self.hi > self.lo {
                    (v - self.lo) / (self.hi - self.lo)
                } else {
                    0.0
                };
                let (short, long) = self.lengths;
                (0.0, (short + t * (long - short)) / 100.0)
            }
        };
        let negative = v < 0.0;
        let (origin, length) = if self.right_to_left {
            (1.0 - origin, -length)
        } else {
            (origin, length)
        };
        Some(Bar {
            origin,
            axis: self.axis.map(|_| self.axis_color),
            length: if n.is_some() { length } else { 0.0 },
            fill: if negative {
                self.negative_fill
            } else {
                self.fill
            },
            gradient: self.gradient,
            border: if negative {
                self.negative_border
            } else {
                self.border
            },
            show_value: self.show_value || n.is_none(),
        })
    }
}

impl<'r> Test<'r> {
    fn new(
        rule: &'r Rule,
        cf: &ConditionalFormat,
        sheet: &SheetData,
        cells: &[CellRef],
        styles: &Styles,
        theme: &Theme,
    ) -> Option<Self> {
        let numbers = || -> Vec<f64> {
            cells
                .iter()
                .filter_map(|at| match Value::of(sheet.cell(*at)) {
                    Value::Number(n) => Some(n),
                    _ => None,
                })
                .collect()
        };
        let origin = cf.ranges.first()?.first;
        Some(match &rule.condition {
            Condition::CellIs { operator, formulas } => Test::CellIs {
                operator: *operator,
                formulas,
                origin,
            },
            c @ (Condition::ContainsText(_)
            | Condition::NotContainsText(_)
            | Condition::BeginsWith(_)
            | Condition::EndsWith(_)) => Test::Text(c),
            Condition::ContainsBlanks => Test::Blanks(true),
            Condition::NotContainsBlanks => Test::Blanks(false),
            Condition::ContainsErrors => Test::Errors(true),
            Condition::NotContainsErrors => Test::Errors(false),
            Condition::Duplicate | Condition::Unique => {
                let mut counts = HashMap::new();
                for at in cells {
                    if let Some(k) = repeat_key(&Value::of(sheet.cell(*at))) {
                        *counts.entry(k).or_insert(0) += 1;
                    }
                }
                Test::Repeats(rule.condition == Condition::Duplicate, counts)
            }
            Condition::Top {
                rank,
                percent,
                bottom,
            } => {
                let mut v = numbers();
                if v.is_empty() {
                    return None;
                }
                v.sort_by(|a, b| b.total_cmp(a));
                if *bottom {
                    v.reverse();
                }
                let n = v.len();
                let k = if *percent {
                    (n * (*rank).min(100) as usize / 100).max(1)
                } else {
                    (*rank as usize).clamp(1, n)
                };
                Test::Threshold {
                    at: v[k.min(n) - 1],
                    above: !*bottom,
                    inclusive: true,
                }
            }
            Condition::Average {
                above,
                equal,
                std_dev,
            } => {
                let v = numbers();
                if v.is_empty() {
                    return None;
                }
                let n = v.len() as f64;
                let mean = v.iter().sum::<f64>() / n;
                let spread = if *std_dev > 0 && v.len() > 1 {
                    let var = v.iter().map(|x| (x - mean).powi(2)).sum::<f64>() / (n - 1.0);
                    f64::from(*std_dev) * var.sqrt()
                } else {
                    0.0
                };
                Test::Threshold {
                    at: if *above { mean + spread } else { mean - spread },
                    above: *above,
                    inclusive: *equal,
                }
            }
            Condition::ColorScale(stops) => {
                let mut v = numbers();
                if v.is_empty() {
                    return None;
                }
                v.sort_by(f64::total_cmp);
                let (min, max) = (v[0], v[v.len() - 1]);
                let mut scale = Vec::new();
                for (threshold, color) in stops {
                    let at = match threshold {
                        Threshold::Min => min,
                        Threshold::Max => max,
                        Threshold::AutoMin => min.min(0.0),
                        Threshold::AutoMax => max.max(0.0),
                        Threshold::Number(s) | Threshold::Formula(s) => {
                            match operand(s, origin, origin, sheet)? {
                                Value::Number(n) => n,
                                _ => return None,
                            }
                        }
                        Threshold::Percent(s) => {
                            min + (max - min) * parse_number(s)?.clamp(0.0, 100.0) / 100.0
                        }
                        Threshold::Percentile(s) => {
                            percentile(&v, parse_number(s)?.clamp(0.0, 100.0) / 100.0)
                        }
                    };
                    scale.push((at, argb(color)?));
                }
                Test::Scale(scale)
            }
            Condition::DataBar(bar) => {
                let mut v = numbers();
                v.sort_by(f64::total_cmp);
                Test::Bars(BarScale::new(bar, origin, sheet, &v, styles, theme)?)
            }
            Condition::IconSet(set) => {
                let mut v = numbers();
                if v.is_empty() {
                    return None;
                }
                v.sort_by(f64::total_cmp);
                let (min, max) = (v[0], v[v.len() - 1]);
                let mut thresholds = Vec::new();
                for (threshold, gte) in &set.thresholds {
                    let at = match threshold {
                        Threshold::Min | Threshold::AutoMin => min,
                        Threshold::Max | Threshold::AutoMax => max,
                        Threshold::Number(s) | Threshold::Formula(s) => {
                            match operand(s, origin, origin, sheet)? {
                                Value::Number(n) => n,
                                _ => return None,
                            }
                        }
                        Threshold::Percent(s) => {
                            min + (max - min) * parse_number(s)?.clamp(0.0, 100.0) / 100.0
                        }
                        Threshold::Percentile(s) => {
                            percentile(&v, parse_number(s)?.clamp(0.0, 100.0) / 100.0)
                        }
                    };
                    thresholds.push((at, *gte));
                }
                Test::Icons(IconScale { set, thresholds })
            }
            Condition::Expression(_) | Condition::Other => return None,
        })
    }

    fn check(&self, at: CellRef, value: &Value, sheet: &SheetData) -> Option<Effect> {
        let hit = match self {
            Test::CellIs {
                operator,
                formulas,
                origin,
            } => {
                let side =
                    |i: usize| -> Option<Value> { operand(formulas.get(i)?, *origin, at, sheet) };
                let cmp = |v: &Value| compare(value, v);
                match operator {
                    Operator::Between | Operator::NotBetween => {
                        let (a, b) = (side(0)?, side(1)?);
                        // Either order: between 7 and 3 is between 3 and 7.
                        let (lo, hi) = if compare(&a, &b).is_gt() {
                            (b, a)
                        } else {
                            (a, b)
                        };
                        let inside = !cmp(&lo).is_lt() && !cmp(&hi).is_gt();
                        inside == (*operator == Operator::Between)
                    }
                    op => {
                        let o = cmp(&side(0)?);
                        match op {
                            Operator::LessThan => o.is_lt(),
                            Operator::LessThanOrEqual => o.is_le(),
                            Operator::Equal => o.is_eq(),
                            Operator::NotEqual => o.is_ne(),
                            Operator::GreaterThanOrEqual => o.is_ge(),
                            _ => o.is_gt(),
                        }
                    }
                }
            }
            Test::Text(condition) => {
                let hay = value.text().to_lowercase();
                match condition {
                    Condition::ContainsText(t) => {
                        !matches!(value, Value::Error) && hay.contains(&t.to_lowercase())
                    }
                    Condition::NotContainsText(t) => {
                        matches!(value, Value::Error) || !hay.contains(&t.to_lowercase())
                    }
                    Condition::BeginsWith(t) => hay.starts_with(&t.to_lowercase()),
                    Condition::EndsWith(t) => hay.ends_with(&t.to_lowercase()),
                    _ => false,
                }
            }
            Test::Blanks(blank) => {
                (value.text().trim().is_empty() && !matches!(value, Value::Error)) == *blank
            }
            Test::Errors(error) => matches!(value, Value::Error) == *error,
            Test::Repeats(duplicate, counts) => match repeat_key(value) {
                Some(k) => (counts.get(&k).copied().unwrap_or(0) > 1) == *duplicate,
                None => false,
            },
            Test::Threshold {
                at,
                above,
                inclusive,
            } => match value {
                Value::Number(n) if *inclusive || n != at => {
                    if *above {
                        n >= at
                    } else {
                        n <= at
                    }
                }
                _ => false,
            },
            Test::Scale(scale) => {
                let Value::Number(n) = value else {
                    return None;
                };
                return Some(Effect::Color(scale_color(scale, *n)));
            }
            Test::Bars(scale) => return scale.bar(value).map(Effect::Bar),
            Test::Icons(scale) => return scale.icon(value).map(Effect::Icon),
        };
        hit.then_some(Effect::Dxf)
    }
}

/// Excel's order: numbers, then text (case ignored), then booleans; a blank
/// is 0 against a number and "" against a text.
fn compare(a: &Value, b: &Value) -> std::cmp::Ordering {
    use std::cmp::Ordering;
    let rank = |v: &Value| match v {
        Value::Blank | Value::Number(_) => 0,
        Value::Text(_) => 1,
        Value::Bool(_) => 2,
        Value::Error => 3,
    };
    match (a, b) {
        (Value::Blank, Value::Text(t)) => "".cmp(t.to_lowercase().as_str()),
        (Value::Text(t), Value::Blank) => t.to_lowercase().as_str().cmp(""),
        (Value::Text(x), Value::Text(y)) => x.to_lowercase().cmp(&y.to_lowercase()),
        (Value::Bool(x), Value::Bool(y)) => x.cmp(y),
        _ if rank(a) == 0 && rank(b) == 0 => {
            let n = |v: &Value| if let Value::Number(n) = v { *n } else { 0.0 };
            n(a).partial_cmp(&n(b)).unwrap_or(Ordering::Equal)
        }
        _ => rank(a).cmp(&rank(b)),
    }
}

/// How duplicates are told apart: numbers exactly, text without case.
fn repeat_key(v: &Value) -> Option<String> {
    match v {
        Value::Blank | Value::Error => None,
        Value::Number(n) => Some(format!("n{n}")),
        Value::Text(t) => Some(format!("t{}", t.to_lowercase())),
        Value::Bool(b) => Some(format!("b{b}")),
    }
}

/// A rule's operand: a number, a quoted text, TRUE or FALSE, or a cell
/// reference (relative parts move with `at` from `origin`). None for any
/// other formula, which leaves the rule unapplied.
fn operand(formula: &str, origin: CellRef, at: CellRef, sheet: &SheetData) -> Option<Value> {
    let f = formula.trim();
    let f = f.strip_prefix('=').unwrap_or(f).trim();
    if let Some(n) = parse_number(f) {
        return Some(Value::Number(n));
    }
    if let Some(inner) = f.strip_prefix('"').and_then(|s| s.strip_suffix('"')) {
        return Some(Value::Text(inner.replace("\"\"", "\"")));
    }
    match f.to_ascii_uppercase().as_str() {
        "TRUE" => return Some(Value::Bool(true)),
        "FALSE" => return Some(Value::Bool(false)),
        _ => {}
    }
    let target = reference(f, origin, at)?;
    Some(Value::of(sheet.cell(target)))
}

/// `B3`, `$B$3` or a mix, moved by `at − origin` where it is relative.
fn reference(f: &str, origin: CellRef, at: CellRef) -> Option<CellRef> {
    let col_abs = f.starts_with('$');
    let rest = f.trim_start_matches('$');
    let split = rest.find(|c: char| !c.is_ascii_alphabetic())?;
    let (letters, digits) = rest.split_at(split);
    let row_abs = digits.starts_with('$');
    let digits = digits.trim_start_matches('$');
    if letters.is_empty() || letters.len() > 3 || digits.is_empty() {
        return None;
    }
    let base = CellRef::parse(&format!("{letters}{digits}"))?;
    let shift = |v: u32, from: u32, to: u32| -> Option<u32> {
        let moved = i64::from(v) + i64::from(to) - i64::from(from);
        u32::try_from(moved).ok()
    };
    Some(CellRef::new(
        if row_abs {
            base.row
        } else {
            shift(base.row, origin.row, at.row)?
        },
        if col_abs {
            base.col
        } else {
            shift(base.col, origin.col, at.col)?
        },
    ))
}

fn parse_number(s: &str) -> Option<f64> {
    let s = s.trim();
    if s.is_empty()
        || s.chars()
            .any(|c| c.is_ascii_alphabetic() && c != 'e' && c != 'E')
    {
        return None;
    }
    s.parse::<f64>().ok().filter(|v| v.is_finite())
}

/// `PERCENTILE.INC` of sorted values.
fn percentile(sorted: &[f64], p: f64) -> f64 {
    let rank = p * (sorted.len() - 1) as f64;
    let lo = rank.floor() as usize;
    let hi = (lo + 1).min(sorted.len() - 1);
    sorted[lo] + (sorted[hi] - sorted[lo]) * (rank - lo as f64)
}

/// A scale colour as written (rule colours are plain RGB).
fn argb(color: &Color) -> Option<[u8; 3]> {
    match color.kind {
        ColorKind::Argb([_, r, g, b]) => Some([r, g, b]),
        _ => None,
    }
}

/// The colour of `n` on a scale: between the two thresholds around it,
/// each channel moved from the lower colour toward the upper and cut
/// toward the lower (`trunc`); past the ends, the end's colour.
fn scale_color(scale: &[(f64, [u8; 3])], n: f64) -> [u8; 3] {
    let Some(&(first, c0)) = scale.first() else {
        return [255; 3];
    };
    if n <= first {
        return c0;
    }
    for pair in scale.windows(2) {
        let ((a, ca), (b, cb)) = (pair[0], pair[1]);
        if n <= b {
            let t = if b > a { (n - a) / (b - a) } else { 1.0 };
            let mut out = [0u8; 3];
            for k in 0..3 {
                let step = (f64::from(cb[k]) - f64::from(ca[k])) * t;
                out[k] = (f64::from(ca[k]) + step.trunc()).clamp(0.0, 255.0) as u8;
            }
            return out;
        }
    }
    scale.last().map_or(c0, |&(_, c)| c)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn scale(lo: f64, hi: f64, axis: AxisPosition) -> BarScale {
        let bar = DataBar {
            min: Threshold::Min,
            max: Threshold::Max,
            color: Color {
                kind: ColorKind::Argb([0xFF, 0x63, 0x8E, 0xC6]),
                tint: 0.0,
            },
            show_value: true,
            min_length: 0,
            max_length: 100,
            gradient: true,
            border: None,
            negative_fill: None,
            negative_border: None,
            axis,
            axis_color: Color {
                kind: ColorKind::Argb([0xFF, 0, 0, 0]),
                tint: 0.0,
            },
            right_to_left: false,
        };
        let sheet = SheetData::default();
        BarScale::new(
            &bar,
            CellRef::new(0, 0),
            &sheet,
            &[lo, hi],
            &Styles::default(),
            &Theme::default(),
        )
        .unwrap()
    }

    #[test]
    fn icons_take_the_highest_threshold_reached() {
        // probe-icon-sets, column H: 1..10 with 4 (>=) and 8 (>).
        let set = IconSet {
            name: "3Arrows".into(),
            thresholds: vec![
                (Threshold::Percent("0".into()), true),
                (Threshold::Number("4".into()), true),
                (Threshold::Number("8".into()), false),
            ],
            show_value: true,
            reverse: false,
            icons: Vec::new(),
        };
        let scale = IconScale {
            set: &set,
            thresholds: vec![(1.0, true), (4.0, true), (8.0, false)],
        };
        let index = |n: f64| scale.icon(&Value::Number(n)).unwrap().index;
        assert_eq!(
            (index(3.0), index(4.0), index(8.0), index(9.0)),
            (0, 1, 1, 2)
        );
        assert!(scale.icon(&Value::Text("x".into())).is_none());
        // Reversed, the order of the icons turns.
        let reversed = IconSet {
            reverse: true,
            ..set.clone()
        };
        let scale = IconScale {
            set: &reversed,
            ..scale
        };
        assert_eq!(scale.icon(&Value::Number(9.0)).unwrap().index, 0);
    }

    #[test]
    fn bars_grow_from_the_lowest_value() {
        // probe-data-bars, column C: 1..10, the lowest without a bar.
        let s = scale(1.0, 10.0, AxisPosition::None);
        assert_eq!(s.bar(&Value::Number(1.0)).unwrap().length, 0.0);
        let b = s.bar(&Value::Number(4.0)).unwrap();
        assert_eq!(b.origin, 0.0);
        assert!((b.length - 1.0 / 3.0).abs() < 1e-12);
        assert!(s.bar(&Value::Text("x".into())).is_none());
    }

    #[test]
    fn bars_meet_at_the_axis() {
        // Column D: -5..4, one unit a ninth of the cell either side of
        // the axis at 5/9; column I: the axis at the middle, -5 filling
        // the left half.
        let s = scale(-5.0, 4.0, AxisPosition::Automatic);
        let b = s.bar(&Value::Number(-1.0)).unwrap();
        assert_eq!((b.origin, b.length), (5.0 / 9.0, -1.0 / 9.0));
        assert!(b.axis.is_some());
        // A blank in the range shows the axis alone.
        assert_eq!(s.bar(&Value::Blank).unwrap().length, 0.0);
        let s = scale(-5.0, 4.0, AxisPosition::Middle);
        let b = s.bar(&Value::Number(-5.0)).unwrap();
        assert_eq!((b.origin, b.length), (0.5, -0.5));
    }

    #[test]
    fn scale_colours_cut_toward_the_lower_end() {
        // probe-conditional, "Escalas": white to 63BE7B over 1..10.
        let scale = [(1.0, [255, 255, 255]), (10.0, [0x63, 0xBE, 0x7B])];
        assert_eq!(scale_color(&scale, 2.0), [0xEE, 0xF8, 0xF1]);
        assert_eq!(scale_color(&scale, 9.0), [0x75, 0xC6, 0x8A]);
        assert_eq!(scale_color(&scale, 0.0), [255, 255, 255]);
        // Three colours, the middle at the median 5.5.
        let three = [
            (1.0, [0xF8, 0x69, 0x6B]),
            (5.5, [0xFF, 0xEB, 0x84]),
            (10.0, [0x63, 0xBE, 0x7B]),
        ];
        assert_eq!(scale_color(&three, 2.0), [0xF9, 0x85, 0x70]);
        assert_eq!(scale_color(&three, 4.0), [0xFC, 0xBF, 0x7B]);
    }

    #[test]
    fn percentiles_are_inclusive() {
        let v: Vec<f64> = (1..=10).map(f64::from).collect();
        assert_eq!(percentile(&v, 0.5), 5.5);
        assert!((percentile(&v, 0.1) - 1.9).abs() < 1e-9);
    }

    #[test]
    fn references_move_where_relative() {
        let o = CellRef::new(1, 1);
        let at = CellRef::new(4, 2);
        assert_eq!(reference("$M$2", o, at), Some(CellRef::new(1, 12)));
        assert_eq!(reference("M2", o, at), Some(CellRef::new(4, 13)));
        assert_eq!(reference("$M2", o, at), Some(CellRef::new(4, 12)));
        assert_eq!(reference("SUM(A1)", o, at), None);
    }

    #[test]
    fn blanks_compare_as_zero_or_empty_text() {
        use std::cmp::Ordering;
        assert_eq!(compare(&Value::Blank, &Value::Number(4.0)), Ordering::Less);
        assert_eq!(
            compare(&Value::Text("b".into()), &Value::Text("B".into())),
            Ordering::Equal
        );
        assert_eq!(
            compare(&Value::Number(9e9), &Value::Text("a".into())),
            Ordering::Less
        );
    }
}
