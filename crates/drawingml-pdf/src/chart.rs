//! Charts (roadmap P7), laid out as PowerPoint and Excel export them
//! (docs/MEASUREMENTS.md, "Gráficos" and "Gráficos no Excel";
//! probe-charts). Shared by the PPTX and XLSX converters: each brings its
//! colour scheme ([`Scheme`]) and its text ([`TextHost`]).
//!
//! Office lays out a chart without a manual layout by distances in points
//! (the same in PowerPoint and Excel), measured at PowerPoint's default
//! sizes (11.97 pt labels, 18.62 pt title) and, for how they grow with
//! the text, at Excel's (xlsx/probe-chart-text: labels 7 to 16 pt, titles
//! 10 to 20 pt):
//!
//! - 11 pt around the chart; a title takes a band of 9 + 1.221 × its size
//!   at the top, its baseline 0.96 × its size − 3.6 below the margin;
//! - a bottom legend takes 11.98 + 1.21 × its size (its baseline 0.32 × its
//!   size − 2.09 below the margin's edge), its entries spread over
//!   1.12 × their texts + (1.46 × their number − 1.24) × its size, at most
//!   0.54 × the chart's width + 0.4 × the entries, and wrapping into rows
//!   when that leaves under 0.3 × its size between them; a right one
//!   ends 0.97 pt into the margin, 13.26 + 0.274 × its size after the
//!   plot, its entries 5.98 + 1.21 × its size apart and centred in the
//!   height left under the title;
//! - labels of a vertical axis start 4.49 pt into the left margin, at any
//!   size, and end 0.924 × their size before the plot; their line's centre
//!   is 0.29 × their size above the baseline; the top value label lowers
//!   the plot by what half its line (0.61 × its size) passes 5.99 pt;
//!   labels of a horizontal axis take a band of 1.854 × their size − 4.48,
//!   their baseline 1.59 × their size under the plot; labels on the plot's
//!   edges (a value axis, or dates between gridlines) push it in so they
//!   keep to the margin;
//! - the automatic scale starts at zero, adds 5 % of the range above the
//!   highest value, and takes the first step of 1, 2 or 5 × 10ⁿ that
//!   leaves at most 10 intervals;
//! - bars follow `gapWidth` and `overlap`; filled series (bars, areas)
//!   draw under the axis lines, lines and markers over them; a gridline
//!   where a visible axis line crosses is left out;
//! - a pie fills the room left (its height, or its width when that is
//!   less), showing its first series; a doughnut a ring for each.
//!
//! Numbers and dates are shown as Excel shows them in pt-BR, by
//! `xlsx::numfmt`.
//!
//! Left out (ponytail): manual layouts, axis titles, data labels,
//! secondary axes, logarithmic scales, 3-D, label rotation and skipping,
//! wrapped legends, trendlines and error bars.

use drawingml::chart::{
    Axis, AxisKind, ChartSpace, Grouping, LegendPos, Look, Plot, PlotKind, Series, Side, TickMark,
    Values,
};
use drawingml::color::ColorTransforms;
use drawingml::geometry::ResolvedCommand as Cmd;
use drawingml::props::{BaseColor, Color, Fill, LineCap, LineJoin};
use drawingml::text::RunProps;
use pdf_out::canvas::Content;
use xlsx::numfmt::{PT_BR, builtin_code, format_value};
use xlsx::sheet::CellValue;

use crate::colors::Scheme;
use crate::paint::{Paint, Painter, Stroke};
use crate::place::Placement;

/// One line of chart text: what it says and its properties, resolved
/// over the chart's and Office's defaults. The converter lays it out.
#[derive(Clone, Debug)]
pub struct Label {
    pub text: String,
    pub props: RunProps,
}

impl Label {
    fn new(text: &str, props: RunProps) -> Self {
        Self {
            text: text.to_string(),
            props,
        }
    }

    pub fn size(&self) -> f32 {
        self.props.size.unwrap_or(DEFAULT_TEXT_SIZE)
    }
}

/// How a converter measures and draws a chart's one-line texts, with its
/// own fonts.
pub trait TextHost {
    /// The advance of the whole line.
    fn width(&self, label: &Label) -> f32;
    /// Draw the line from `x` on the baseline `y`, in the current space.
    fn draw(&self, content: &mut Content, label: &Label, x: f32, y: f32);
}

/// The margin around the chart.
const PAD: f64 = 11.0;
/// The label size the distances below were measured at (1197).
const LABEL_SIZE: f64 = 11.97;
/// The title size they were measured at (1862).
const TITLE_SIZE: f64 = 18.62;
/// How far the vertical axis' labels start into the left margin, whatever
/// their size (xlsx/probe-chart-text: 4.48 pt at 7, 9, 12 and 16 pt).
const LABEL_OUTDENT: f64 = 4.49;
/// Of the label size, measured at 11.97 pt.
const LABEL_GAP: f64 = 11.06;
const LINE_CENTER: f64 = 3.48;
const AXIS_BASELINE: f64 = 19.08;
/// Distances that grow with their text by a fixed part and a part in
/// proportion, `(a, b)` for `a + b × size` (xlsx/probe-chart-text: labels
/// at 7, 9, 12 and 16 pt, titles at 10, 14 and 20 pt; at 11.97 and
/// 18.62 pt they are PowerPoint's, pptx/probe-charts):
/// - a bottom legend's band (a pie's room ends on it: 20.45, 22.87, 26.51
///   and 31.33 pt), and its baseline's sink below the margin;
const LEGEND_BAND: (f64, f64) = (11.98, 1.21);
const LEGEND_SINK: (f64, f64) = (-2.09, 0.32);
/// - a horizontal axis' labels' band (the rest of the room a column
///   chart leaves under its plot: 18.5 + 3.064 × the size with the legend
///   and the margin);
const AXIS_BAND: (f64, f64) = (-4.48, 1.854);
/// - the title's baseline below the margin, and its band;
const TITLE_BASELINE: (f64, f64) = (-3.60, 0.96);
const TITLE_BAND: (f64, f64) = (9.00, 1.221);
/// - how far the top value label's line may rise above the plot's room
///   before it lowers the plot: half its line (0.61 × the size) less this.
const TOP_REACH: f64 = 5.99;
const HALF_LINE: f64 = 0.61;
/// - a side legend's entries' pitch (14.46, 16.87, 20.51 and 25.35 pt),
///   and the gap between the plot and its keys (15.18, 15.72, 16.55 and
///   17.64 pt).
const LEGEND_PITCH: (f64, f64) = (5.98, 1.21);
const LEGEND_GAP: (f64, f64) = (13.26, 0.274);
/// A right legend's text ends this far into the right margin, at any size.
const LEGEND_OVERHANG: f64 = 0.97;
const KEY_SIZE: f64 = 6.57;
const KEY_GAP: f64 = 2.95;
/// A line key and the gap after it, whatever the text's size
/// (xlsx/probe-chart-text: 19.2 and 2.05–2.08 pt at 7, 9, 12 and 16 pt).
const LINE_KEY: f64 = 19.2;
const LINE_KEY_GAP: f64 = 2.06;
/// After a square key's entry (of the label size), in a legend of line
/// keys.
const ENTRY_GAP: f64 = 10.55;
/// A horizontal legend of square keys, from the first key to the last
/// entry's end, `a × Σ text + b × n × size + c × size` for n entries
/// (xlsx/probe-chart-text: labels of different widths, three and four
/// entries, 7 to 16 pt; PowerPoint's at 11.97 pt): its entries spread
/// evenly over it.
const LEGEND_SPAN: (f64, f64, f64) = (1.1206, 1.4632, -1.2416);
/// At most `a × the chart's width + b × Σ entries + c × size` (charts of
/// 146 to 575 pt).
const LEGEND_SPAN_MAX: (f64, f64, f64) = (0.5418, 0.399, 0.157);
/// The least gap between entries, of the size: under it the legend wraps
/// into rows (as few columns as keep its rows even) at this gap.
const WRAP_GAP: f64 = 0.302;
/// How much lower a wrapped legend's last row stands, at any size.
const WRAP_SINK: f64 = 1.49;
/// After a line key's entry, `a + b × size` (xlsx/probe-chart-text: 9.24,
/// 10.07, 11.33 and 12.97 pt; PowerPoint's 11.3 at 11.97 pt).
const LINE_ENTRY_GAP: (f64, f64) = (6.34, 0.414);
/// A horizontal legend stands this far right of the centre (of the label
/// size), and one of line keys this far whatever the size
/// (xlsx/probe-chart-text: 1.62–1.81 pt at 7, 9, 12 and 16 pt).
const LEGEND_SHIFT: f64 = 2.2;
const LINE_LEGEND_SHIFT: f64 = 1.71;
/// A major tick mark's length.
const TICK: f64 = 3.8;
/// Text a chart gives no size.
const DEFAULT_TEXT_SIZE: f32 = 10.0;
/// The most ticks an axis draws.
const MAX_TICKS: usize = 1000;
/// `c:title` without text, in the export's language.
const DEFAULT_TITLE: &str = "Título do Gráfico";

fn scheme(name: &str, lum: Option<(f32, f32)>) -> Color {
    Color {
        base: BaseColor::Scheme(name.into()),
        transforms: ColorTransforms {
            lum_mod: lum.map(|l| l.0),
            lum_off: lum.map(|l| l.1),
            ..ColorTransforms::default()
        },
        alpha: 1.0,
    }
}

/// A chart text's properties: its own over the chart's, over Office's
/// defaults (the theme's body font, dark grey, kerned from 12 pt).
fn text_props(own: &RunProps, chart: &ChartSpace) -> RunProps {
    let default = RunProps {
        size: Some(DEFAULT_TEXT_SIZE),
        latin: Some("+mn-lt".into()),
        fill: Some(Fill::Solid(scheme("tx1", Some((0.65, 0.35))))),
        // An automatic title (no `c:txPr`) is kerned from 12 pt up.
        kern: Some(12.0),
        ..RunProps::default()
    };
    own.over(&chart.text).over(&default)
}

/// `v` as an axis or category shows it with `code`.
fn format_number(v: f64, code: &str, date1904: bool) -> String {
    // `m/d/yyyy` is how a chart names the locale's short date (id 14).
    let code = match code {
        "m/d/yyyy" | "" => {
            builtin_code(if code.is_empty() { 0 } else { 14 }, &PT_BR).unwrap_or("General")
        }
        c => c,
    };
    // Steps added up leave noise in the last digits.
    let v = if v.abs() < 1e-12 {
        0.0
    } else {
        (v * 1e10).round() / 1e10
    };
    format_value(&CellValue::Number(v), code, date1904, &PT_BR).plain()
}

/// A marker as drawn.
#[derive(Clone, Debug)]
struct MarkerLook {
    symbol: String,
    size: f64,
    fill: Option<Paint>,
    stroke: Option<Stroke>,
}

/// One series as drawn.
#[derive(Clone, Debug)]
struct SeriesLook {
    fill: Option<Paint>,
    stroke: Option<Stroke>,
    marker: Option<MarkerLook>,
    /// Points with their own look (`c:dPt`): index, fill, outline.
    points: Vec<(usize, Option<Paint>, Option<Stroke>)>,
}

#[derive(Clone, Debug)]
enum Key {
    Square(Option<Paint>, Option<Stroke>),
    Line(Option<Stroke>, Option<MarkerLook>),
    Marker(Option<MarkerLook>),
}

#[derive(Clone, Debug)]
struct Entry {
    label: Label,
    key: Key,
}

#[derive(Clone, Debug)]
struct LegendPrep {
    position: LegendPos,
    overlay: bool,
    size: f64,
    entries: Vec<Entry>,
}

/// A value axis' scale and its tick labels.
#[derive(Clone, Debug)]
struct Scale {
    min: f64,
    max: f64,
    step: f64,
    labels: Vec<Label>,
}

impl Scale {
    fn ticks(&self) -> usize {
        (((self.max - self.min) / self.step).round().max(0.0) as usize + 1).min(MAX_TICKS)
    }

    fn value(&self, i: usize) -> f64 {
        self.min + self.step * i as f64
    }
}

#[derive(Clone, Debug)]
enum AxisScale {
    /// Categories: `mid` puts them on the gridlines, else between them.
    Category {
        count: usize,
        mid: bool,
    },
    Value(Scale),
}

/// One axis of the plot area.
#[derive(Clone, Debug)]
struct AxisPrep<'c> {
    axis: Option<&'c Axis>,
    scale: AxisScale,
    /// Tick labels (categories' or values'); empty when hidden.
    labels: Vec<Label>,
    size: f64,
    gridlines: Option<Stroke>,
    line: Option<Stroke>,
}

impl AxisPrep<'_> {
    fn reversed(&self) -> bool {
        self.axis.is_some_and(|a| a.reversed)
    }

    /// Whether its labels stand on the plot's edges.
    fn labels_on_edges(&self) -> bool {
        match self.scale {
            AxisScale::Value(_) => true,
            AxisScale::Category { mid, .. } => mid,
        }
    }
}

#[derive(Clone, Debug)]
struct Axes<'c> {
    plots: Vec<(&'c Plot, Vec<SeriesLook>)>,
    /// The horizontal axis (categories of a column chart, values of a bar
    /// or scatter chart) and the vertical one.
    x: AxisPrep<'c>,
    y: AxisPrep<'c>,
    /// Bars run along x: the categories are on the vertical axis.
    categories_vertical: bool,
}

/// A point's value with its fill and outline.
type Slice = (f64, Option<Paint>, Option<Stroke>);

#[derive(Clone, Debug)]
struct Pie<'c> {
    plot: &'c Plot,
    /// Each ring's points (one ring in a pie, a doughnut's series from the
    /// inside out), with their fills and outlines.
    rings: Vec<Vec<Slice>>,
}

#[derive(Clone, Debug)]
enum Body<'c> {
    Axes(Box<Axes<'c>>),
    Pie(Pie<'c>),
    Empty,
}

/// A chart ready to lay out once the fonts are known.
#[derive(Clone, Debug)]
pub struct Prepared<'c> {
    background: Option<Paint>,
    border: Option<Stroke>,
    plot_fill: Option<Paint>,
    plot_border: Option<Stroke>,
    title: Option<(Label, bool)>,
    legend: Option<LegendPrep>,
    body: Body<'c>,
}

impl Prepared<'_> {
    /// Every text the chart draws, for the converter to gather fonts.
    pub fn labels(&self) -> Vec<&Label> {
        let mut labels: Vec<&Label> = Vec::new();
        labels.extend(self.title.as_ref().map(|t| &t.0));
        if let Some(l) = &self.legend {
            labels.extend(l.entries.iter().map(|e| &e.label));
        }
        if let Body::Axes(a) = &self.body {
            labels.extend(a.x.labels.iter().chain(&a.y.labels));
        }
        labels
    }
}

struct Ctx<'a, 'c> {
    chart: &'c ChartSpace,
    colors: &'a dyn Scheme,
}

impl Ctx<'_, '_> {
    fn label(&self, text: &str, own: &RunProps) -> Label {
        Label::new(text, text_props(own, self.chart))
    }

    fn look_fill(&self, look: &Look) -> Option<Option<Paint>> {
        look.fill.as_ref().map(|f| self.colors.paint(f, None, None))
    }

    fn look_stroke(&self, look: &Look) -> Option<Option<Stroke>> {
        look.line.as_ref().map(|l| {
            let s = self.colors.line_stroke(l, None)?;
            Some(Stroke {
                head: None,
                tail: None,
                ..s
            })
        })
    }

    fn accent(&self, i: usize) -> Option<Paint> {
        let name = format!("accent{}", i % 6 + 1);
        self.colors
            .paint(&Fill::Solid(scheme(&name, None)), None, None)
    }

    fn solid(paint: &Option<Paint>) -> Option<[u8; 3]> {
        match paint {
            Some(Paint::Solid { rgb, .. }) => Some(*rgb),
            Some(Paint::Gradient { stops, .. }) => stops.first().map(|s| s.1),
            _ => None,
        }
    }

    fn series_look(&self, plot: &Plot, s: &Series, index: usize) -> SeriesLook {
        let auto = self.accent(index);
        let auto_rgb = Self::solid(&auto).unwrap_or([0, 0, 0]);
        let lines = matches!(plot.kind, PlotKind::Line { .. } | PlotKind::Scatter);
        let fill = self
            .look_fill(&s.look)
            .unwrap_or(if lines { None } else { auto.clone() });
        let stroke = self.look_stroke(&s.look).unwrap_or_else(|| {
            lines.then(|| Stroke {
                rgb: auto_rgb,
                alpha: 1.0,
                width: 2.25,
                dash: Vec::new(),
                cap: LineCap::Round,
                join: LineJoin::Round,
                head: None,
                tail: None,
            })
        });
        let wants_marker = match plot.kind {
            PlotKind::Line { markers } => markers,
            PlotKind::Scatter => true,
            _ => false,
        };
        let marker = wants_marker
            .then(|| {
                const AUTO: [&str; 7] = [
                    "diamond", "square", "triangle", "x", "star", "circle", "plus",
                ];
                let m = s.marker.clone().unwrap_or_default();
                let symbol = m
                    .symbol
                    .unwrap_or_else(|| AUTO[index % AUTO.len()].to_string());
                (symbol != "none").then(|| MarkerLook {
                    symbol,
                    size: m.size.unwrap_or(5.0),
                    fill: self.look_fill(&m.look).unwrap_or_else(|| auto.clone()),
                    stroke: self.look_stroke(&m.look).unwrap_or(Some(Stroke {
                        rgb: auto_rgb,
                        alpha: 1.0,
                        width: 0.75,
                        dash: Vec::new(),
                        cap: LineCap::Flat,
                        join: LineJoin::Round,
                        head: None,
                        tail: None,
                    })),
                })
            })
            .flatten();
        let points = s
            .points
            .iter()
            .map(|(i, look)| {
                (
                    *i,
                    self.look_fill(look).unwrap_or_else(|| fill.clone()),
                    self.look_stroke(look).unwrap_or_else(|| stroke.clone()),
                )
            })
            .collect();
        SeriesLook {
            fill,
            stroke,
            marker,
            points,
        }
    }
}

/// The automatic scale of values from `lo` to `hi`, under the axis' own
/// minimum, maximum and step.
fn auto_scale(lo: f64, hi: f64, axis: Option<&Axis>, percent: bool) -> (f64, f64, f64) {
    // Values a file could give but no chart can draw.
    const LIMIT: f64 = 1e100;
    let clamp = |v: f64| {
        if v.is_finite() {
            v.clamp(-LIMIT, LIMIT)
        } else {
            0.0
        }
    };
    let axis_min = axis.and_then(|a| a.min).map(clamp);
    let axis_max = axis.and_then(|a| a.max).map(clamp);
    let (mut lo, mut hi) = (clamp(lo).min(0.0), clamp(hi).max(0.0));
    if percent {
        hi = if hi > 0.0 { 1.0 } else { 0.0 };
        lo = if lo < 0.0 { -1.0 } else { 0.0 };
    }
    if let Some(min) = axis_min {
        lo = min;
    }
    if let Some(max) = axis_max {
        hi = max;
    }
    // No values (or all equal to zero): one unit, unpadded.
    let empty = hi <= lo || hi - lo < 1e-100;
    if empty {
        hi = lo + lo.abs().max(1.0);
    }
    let range = hi - lo;
    let pad = if percent || empty { 0.0 } else { 0.05 * range };
    let hi_p = if hi > 0.0 && axis_max.is_none() {
        hi + pad
    } else {
        hi
    };
    let lo_p = if lo < 0.0 && axis_min.is_none() {
        lo - pad
    } else {
        lo
    };
    let span = hi_p - lo_p;
    let nice = || {
        let mut e = 10f64.powf(span.log10().floor() - 2.0);
        for _ in 0..8 {
            for m in [1.0, 2.0, 5.0] {
                let s = m * e;
                if (hi_p / s).ceil() - (lo_p / s).floor() <= 10.0 {
                    return Some(s);
                }
            }
            e *= 10.0;
        }
        None
    };
    let step = axis
        .and_then(|a| a.major_unit)
        .filter(|u| u.is_finite() && span / u <= MAX_TICKS as f64)
        .or_else(nice)
        .filter(|s| s.is_finite() && *s > 0.0)
        .unwrap_or(span / 10.0);
    let max = axis_max.unwrap_or_else(|| (hi_p / step - 1e-9).ceil() * step);
    let min = axis_min.unwrap_or_else(|| (lo_p / step + 1e-9).floor() * step);
    (min, max.max(min + step), step)
}

fn category_count(plot: &Plot) -> usize {
    plot.series
        .iter()
        .map(|s| s.values.len().max(s.categories.len()))
        .max()
        .unwrap_or(0)
}

/// The text of category `i`: the first series' cached category, formatted
/// when it is a number.
fn category_text(plots: &[&Plot], i: usize, axis: Option<&Axis>, date1904: bool) -> String {
    for p in plots {
        for s in &p.series {
            let c: &Values = &s.categories;
            if i >= c.len() {
                continue;
            }
            if let Some(n) = c.numbers.get(i).copied().flatten() {
                let code = match axis.and_then(|a| a.format.as_ref()) {
                    Some((code, false)) => code.as_str(),
                    _ => c.format.as_deref().unwrap_or("General"),
                };
                return format_number(n, code, date1904);
            }
            if let Some(t) = c.text.get(i).cloned().flatten() {
                return t;
            }
        }
    }
    (i + 1).to_string()
}

/// The values a plot reaches on its value axis (stacked: the sums).
fn value_range(plot: &Plot) -> (f64, f64) {
    let (mut lo, mut hi) = (f64::INFINITY, f64::NEG_INFINITY);
    let n = category_count(plot);
    match plot.grouping {
        Grouping::Stacked | Grouping::PercentStacked if !matches!(plot.kind, PlotKind::Scatter) => {
            for i in 0..n {
                let (mut pos, mut neg) = (0.0, 0.0);
                for s in &plot.series {
                    let v = s.values.numbers.get(i).copied().flatten().unwrap_or(0.0);
                    if v >= 0.0 {
                        pos += v;
                    } else {
                        neg += v;
                    }
                }
                lo = lo.min(neg);
                hi = hi.max(pos);
            }
        }
        _ => {
            for v in plot
                .series
                .iter()
                .flat_map(|s| s.values.numbers.iter().flatten())
            {
                lo = lo.min(*v);
                hi = hi.max(*v);
            }
        }
    }
    if lo > hi { (0.0, 0.0) } else { (lo, hi) }
}

fn value_scale(
    ctx: &Ctx,
    axis: Option<&Axis>,
    lo: f64,
    hi: f64,
    percent: bool,
    format: &str,
) -> Scale {
    let (min, max, step) = auto_scale(lo, hi, axis, percent);
    let mut scale = Scale {
        min,
        max,
        step,
        labels: Vec::new(),
    };
    let code = match axis.and_then(|a| a.format.as_ref()) {
        Some((code, false)) => code.clone(),
        _ if percent => "0%".to_string(),
        _ => format.to_string(),
    };
    if axis.is_some_and(|a| a.labels && !a.deleted) {
        let own = axis.map(|a| a.text.clone()).unwrap_or_default();
        scale.labels = (0..scale.ticks())
            .map(|i| {
                ctx.label(
                    &format_number(scale.value(i), &code, ctx.chart.date1904),
                    &own,
                )
            })
            .collect();
    }
    scale
}

fn axis_strokes(ctx: &Ctx, axis: Option<&Axis>) -> (Option<Stroke>, Option<Stroke>) {
    let Some(a) = axis.filter(|a| !a.deleted) else {
        return (None, None);
    };
    let grid = a
        .gridlines
        .as_ref()
        .and_then(|g| ctx.look_stroke(g).unwrap_or_else(|| default_line(ctx)));
    let line = ctx.look_stroke(&a.look).flatten();
    (grid, line)
}

/// A gridline that names no outline: thin and light grey.
fn default_line(ctx: &Ctx) -> Option<Stroke> {
    let (rgb, _) = ctx
        .colors
        .resolve(&scheme("tx1", Some((0.15, 0.85))), None)?;
    Some(Stroke {
        rgb,
        alpha: 1.0,
        width: 0.75,
        dash: Vec::new(),
        cap: LineCap::Flat,
        join: LineJoin::Round,
        head: None,
        tail: None,
    })
}

fn prepare_axes<'c>(ctx: &Ctx<'_, 'c>, plots: Vec<&'c Plot>) -> Option<Axes<'c>> {
    let chart = ctx.chart;
    let first = *plots.first()?;
    let axes: Vec<&Axis> = first.axes.iter().filter_map(|id| chart.axis(*id)).collect();
    // The plots drawn against the first one's axes (a secondary pair is
    // left out).
    let plots: Vec<&Plot> = plots
        .into_iter()
        .filter(|p| p.axes == first.axes || p.axes.is_empty())
        .collect();
    let scatter = matches!(first.kind, PlotKind::Scatter);
    let horizontal = |a: &&Axis| matches!(a.side, Side::Bottom | Side::Top);
    let (cat_axis, val_axis) = if scatter {
        (
            axes.iter().copied().find(horizontal),
            axes.iter().copied().find(|a| !horizontal(a)),
        )
    } else {
        (
            axes.iter().copied().find(|a| a.kind != AxisKind::Value),
            axes.iter().copied().find(|a| a.kind == AxisKind::Value),
        )
    };
    let bars_horizontal = plots.iter().any(|p| {
        matches!(
            p.kind,
            PlotKind::Bar {
                horizontal: true,
                ..
            }
        )
    });
    let percent = plots.iter().any(|p| p.grouping == Grouping::PercentStacked);

    // The value axis.
    let (mut lo, mut hi) = (f64::INFINITY, f64::NEG_INFINITY);
    for p in &plots {
        let (l, h) = value_range(p);
        lo = lo.min(l);
        hi = hi.max(h);
    }
    if lo > hi {
        (lo, hi) = (0.0, 0.0);
    }
    let format = first
        .series
        .first()
        .and_then(|s| s.values.format.clone())
        .unwrap_or_else(|| "General".into());
    let value = value_scale(ctx, val_axis, lo, hi, percent, &format);
    let (grid, line) = axis_strokes(ctx, val_axis);
    let val_size = val_axis.map_or(LABEL_SIZE, |a| text_size(ctx, &a.text));
    let value_prep = AxisPrep {
        axis: val_axis,
        labels: value.labels.clone(),
        scale: AxisScale::Value(value),
        size: val_size,
        gridlines: grid,
        line,
    };

    // The other axis: categories, or a scatter chart's x values.
    let (grid, line) = axis_strokes(ctx, cat_axis);
    let cat_size = cat_axis.map_or(LABEL_SIZE, |a| text_size(ctx, &a.text));
    let shows = cat_axis.is_some_and(|a| a.labels && !a.deleted);
    let cat_prep = if scatter {
        let (mut lo, mut hi) = (f64::INFINITY, f64::NEG_INFINITY);
        for s in plots.iter().flat_map(|p| &p.series) {
            for (i, _) in s.values.numbers.iter().enumerate() {
                let x = scatter_x(s, i);
                lo = lo.min(x);
                hi = hi.max(x);
            }
        }
        if lo > hi {
            (lo, hi) = (0.0, 0.0);
        }
        let format = first
            .series
            .first()
            .and_then(|s| s.categories.format.clone())
            .unwrap_or_else(|| "General".into());
        let scale = value_scale(ctx, cat_axis, lo, hi, false, &format);
        AxisPrep {
            axis: cat_axis,
            labels: scale.labels.clone(),
            scale: AxisScale::Value(scale),
            size: cat_size,
            gridlines: grid,
            line,
        }
    } else {
        let count = plots
            .iter()
            .map(|p| category_count(p))
            .max()
            .unwrap_or(0)
            .min(MAX_TICKS);
        let mid = val_axis.is_some_and(|a| a.mid_category);
        let labels = if shows {
            let own = cat_axis.map(|a| a.text.clone()).unwrap_or_default();
            (0..count)
                .map(|i| ctx.label(&category_text(&plots, i, cat_axis, chart.date1904), &own))
                .collect()
        } else {
            Vec::new()
        };
        AxisPrep {
            axis: cat_axis,
            labels,
            scale: AxisScale::Category { count, mid },
            size: cat_size,
            gridlines: grid,
            line,
        }
    };

    let plots = plots
        .into_iter()
        .map(|p| {
            let looks = p
                .series
                .iter()
                .map(|s| ctx.series_look(p, s, s.index as usize))
                .collect();
            (p, looks)
        })
        .collect();
    // A scatter chart's "categories" are its horizontal values.
    let (x, y) = if bars_horizontal {
        (value_prep, cat_prep)
    } else {
        (cat_prep, value_prep)
    };
    Some(Axes {
        plots,
        x,
        y,
        categories_vertical: bars_horizontal,
    })
}

/// A scatter point's x: its own number, else its position (1, 2 …).
fn scatter_x(s: &Series, i: usize) -> f64 {
    s.categories
        .numbers
        .get(i)
        .copied()
        .flatten()
        .filter(|_| !s.categories.is_empty())
        .unwrap_or((i + 1) as f64)
}

fn text_size(ctx: &Ctx, own: &RunProps) -> f64 {
    f64::from(text_props(own, ctx.chart).size.unwrap_or(DEFAULT_TEXT_SIZE))
}

/// The chart laid out up to its text, with `colors` for the scheme, as
/// `app` exports it.
pub fn prepare<'c>(chart: &'c ChartSpace, colors: &dyn Scheme) -> Prepared<'c> {
    let ctx = Ctx { chart, colors };
    let plots: Vec<&Plot> = chart.plots.iter().collect();
    let pie = plots
        .iter()
        .find(|p| matches!(p.kind, PlotKind::Pie { .. } | PlotKind::Doughnut { .. }));
    let body = match pie {
        Some(&plot) => {
            // A pie shows its first series; a doughnut a ring for each.
            let shown = match plot.kind {
                PlotKind::Doughnut { .. } => plot.series.len(),
                _ => 1,
            };
            let rings = plot
                .series
                .iter()
                .take(shown)
                .map(|s| {
                    (0..s.values.len())
                        .map(|i| {
                            let v = s.values.numbers[i].unwrap_or(0.0).max(0.0);
                            let look = s.point_look(i).unwrap_or(&s.look);
                            let fill = ctx
                                .look_fill(look)
                                .or_else(|| ctx.look_fill(&s.look))
                                .unwrap_or_else(|| ctx.accent(i));
                            let stroke = ctx
                                .look_stroke(look)
                                .or_else(|| ctx.look_stroke(&s.look))
                                .flatten();
                            (v, fill, stroke)
                        })
                        .collect()
                })
                .collect();
            Body::Pie(Pie { plot, rings })
        }
        None if !plots.is_empty() => prepare_axes(&ctx, plots)
            .map(|a| Body::Axes(Box::new(a)))
            .unwrap_or(Body::Empty),
        None => Body::Empty,
    };

    // A pie counts the one series it shows.
    let series_count: usize = chart
        .plots
        .iter()
        .map(|p| match p.kind {
            PlotKind::Pie { .. } => p.series.len().min(1),
            _ => p.series.len(),
        })
        .sum();
    let first_series = || {
        chart
            .plots
            .iter()
            .flat_map(|p| &p.series)
            .find_map(|s| s.name.clone())
    };
    let title = match &chart.title {
        Some(t) => {
            let rich = t.rich.as_ref().and_then(|r| {
                let mut text = String::new();
                let mut props = None;
                for (i, p) in r.paragraphs.iter().enumerate() {
                    if i > 0 {
                        text.push(' ');
                    }
                    for run in &p.runs {
                        if let drawingml::text::RunKind::Text(s) = &run.kind {
                            text.push_str(s);
                            props.get_or_insert_with(|| run.props.clone());
                        }
                    }
                }
                let props = props.unwrap_or_default().over(&r.list.level(0).run).over(
                    &r.paragraphs
                        .first()
                        .map(|p| p.props.run.clone())
                        .unwrap_or_default(),
                );
                (!text.trim().is_empty()).then_some((text, props))
            });
            let (text, own) = rich.unwrap_or_else(|| {
                let auto = (series_count == 1).then(first_series).flatten();
                (
                    auto.unwrap_or_else(|| DEFAULT_TITLE.into()),
                    RunProps::default(),
                )
            });
            Some((title_label(&ctx, &text, &own.over(&t.text)), t.overlay))
        }
        None if !chart.auto_title_deleted && series_count == 1 => {
            first_series().map(|name| (title_label(&ctx, &name, &RunProps::default()), false))
        }
        None => None,
    };

    let legend = chart.legend.as_ref().map(|l| {
        let mut entries = Vec::new();
        match &body {
            Body::Pie(pie) => {
                for (i, (_, fill, stroke)) in pie.rings.first().into_iter().flatten().enumerate() {
                    let text = category_text(&[pie.plot], i, None, chart.date1904);
                    entries.push(Entry {
                        label: ctx.label(&text, &l.text),
                        key: Key::Square(fill.clone(), stroke.clone()),
                    });
                }
            }
            Body::Axes(a) => {
                for (plot, looks) in &a.plots {
                    for (s, look) in plot.series.iter().zip(looks) {
                        let name = s
                            .name
                            .clone()
                            .unwrap_or_else(|| format!("Série{}", s.index + 1));
                        let key = match plot.kind {
                            PlotKind::Line { .. } => {
                                Key::Line(look.stroke.clone(), look.marker.clone())
                            }
                            PlotKind::Scatter if look.stroke.is_some() => {
                                Key::Line(look.stroke.clone(), look.marker.clone())
                            }
                            PlotKind::Scatter => Key::Marker(look.marker.clone()),
                            _ => Key::Square(look.fill.clone(), look.stroke.clone()),
                        };
                        entries.push(Entry {
                            label: ctx.label(&name, &l.text),
                            key,
                        });
                    }
                }
                let vertical = matches!(
                    l.position,
                    LegendPos::Left | LegendPos::Right | LegendPos::TopRight
                );
                let stacked = a.plots.iter().any(|(p, _)| {
                    matches!(p.grouping, Grouping::Stacked | Grouping::PercentStacked)
                });
                if a.categories_vertical || (vertical && stacked) {
                    entries.reverse();
                }
            }
            Body::Empty => {}
        }
        LegendPrep {
            position: l.position,
            overlay: l.overlay,
            size: text_size(&ctx, &l.text),
            entries,
        }
    });

    let fill_of = |look: &Look| ctx.look_fill(look).flatten();
    let stroke_of = |look: &Look| ctx.look_stroke(look).flatten();
    Prepared {
        background: fill_of(&chart.look),
        border: stroke_of(&chart.look),
        plot_fill: fill_of(&chart.plot_look),
        plot_border: stroke_of(&chart.plot_look),
        title,
        legend,
        body,
    }
}

fn title_label(ctx: &Ctx, text: &str, own: &RunProps) -> Label {
    let base = RunProps {
        size: Some(TITLE_SIZE as f32),
        ..RunProps::default()
    };
    let mut props = own.over(&ctx.chart.text);
    if own.size.is_none() {
        props.size = base.size;
    }
    ctx.label(text, &props)
}

/// Paths are built top-down in the frame and flipped for the painter.
struct Frame<'p> {
    place: &'p Placement,
    h: f64,
}

impl Frame<'_> {
    fn pt(&self, x: f64, y: f64) -> (f64, f64) {
        (x, self.h - y)
    }

    fn rect(&self, x0: f64, y0: f64, x1: f64, y1: f64) -> Vec<Cmd> {
        let (a, b) = self.pt(x0.min(x1), y0.min(y1));
        let (c, d) = self.pt(x0.max(x1), y0.max(y1));
        vec![
            Cmd::MoveTo(a, d),
            Cmd::LineTo(c, d),
            Cmd::LineTo(c, b),
            Cmd::LineTo(a, b),
            Cmd::Close,
        ]
    }

    fn poly(&self, pts: &[(f64, f64)], close: bool) -> Vec<Cmd> {
        let mut out: Vec<Cmd> = pts
            .iter()
            .enumerate()
            .map(|(i, &(x, y))| {
                let (x, y) = self.pt(x, y);
                if i == 0 {
                    Cmd::MoveTo(x, y)
                } else {
                    Cmd::LineTo(x, y)
                }
            })
            .collect();
        if close && !out.is_empty() {
            out.push(Cmd::Close);
        }
        out
    }

    /// A circle of radius `r` about (`x`, `y`), clockwise from the right.
    fn circle(&self, x: f64, y: f64, r: f64) -> Vec<Cmd> {
        let k = 0.552_284_75 * r;
        let (cx, cy) = self.pt(x, y);
        vec![
            Cmd::MoveTo(cx + r, cy),
            Cmd::CubicTo {
                x1: cx + r,
                y1: cy - k,
                x2: cx + k,
                y2: cy - r,
                x: cx,
                y: cy - r,
            },
            Cmd::CubicTo {
                x1: cx - k,
                y1: cy - r,
                x2: cx - r,
                y2: cy - k,
                x: cx - r,
                y: cy,
            },
            Cmd::CubicTo {
                x1: cx - r,
                y1: cy + k,
                x2: cx - k,
                y2: cy + r,
                x: cx,
                y: cy + r,
            },
            Cmd::CubicTo {
                x1: cx + k,
                y1: cy + r,
                x2: cx + r,
                y2: cy + k,
                x: cx + r,
                y: cy,
            },
            Cmd::Close,
        ]
    }

    /// An arc about (`cx`, `cy`) from angle `a0` to `a1` (degrees clockwise
    /// from 12 o'clock), as cubic segments; starts with a line to its start
    /// unless `move_first`.
    fn arc(&self, cx: f64, cy: f64, r: f64, a0: f64, a1: f64, move_first: bool) -> Vec<Cmd> {
        let at = |a: f64| {
            let t = a.to_radians();
            (cx + r * t.sin(), cy - r * t.cos())
        };
        let mut out = Vec::new();
        let (sx, sy) = self.pt(at(a0).0, at(a0).1);
        out.push(if move_first {
            Cmd::MoveTo(sx, sy)
        } else {
            Cmd::LineTo(sx, sy)
        });
        let sweep = a1 - a0;
        let n = (sweep.abs() / 90.0).ceil().max(1.0) as usize;
        let d = sweep / n as f64;
        for i in 0..n {
            let (b0, b1) = (a0 + d * i as f64, a0 + d * (i + 1) as f64);
            let k = 4.0 / 3.0 * ((b1 - b0).to_radians() / 4.0).tan() * r;
            let (p0, p3) = (at(b0), at(b1));
            // Tangents of a clockwise sweep in y-down coordinates.
            let t0 = (b0.to_radians().cos(), b0.to_radians().sin());
            let t1 = (b1.to_radians().cos(), b1.to_radians().sin());
            let p1 = (p0.0 + k * t0.0, p0.1 + k * t0.1);
            let p2 = (p3.0 - k * t1.0, p3.1 - k * t1.1);
            let (x1, y1) = self.pt(p1.0, p1.1);
            let (x2, y2) = self.pt(p2.0, p2.1);
            let (x, y) = self.pt(p3.0, p3.1);
            out.push(Cmd::CubicTo {
                x1,
                y1,
                x2,
                y2,
                x,
                y,
            });
        }
        out
    }
}

/// The plot box, top-down in the frame.
#[derive(Clone, Copy, Debug)]
struct Rect {
    x0: f64,
    y0: f64,
    x1: f64,
    y1: f64,
}

fn label_width(l: &Label, fonts: &dyn TextHost) -> f64 {
    f64::from(fonts.width(l))
}

/// A horizontal legend's rows (entry indices) and the gap between its
/// entries, for entries `widths` wide (key and text), of texts `labels`
/// wide, at `size`, in a chart `chart_w` wide.
fn legend_rows(widths: &[f64], labels: &[f64], size: f64, chart_w: f64) -> (Vec<Vec<usize>>, f64) {
    let n = widths.len();
    let all: Vec<usize> = (0..n).collect();
    if n < 2 {
        return (vec![all], 0.0);
    }
    let room = |entries: f64| {
        let (a, b, c) = LEGEND_SPAN_MAX;
        a * chart_w + b * entries + c * size
    };
    let entries: f64 = widths.iter().sum();
    let (a, b, c) = LEGEND_SPAN;
    let span = a * labels.iter().sum::<f64>() + (b * n as f64 + c) * size;
    let gap = (span.min(room(entries)) - entries) / (n - 1) as f64;
    let least = WRAP_GAP * size;
    if gap >= least {
        return (vec![all], gap);
    }
    // The most columns whose rows all fit at the least gap, then as few
    // as keep the same number of rows.
    let fits = |columns: usize| {
        all.chunks(columns).all(|row| {
            let entries: f64 = row.iter().map(|&i| widths[i]).sum();
            room(entries) - entries >= (row.len() - 1) as f64 * least
        })
    };
    let most = (1..n).rev().find(|&c| fits(c)).unwrap_or(1);
    let rows = n.div_ceil(most);
    let columns = n.div_ceil(rows);
    (all.chunks(columns).map(<[usize]>::to_vec).collect(), least)
}

fn key_width(key: &Key, k: f64) -> (f64, f64) {
    match key {
        Key::Line(..) => (LINE_KEY, LINE_KEY_GAP),
        _ => (KEY_SIZE * k, KEY_GAP * k),
    }
}

fn draw_marker(painter: &mut Painter, frame: &Frame, m: &MarkerLook, x: f64, y: f64) {
    let r = m.size / 2.0;
    let path = match m.symbol.as_str() {
        "square" => frame.rect(x - r, y - r, x + r, y + r),
        "diamond" => frame.poly(&[(x + r, y), (x, y - r), (x - r, y), (x, y + r)], true),
        "triangle" => frame.poly(&[(x, y - r), (x + r, y + r), (x - r, y + r)], true),
        "dash" => frame.rect(x - r, y - r * 0.2, x + r, y + r * 0.2),
        "dot" => frame.rect(x - r * 0.2, y - r * 0.2, x + r * 0.2, y + r * 0.2),
        "x" | "star" | "plus" => {
            let mut lines = Vec::new();
            if m.symbol != "plus" {
                lines.extend(frame.poly(&[(x - r, y - r), (x + r, y + r)], false));
                lines.extend(frame.poly(&[(x - r, y + r), (x + r, y - r)], false));
            }
            if m.symbol != "x" {
                lines.extend(frame.poly(&[(x - r, y), (x + r, y)], false));
                lines.extend(frame.poly(&[(x, y - r), (x, y + r)], false));
            }
            let stroke = m.stroke.clone().or_else(|| {
                Ctx::solid(&m.fill).map(|rgb| Stroke {
                    rgb,
                    alpha: 1.0,
                    width: 0.75,
                    dash: Vec::new(),
                    cap: LineCap::Flat,
                    join: LineJoin::Round,
                    head: None,
                    tail: None,
                })
            });
            painter.paths(frame.place, vec![lines], None, stroke.as_ref());
            return;
        }
        _ => frame.circle(x, y, r),
    };
    painter.paths(frame.place, vec![path], m.fill.as_ref(), m.stroke.as_ref());
}

/// Draw a prepared chart in its frame.
/// Draw a prepared chart in `place`, its text through `fonts`.
pub fn draw(painter: &mut Painter, fonts: &dyn TextHost, t: &Prepared, place: &Placement) {
    if !place.is_drawable() || place.w <= 0.0 || place.h <= 0.0 {
        return;
    }
    let (w, h) = (place.w, place.h);
    let frame = Frame { place, h };
    if t.background.is_some() || t.border.is_some() {
        painter.paths(
            place,
            vec![frame.rect(0.0, 0.0, w, h)],
            t.background.as_ref(),
            t.border.as_ref(),
        );
    }
    let (left0, right0, bottom0) = (PAD, w - PAD, h - PAD);
    let mut top = PAD;
    let mut texts: Vec<(&Label, f64, f64)> = Vec::new();

    if let Some((title, overlay)) = &t.title {
        let ts = f64::from(title.size());
        let tw = label_width(title, fonts);
        texts.push((title, w / 2.0 - tw / 2.0, PAD + affine(TITLE_BASELINE, ts)));
        if !overlay {
            top = PAD + affine(TITLE_BAND, ts);
        }
    }

    // The legend takes its band from the space left.
    let (mut left, mut right, mut bottom) = (left0, right0, bottom0);
    let mut legend_draw: Vec<(&Entry, f64, f64)> = Vec::new();
    if let Some(l) = t.legend.as_ref().filter(|l| !l.entries.is_empty()) {
        let k = l.size / LABEL_SIZE;
        let widths: Vec<f64> = l
            .entries
            .iter()
            .map(|e| {
                let (kw, gap) = key_width(&e.key, k);
                kw + gap + label_width(&e.label, fonts)
            })
            .collect();
        match l.position {
            LegendPos::Bottom | LegendPos::Top => {
                let line_keys = matches!(l.entries.first().map(|e| &e.key), Some(Key::Line(..)));
                let (rows, gap) = if line_keys {
                    // One row, each entry's gap after it.
                    let gap = |e: &Entry| match e.key {
                        Key::Line(..) => affine(LINE_ENTRY_GAP, l.size),
                        _ => ENTRY_GAP * k,
                    };
                    let gaps: Vec<f64> = l.entries.iter().map(gap).collect();
                    (vec![(0..l.entries.len()).collect::<Vec<_>>()], gaps)
                } else {
                    let labels: Vec<f64> = l
                        .entries
                        .iter()
                        .map(|e| label_width(&e.label, fonts))
                        .collect();
                    let (rows, gap) = legend_rows(&widths, &labels, l.size, w);
                    (rows, vec![gap; l.entries.len()])
                };
                // Columns as wide as their widest entry when the legend wraps.
                let columns = rows.first().map_or(0, Vec::len);
                let mut column_width = vec![0.0f64; columns];
                for row in &rows {
                    for (c, &i) in row.iter().enumerate() {
                        column_width[c] = column_width[c].max(widths[i]);
                    }
                }
                let total: f64 = column_width.iter().sum::<f64>()
                    + rows[0].iter().skip(1).map(|&i| gap[i]).sum::<f64>();
                let shift = if line_keys {
                    LINE_LEGEND_SHIFT
                } else {
                    LEGEND_SHIFT * k
                };
                let pitch = affine(LEGEND_PITCH, l.size);
                let extra = rows.len().saturating_sub(1) as f64;
                // A top legend mirrors a bottom one; a wrapped legend's
                // last row sinks a little further.
                let first = if l.position == LegendPos::Bottom {
                    let sink = if extra > 0.0 { WRAP_SINK } else { 0.0 };
                    bottom0 - affine(LEGEND_SINK, l.size) + sink - extra * pitch
                } else {
                    top + affine(LEGEND_SINK, l.size) + 2.0 * LINE_CENTER * k
                };
                for (r, row) in rows.iter().enumerate() {
                    let mut x = w / 2.0 - total / 2.0 + shift;
                    for (c, &i) in row.iter().enumerate() {
                        legend_draw.push((&l.entries[i], x, first + r as f64 * pitch));
                        x += column_width[c] + gap[i];
                    }
                }
                if !l.overlay {
                    let band = affine(LEGEND_BAND, l.size) + extra * (pitch - WRAP_SINK);
                    if l.position == LegendPos::Bottom {
                        bottom = bottom0 - band;
                    } else {
                        top += band;
                    }
                }
            }
            _ => {
                let ew = widths.iter().copied().fold(0.0, f64::max);
                let pitch = affine(LEGEND_PITCH, l.size);
                let mid = (top + bottom0) / 2.0;
                let first = mid - pitch * (l.entries.len() - 1) as f64 / 2.0;
                let x = if l.position == LegendPos::Left {
                    left0 - LEGEND_OVERHANG
                } else {
                    right0 + LEGEND_OVERHANG - ew
                };
                for (i, e) in l.entries.iter().enumerate() {
                    legend_draw.push((e, x, first + pitch * i as f64 + LINE_CENTER * k));
                }
                if !l.overlay {
                    if l.position == LegendPos::Left {
                        left = x + ew + affine(LEGEND_GAP, l.size);
                    } else {
                        right = x - affine(LEGEND_GAP, l.size);
                    }
                }
            }
        }
    }

    match &t.body {
        Body::Pie(pie) => {
            let d = (right - left).min(bottom - top).max(0.0);
            let (cx, cy) = ((left + right) / 2.0, (top + bottom) / 2.0);
            draw_pie(painter, &frame, pie, cx, cy, d / 2.0);
        }
        Body::Axes(a) => {
            let r = plot_rect(a, fonts, left, top, right, bottom);
            if r.x1 > r.x0 && r.y1 > r.y0 {
                if t.plot_fill.is_some() || t.plot_border.is_some() {
                    painter.paths(
                        place,
                        vec![frame.rect(r.x0, r.y0, r.x1, r.y1)],
                        t.plot_fill.as_ref(),
                        t.plot_border.as_ref(),
                    );
                }
                draw_axes(painter, &frame, a, r, fonts, &mut texts);
            }
        }
        Body::Empty => {}
    }

    for (e, x, baseline) in &legend_draw {
        let k = t.legend.as_ref().map_or(1.0, |l| l.size / LABEL_SIZE);
        let (kw, gap) = key_width(&e.key, k);
        let cy = baseline - LINE_CENTER * k;
        match &e.key {
            Key::Square(fill, stroke) => {
                let s = KEY_SIZE * k;
                painter.paths(
                    place,
                    vec![frame.rect(*x, cy - s / 2.0, x + s, cy + s / 2.0)],
                    fill.as_ref(),
                    stroke.as_ref(),
                );
            }
            Key::Line(stroke, marker) => {
                if let Some(s) = stroke {
                    painter.paths(
                        place,
                        vec![frame.poly(&[(*x, cy), (x + kw, cy)], false)],
                        None,
                        Some(s),
                    );
                }
                if let Some(m) = marker {
                    draw_marker(painter, &frame, m, x + kw / 2.0, cy);
                }
            }
            Key::Marker(marker) => {
                if let Some(m) = marker {
                    draw_marker(painter, &frame, m, x + kw / 2.0, cy);
                }
            }
        }
        texts.push((&e.label, x + kw + gap, *baseline));
    }

    let content: &mut Content = &mut painter.content;
    content.save_state();
    content.transform(place.matrix(painter.page_height));
    for (label, x, baseline) in texts {
        fonts.draw(content, label, x as f32, (h - baseline) as f32);
    }
    content.restore_state();
}

/// `a + b × size`.
fn affine((a, b): (f64, f64), size: f64) -> f64 {
    a + b * size
}

/// Where the plot goes inside `left`..`right`, `top`..`bottom`.
fn plot_rect(a: &Axes, fonts: &dyn TextHost, left: f64, top: f64, right: f64, bottom: f64) -> Rect {
    let mut r = Rect {
        x0: left,
        y0: top,
        x1: right,
        y1: bottom,
    };
    // The vertical axis' labels, at the left.
    if !a.y.labels.is_empty() {
        let k = a.y.size / LABEL_SIZE;
        let widest =
            a.y.labels
                .iter()
                .map(|l| label_width(l, fonts))
                .fold(0.0, f64::max);
        r.x0 = r.x0.max(left - LABEL_OUTDENT + widest + LABEL_GAP * k);
        if a.y.labels_on_edges() {
            r.y0 += (HALF_LINE * a.y.size - TOP_REACH).max(0.0);
        }
    }
    // The horizontal axis' labels, under the plot.
    if !a.x.labels.is_empty() {
        r.y1 -= affine(AXIS_BAND, a.x.size).max(0.0);
        if a.x.labels_on_edges() {
            let (first, last) = (a.x.labels.first(), a.x.labels.last());
            let (first, last) = if a.x.reversed() {
                (last, first)
            } else {
                (first, last)
            };
            if let Some(l) = first {
                r.x0 = r.x0.max(left + label_width(l, fonts) / 2.0);
            }
            if let Some(l) = last {
                r.x1 = r.x1.min(right - label_width(l, fonts) / 2.0);
            }
        }
    }
    r
}

/// Position along an axis spanning `from`..`to` (`from` is where the
/// axis starts: left, or bottom).
fn along(axis: &AxisPrep, from: f64, to: f64) -> impl Fn(f64) -> f64 + use<> {
    let rev = axis.reversed();
    move |f: f64| {
        let f = if rev { 1.0 - f } else { f };
        from + (to - from) * f
    }
}

fn value_fraction(s: &Scale, v: f64) -> f64 {
    if s.max > s.min {
        (v - s.min) / (s.max - s.min)
    } else {
        0.0
    }
}

fn draw_axes<'l>(
    painter: &mut Painter,
    frame: &Frame,
    a: &'l Axes,
    r: Rect,
    fonts: &dyn TextHost,
    texts: &mut Vec<(&'l Label, f64, f64)>,
) {
    let place = frame.place;
    let xpos = along(&a.x, r.x0, r.x1);
    let ypos = along(&a.y, r.y1, r.y0);
    // Where each axis crosses the other: zero on a value axis, the start
    // of a category one.
    let cross = |axis: &AxisPrep| match &axis.scale {
        AxisScale::Value(s) => value_fraction(s, 0f64.clamp(s.min, s.max)),
        AxisScale::Category { .. } => 0.0,
    };
    let x_cross = cross(&a.x);
    let y_cross = cross(&a.y);

    // Gridlines: the vertical axis' run across, the horizontal one's up.
    for (axis, vertical) in [(&a.x, false), (&a.y, true)] {
        let Some(stroke) = &axis.gridlines else {
            continue;
        };
        // The other axis' line runs where it crosses this one.
        let (other, at) = if vertical {
            (&a.x, y_cross)
        } else {
            (&a.y, x_cross)
        };
        let skip = other.line.as_ref().map(|_| at);
        let fractions = tick_fractions(axis);
        let mut paths = Vec::new();
        for f in fractions {
            if skip.is_some_and(|s| (s - f).abs() < 1e-9) {
                continue;
            }
            paths.push(if vertical {
                let y = ypos(f);
                frame.poly(&[(r.x0, y), (r.x1, y)], false)
            } else {
                let x = xpos(f);
                frame.poly(&[(x, r.y1), (x, r.y0)], false)
            });
        }
        painter.paths(place, paths, None, Some(stroke));
    }

    // Filled series first.
    for (plot, looks) in &a.plots {
        match plot.kind {
            PlotKind::Bar {
                gap_width, overlap, ..
            } => draw_bars(painter, frame, a, r, plot, looks, gap_width, overlap),
            PlotKind::Area => draw_areas(painter, frame, a, r, plot, looks),
            _ => {}
        }
    }

    // Axis lines and tick marks.
    for (axis, vertical) in [(&a.x, false), (&a.y, true)] {
        let Some(stroke) = &axis.line else {
            continue;
        };
        let (p0, p1) = if vertical {
            let x = xpos(x_cross);
            ((x, r.y1), (x, r.y0))
        } else {
            let y = ypos(y_cross);
            ((r.x0, y), (r.x1, y))
        };
        let mut paths = vec![frame.poly(&[p0, p1], false)];
        painter.paths(place, std::mem::take(&mut paths), None, Some(stroke));
        let tick = axis.axis.map_or(TickMark::None, |a| a.major_tick);
        let (inside, outside) = match tick {
            TickMark::None => (0.0, 0.0),
            TickMark::Inside => (TICK, 0.0),
            TickMark::Outside => (0.0, TICK),
            TickMark::Cross => (TICK, TICK),
        };
        if inside + outside > 0.0 {
            for f in tick_marks(axis) {
                paths.push(if vertical {
                    let y = ypos(f);
                    frame.poly(&[(p0.0 - outside, y), (p0.0 + inside, y)], false)
                } else {
                    let x = xpos(f);
                    frame.poly(&[(x, p0.1 - inside), (x, p0.1 + outside)], false)
                });
            }
            painter.paths(place, paths, None, Some(stroke));
        }
    }

    // Lines and markers over the axes.
    for (plot, looks) in &a.plots {
        if matches!(plot.kind, PlotKind::Line { .. } | PlotKind::Scatter) {
            draw_lines(painter, frame, a, r, plot, looks);
        }
    }

    // Tick labels.
    let label_at = |axis: &AxisPrep, i: usize, n: usize| -> f64 {
        match &axis.scale {
            AxisScale::Value(s) => value_fraction(s, s.value(i)),
            AxisScale::Category { mid: true, .. } if n > 1 => i as f64 / (n - 1) as f64,
            _ => (i as f64 + 0.5) / n.max(1) as f64,
        }
    };
    let ky = a.y.size / LABEL_SIZE;
    for (i, l) in a.y.labels.iter().enumerate() {
        let y = ypos(label_at(&a.y, i, a.y.labels.len()));
        let x = r.x0 - LABEL_GAP * ky - label_width(l, fonts);
        texts.push((l, x, y + LINE_CENTER * ky));
    }
    let kx = a.x.size / LABEL_SIZE;
    for (i, l) in a.x.labels.iter().enumerate() {
        let x = xpos(label_at(&a.x, i, a.x.labels.len()));
        texts.push((
            l,
            x - label_width(l, fonts) / 2.0,
            r.y1 + AXIS_BASELINE * kx,
        ));
    }
}

/// Fractions along an axis where its gridlines go.
fn tick_fractions(axis: &AxisPrep) -> Vec<f64> {
    match &axis.scale {
        AxisScale::Value(s) => (0..s.ticks())
            .map(|i| value_fraction(s, s.value(i)))
            .collect(),
        AxisScale::Category { count, mid } => {
            let n = *count;
            if *mid {
                (0..n)
                    .map(|i| {
                        if n > 1 {
                            i as f64 / (n - 1) as f64
                        } else {
                            0.5
                        }
                    })
                    .collect()
            } else {
                (0..=n).map(|i| i as f64 / n.max(1) as f64).collect()
            }
        }
    }
}

/// Fractions where tick marks go: the gridlines' places.
fn tick_marks(axis: &AxisPrep) -> Vec<f64> {
    tick_fractions(axis)
}

/// A category's centre (or point, between gridlines) as a fraction.
fn category_fraction(axis: &AxisPrep, i: usize) -> f64 {
    match axis.scale {
        AxisScale::Category { count, mid: true } if count > 1 => i as f64 / (count - 1) as f64,
        AxisScale::Category { count, .. } => (i as f64 + 0.5) / count.max(1) as f64,
        AxisScale::Value(_) => 0.0,
    }
}

#[allow(clippy::too_many_arguments)]
fn draw_bars(
    painter: &mut Painter,
    frame: &Frame,
    a: &Axes,
    r: Rect,
    plot: &Plot,
    looks: &[SeriesLook],
    gap_width: f64,
    overlap: f64,
) {
    let (cat, val) = if a.categories_vertical {
        (&a.y, &a.x)
    } else {
        (&a.x, &a.y)
    };
    let AxisScale::Category { count, .. } = cat.scale else {
        return;
    };
    let AxisScale::Value(scale) = &val.scale else {
        return;
    };
    let (c0, c1) = if a.categories_vertical {
        (r.y1, r.y0)
    } else {
        (r.x0, r.x1)
    };
    let (v0, v1) = if a.categories_vertical {
        (r.x0, r.x1)
    } else {
        (r.y1, r.y0)
    };
    let vpos = along(val, v0, v1);
    let band = (c1 - c0) / count.max(1) as f64;
    let stacked = matches!(plot.grouping, Grouping::Stacked | Grouping::PercentStacked);
    let n = if stacked {
        1.0
    } else {
        plot.series.len().max(1) as f64
    };
    let ov = if stacked { 1.0 } else { overlap / 100.0 };
    let gap = gap_width / 100.0;
    let bar = band / (n - (n - 1.0) * ov + gap);
    let base = value_fraction(scale, 0f64.clamp(scale.min, scale.max));
    let mut pos = vec![0.0; count];
    let mut neg = vec![0.0; count];
    let totals: Vec<f64> = (0..count)
        .map(|i| {
            plot.series
                .iter()
                .map(|s| {
                    s.values
                        .numbers
                        .get(i)
                        .copied()
                        .flatten()
                        .unwrap_or(0.0)
                        .abs()
                })
                .sum()
        })
        .collect();
    for (si, (s, look)) in plot.series.iter().zip(looks).enumerate() {
        let mut paths = Vec::new();
        let mut own = Vec::new();
        for i in 0..count {
            let Some(mut v) = s.values.numbers.get(i).copied().flatten() else {
                continue;
            };
            if plot.grouping == Grouping::PercentStacked {
                v = if totals[i] > 0.0 { v / totals[i] } else { 0.0 };
            }
            let (from, to) = if stacked {
                let acc = if v >= 0.0 { &mut pos[i] } else { &mut neg[i] };
                let from = *acc;
                *acc += v;
                (value_fraction(scale, from), value_fraction(scale, *acc))
            } else {
                (base, value_fraction(scale, v))
            };
            let slot = if stacked { 0.0 } else { si as f64 };
            // Along the category axis, from its start.
            let start = i as f64 * band + gap * bar / 2.0 + slot * (1.0 - ov) * bar;
            let (s0, s1) = if cat.reversed() {
                let total = c1 - c0;
                (total - start - bar, total - start)
            } else {
                (start, start + bar)
            };
            let (b0, b1) = (c0 + s0, c0 + s1);
            let (e0, e1) = (vpos(from.clamp(0.0, 1.0)), vpos(to.clamp(0.0, 1.0)));
            let path = if a.categories_vertical {
                frame.rect(e0, b0, e1, b1)
            } else {
                frame.rect(b0, e0, b1, e1)
            };
            match look.points.iter().find(|p| p.0 == i) {
                Some(p) => own.push((path, p)),
                None => paths.push(path),
            }
        }
        painter.paths(frame.place, paths, look.fill.as_ref(), look.stroke.as_ref());
        for (path, (_, fill, stroke)) in own {
            painter.paths(frame.place, vec![path], fill.as_ref(), stroke.as_ref());
        }
    }
}

/// The points of each series along the categories, cumulative when
/// stacked: (category fraction, value fraction) or None for a gap.
fn series_points(plot: &Plot, a: &Axes, scale: &Scale) -> Vec<Vec<Option<(f64, f64)>>> {
    let AxisScale::Category { count, .. } = a.x.scale else {
        return Vec::new();
    };
    let stacked = matches!(plot.grouping, Grouping::Stacked | Grouping::PercentStacked);
    let mut acc = vec![0.0; count];
    let totals: Vec<f64> = (0..count)
        .map(|i| {
            plot.series
                .iter()
                .map(|s| s.values.numbers.get(i).copied().flatten().unwrap_or(0.0))
                .sum()
        })
        .collect();
    plot.series
        .iter()
        .map(|s| {
            (0..count)
                .map(|i| {
                    let v = s.values.numbers.get(i).copied().flatten();
                    let v = match (v, stacked) {
                        (None, false) => return None,
                        (v, true) => {
                            acc[i] += v.unwrap_or(0.0);
                            acc[i]
                        }
                        (Some(v), false) => v,
                    };
                    let v = if plot.grouping == Grouping::PercentStacked && totals[i] != 0.0 {
                        v / totals[i]
                    } else {
                        v
                    };
                    Some((category_fraction(&a.x, i), value_fraction(scale, v)))
                })
                .collect()
        })
        .collect()
}

fn draw_areas(
    painter: &mut Painter,
    frame: &Frame,
    a: &Axes,
    r: Rect,
    plot: &Plot,
    looks: &[SeriesLook],
) {
    let AxisScale::Value(scale) = &a.y.scale else {
        return;
    };
    let xpos = along(&a.x, r.x0, r.x1);
    let ypos = along(&a.y, r.y1, r.y0);
    let base = value_fraction(scale, 0f64.clamp(scale.min, scale.max));
    let series = series_points(plot, a, scale);
    let stacked = matches!(plot.grouping, Grouping::Stacked | Grouping::PercentStacked);
    for (si, (pts, look)) in series.iter().zip(looks).enumerate() {
        let top: Vec<(f64, f64)> = pts
            .iter()
            .map(|p| p.unwrap_or((0.0, base)))
            .map(|(x, y)| (xpos(x), ypos(y.clamp(0.0, 1.0))))
            .collect();
        if top.is_empty() {
            continue;
        }
        let below: Vec<(f64, f64)> = if stacked && si > 0 {
            series[si - 1]
                .iter()
                .map(|p| p.unwrap_or((0.0, base)))
                .map(|(x, y)| (xpos(x), ypos(y.clamp(0.0, 1.0))))
                .rev()
                .collect()
        } else {
            vec![(top[top.len() - 1].0, ypos(base)), (top[0].0, ypos(base))]
        };
        let mut poly = top;
        poly.extend(below);
        painter.paths(
            frame.place,
            vec![frame.poly(&poly, true)],
            look.fill.as_ref(),
            look.stroke.as_ref(),
        );
    }
}

fn draw_lines(
    painter: &mut Painter,
    frame: &Frame,
    a: &Axes,
    r: Rect,
    plot: &Plot,
    looks: &[SeriesLook],
) {
    let xpos = along(&a.x, r.x0, r.x1);
    let ypos = along(&a.y, r.y1, r.y0);
    let AxisScale::Value(yscale) = &a.y.scale else {
        return;
    };
    let series: Vec<Vec<Option<(f64, f64)>>> = if matches!(plot.kind, PlotKind::Scatter) {
        let AxisScale::Value(xscale) = &a.x.scale else {
            return;
        };
        plot.series
            .iter()
            .map(|s| {
                s.values
                    .numbers
                    .iter()
                    .enumerate()
                    .map(|(i, v)| {
                        v.map(|v| {
                            (
                                value_fraction(xscale, scatter_x(s, i)),
                                value_fraction(yscale, v),
                            )
                        })
                    })
                    .collect()
            })
            .collect()
    } else {
        series_points(plot, a, yscale)
    };
    for (pts, look) in series.iter().zip(looks) {
        let placed: Vec<Option<(f64, f64)>> = pts
            .iter()
            .map(|p| p.map(|(x, y)| (xpos(x), ypos(y))))
            .collect();
        if let Some(stroke) = &look.stroke {
            let mut paths = Vec::new();
            for run in placed.split(|p| p.is_none()) {
                let run: Vec<(f64, f64)> = run.iter().flatten().copied().collect();
                if run.len() > 1 {
                    paths.push(frame.poly(&run, false));
                }
            }
            painter.paths(frame.place, paths, None, Some(stroke));
        }
        if let Some(m) = &look.marker {
            for (x, y) in placed.iter().flatten() {
                draw_marker(painter, frame, m, *x, *y);
            }
        }
    }
}

/// A pie, or a doughnut's rings: the series split the band between the
/// hole and the edge evenly, the first innermost (probe-charts, xlsx).
fn draw_pie(painter: &mut Painter, frame: &Frame, pie: &Pie, cx: f64, cy: f64, r: f64) {
    if r <= 0.0 {
        return;
    }
    let (first, hole) = match pie.plot.kind {
        PlotKind::Pie { first_slice } => (first_slice, 0.0),
        PlotKind::Doughnut { first_slice, hole } => (first_slice, hole / 100.0),
        _ => (0.0, 0.0),
    };
    let n = pie.rings.len().max(1) as f64;
    for (k, ring) in pie.rings.iter().enumerate() {
        let inner = r * (hole + (1.0 - hole) * k as f64 / n);
        let outer = r * (hole + (1.0 - hole) * (k + 1) as f64 / n);
        draw_ring(painter, frame, ring, (cx, cy), (inner, outer), first);
    }
}

fn draw_ring(
    painter: &mut Painter,
    frame: &Frame,
    slices: &[Slice],
    (cx, cy): (f64, f64),
    (inner, r): (f64, f64),
    first: f64,
) {
    let total: f64 = slices.iter().map(|s| s.0).sum();
    if total <= 0.0 || r <= 0.0 {
        return;
    }
    let mut a0 = first;
    for (v, fill, stroke) in slices {
        let sweep = 360.0 * v / total;
        if sweep <= 0.0 {
            continue;
        }
        let a1 = a0 + sweep;
        let mut path = Vec::new();
        if inner > 0.0 {
            path.extend(frame.arc(cx, cy, r, a0, a1, true));
            path.extend(frame.arc(cx, cy, inner, a1, a0, false));
        } else if sweep >= 360.0 {
            path.extend(frame.circle(cx, cy, r));
        } else {
            let (x, y) = frame.pt(cx, cy);
            path.push(Cmd::MoveTo(x, y));
            path.extend(frame.arc(cx, cy, r, a0, a1, false));
        }
        path.push(Cmd::Close);
        painter.paths(frame.place, vec![path], fill.as_ref(), stroke.as_ref());
        a0 = a1;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn automatic_scales_as_powerpoint() {
        // probe-charts: maxima 5, 12.3 (stacked), 32, 3.2 and 2.6.
        assert_eq!(auto_scale(2.0, 5.0, None, false), (0.0, 6.0, 1.0));
        assert_eq!(auto_scale(0.0, 12.3, None, false), (0.0, 14.0, 2.0));
        assert_eq!(auto_scale(12.0, 32.0, None, false), (0.0, 35.0, 5.0));
        assert_eq!(auto_scale(0.8, 3.2, None, false), (0.0, 3.5, 0.5));
        assert_eq!(auto_scale(0.7, 2.6, None, false), (0.0, 3.0, 0.5));
        assert_eq!(auto_scale(0.0, 0.0, None, false).1, 1.0);
        let (min, max, step) = auto_scale(-4.0, 2.0, None, false);
        assert!(min < -4.0 && max > 2.0 && step > 0.0);
    }

    #[test]
    fn hostile_values_still_scale() {
        for (lo, hi) in [
            (f64::NAN, f64::INFINITY),
            (f64::NEG_INFINITY, f64::NAN),
            (1e-300, 2e-300),
            (-1e308, 1e308),
            (5e15, 5e15 + 1.0),
        ] {
            let (min, max, step) = auto_scale(lo, hi, None, false);
            assert!(
                min.is_finite() && max.is_finite() && step > 0.0,
                "{lo} {hi}"
            );
            assert!(
                max > min && (max - min) / step <= MAX_TICKS as f64 + 1.0,
                "{lo} {hi}"
            );
        }
    }

    #[test]
    fn numbers_as_pt_br() {
        assert_eq!(format_number(0.5, "General", false), "0,5");
        assert_eq!(format_number(0.1 + 0.2, "General", false), "0,3");
        assert_eq!(format_number(37261.0, "m/d/yyyy", false), "05/01/2002");
        assert_eq!(format_number(0.25, "0%", false), "25%");
    }
}
