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
//! What a chart shows beyond that (data labels, axis titles, manual
//! layouts, secondary axes, trend lines, turned labels, data tables, radars
//! and bubbles) is in pptx/probe-chart-details.
//!
//! Left out (ponytail): 3-D, date axes spaced by their dates, categories of
//! several levels, up and down bars, surfaces and stock charts' own looks.

use drawingml::chart::{
    Axis, AxisKind, ChartSpace, Crossing, DataLabel, DataTable, ErrorBars, Grouping, LabelPlace,
    Layout, LegendPos, Look, Plot, PlotKind, Series, Side, Title, Trendline, Values,
};
use drawingml::color::ColorTransforms;
use drawingml::props::{BaseColor, Color, Fill, LineCap, LineJoin};
use drawingml::text::{RunKind, RunProps};
use pdf_out::canvas::Content;
use xlsx::numfmt::{PT_BR, builtin_code, format_value};
use xlsx::sheet::CellValue;

use crate::colors::Scheme;
use crate::paint::{Paint, Stroke};

mod draw;
pub use draw::draw;
use draw::value_fraction;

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
struct SeriesLook<'c> {
    fill: Option<Paint>,
    stroke: Option<Stroke>,
    marker: Option<MarkerLook>,
    /// Points with their own look (`c:dPt`): index, fill, outline.
    points: Vec<(usize, Option<Paint>, Option<Stroke>)>,
    /// By point index.
    labels: Vec<Option<PointLabel>>,
    trends: Vec<Trend<'c>>,
    errors: Vec<(&'c ErrorBars, Option<Stroke>)>,
}

#[derive(Clone, Debug)]
enum Key {
    Square(Option<Paint>, Option<Stroke>),
    Line(Option<Stroke>, Option<MarkerLook>),
    Marker(Option<MarkerLook>),
    Circle(Option<Paint>, Option<Stroke>),
    Trend(Option<Stroke>),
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
    layout: Option<Layout>,
}

/// A value axis' scale: its ends and where its ticks go.
#[derive(Clone, Debug)]
struct Scale {
    min: f64,
    max: f64,
    /// `c:logBase`.
    log: Option<f64>,
    ticks: Vec<f64>,
    minor: Vec<f64>,
}

/// What a value axis' scale and labels are chosen from, once its length is
/// known.
#[derive(Clone, Debug)]
struct Spec {
    lo: f64,
    hi: f64,
    /// Of the range, left free past the values.
    pad: f64,
    percent: bool,
    code: String,
    date1904: bool,
    /// None when the labels are hidden.
    text: Option<RunProps>,
}

impl Spec {
    fn text(&self, axis: Option<&Axis>, v: f64) -> String {
        let unit = axis.and_then(|a| a.display_unit).unwrap_or(1.0);
        format_number(v / unit, &self.code, self.date1904)
    }

    /// The scale with the first step whose intervals `fits` takes, and its
    /// labels.
    fn scale(&self, axis: Option<&Axis>, fits: &dyn Fn(f64, f64) -> bool) -> (Scale, Vec<Label>) {
        let scale = match axis.and_then(|a| a.log_base) {
            Some(base) if !self.percent => log_scale(self.lo, self.hi, axis, base),
            _ => {
                let (min, max, step) =
                    auto_scale(self.lo, self.hi, axis, (self.percent, self.pad), fits);
                let ticks = |step: f64| -> Vec<f64> {
                    let n = ((max - min) / step + 1e-6).floor().max(0.0) as usize + 1;
                    (0..n.min(MAX_TICKS))
                        .map(|i| min + step * i as f64)
                        .collect()
                };
                // Five to a major step unless it names its own.
                let minor = axis
                    .and_then(|a| a.minor_unit)
                    .filter(|u| (max - min) / u <= MAX_TICKS as f64)
                    .unwrap_or(step / 5.0);
                Scale {
                    min,
                    max,
                    log: None,
                    ticks: ticks(step),
                    minor: ticks(minor),
                }
            }
        };
        let labels = match &self.text {
            Some(props) => scale
                .ticks
                .iter()
                .map(|&v| Label::new(&self.text(axis, v), props.clone()))
                .collect(),
            None => Vec::new(),
        };
        (scale, labels)
    }
}

/// A logarithmic scale: whole powers of `base` around the positive values.
fn log_scale(lo: f64, hi: f64, axis: Option<&Axis>, base: f64) -> Scale {
    let power = |v: f64| (v.log(base) * 1e9).round() / 1e9;
    let own = |v: Option<f64>| v.filter(|v| *v > 0.0);
    let hi = if hi > 0.0 { hi } else { 1.0 };
    let lo = if lo > 0.0 {
        lo.min(1.0).max(hi * 1e-30)
    } else {
        1.0
    };
    let min = own(axis.and_then(|a| a.min)).map_or_else(|| power(lo).floor(), |v| v.log(base));
    let max = own(axis.and_then(|a| a.max)).map_or_else(|| power(hi).ceil(), |v| v.log(base));
    let max = max.max(min + 1.0);
    let powers = (0..).map(|i| min.ceil() + f64::from(i));
    let powers: Vec<f64> = powers.take_while(|p| *p <= max + 1e-9).take(300).collect();
    let minor = powers
        .iter()
        .flat_map(|p| (2..base.min(10.0) as i32).map(move |k| base.powf(*p) * f64::from(k)));
    let top = base.powf(max);
    Scale {
        min: base.powf(min),
        max: top,
        log: Some(base),
        minor: minor.filter(|v| *v < top).collect(),
        ticks: powers.iter().map(|p| base.powf(*p)).collect(),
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
    /// Of a value axis: how to choose its scale.
    spec: Option<Spec>,
    /// Tick labels (categories' or values'); empty when hidden.
    labels: Vec<Label>,
    size: f64,
    gridlines: Option<Stroke>,
    minor_gridlines: Option<Stroke>,
    line: Option<Stroke>,
    title: Option<AxisTitle>,
    /// The labels as laid out: their lines, how they turn (degrees
    /// clockwise), one in how many shows, and the room they take across
    /// the axis.
    lines: Vec<Vec<Label>>,
    angle: f64,
    skip: usize,
    band: f64,
}

#[derive(Clone, Debug)]
struct AxisTitle {
    label: Label,
    rotation: Option<f64>,
    layout: Option<Layout>,
    overlay: bool,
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

    /// Where this axis crosses `other`, as a fraction along it.
    fn crossing(&self, other: &AxisPrep) -> f64 {
        let at = self.axis.map_or(Crossing::AutoZero, |a| a.crossing);
        match (&other.scale, at) {
            (_, Crossing::Min) => 0.0,
            (_, Crossing::Max) => 1.0,
            (AxisScale::Value(s), Crossing::At(v)) => value_fraction(s, v.clamp(s.min, s.max)),
            (AxisScale::Value(s), _) => value_fraction(s, 0f64.clamp(s.min, s.max)),
            (AxisScale::Category { count, .. }, Crossing::At(n)) => {
                ((n - 1.0) / (*count).max(1) as f64).clamp(0.0, 1.0)
            }
            _ => 0.0,
        }
    }

    /// Where its labels stand along `other`: 0 at the bottom or left edge,
    /// 1 at the far one.
    fn label_side(&self, other: &AxisPrep) -> f64 {
        let f = match self.axis.map_or(LabelPlace::NextTo, |a| a.label_place) {
            LabelPlace::NextTo => self.crossing(other),
            LabelPlace::Low => 0.0,
            LabelPlace::High => 1.0,
        };
        if other.reversed() { 1.0 - f } else { f }
    }
}

/// A trend line as drawn.
#[derive(Clone, Debug)]
struct Trend<'c> {
    line: &'c Trendline,
    stroke: Option<Stroke>,
    name: String,
}

/// A data label as drawn.
#[derive(Clone, Debug)]
struct PointLabel {
    lines: Vec<Label>,
    position: Option<String>,
    rotation: f64,
    fill: Option<Paint>,
    stroke: Option<Stroke>,
    /// `c:layout`: how far it was moved, in fractions of the chart.
    offset: (f64, f64),
}

/// A plot with its series as drawn.
#[derive(Clone, Debug)]
struct PlotPrep<'c> {
    plot: &'c Plot,
    looks: Vec<SeriesLook<'c>>,
    high_low: Option<Stroke>,
    drop: Option<Stroke>,
}

/// The plots drawn against one pair of axes.
#[derive(Clone, Debug)]
struct Group<'c> {
    plots: Vec<PlotPrep<'c>>,
    /// The horizontal axis (categories of a column chart, values of a bar
    /// or scatter chart) and the vertical one.
    x: AxisPrep<'c>,
    y: AxisPrep<'c>,
    /// Bars run along x: the categories are on the vertical axis.
    categories_vertical: bool,
}

/// `c:dTable` as drawn: its categories, and each series' key and values.
#[derive(Clone, Debug)]
struct Table<'c> {
    table: &'c DataTable,
    stroke: Option<Stroke>,
    size: f64,
    header: Vec<Label>,
    rows: Vec<(Key, Label, Vec<Label>)>,
}

#[derive(Clone, Debug)]
struct Axes<'c> {
    /// The primary axes' plots, then the secondary's.
    groups: Vec<Group<'c>>,
    table: Option<Table<'c>>,
    /// `c:dispBlanksAs`.
    blanks: Option<&'c str>,
}

/// Each point's part of the whole, rounded to a percentage of `decimals`
/// so that together they make 100: of 58.57, 22.86, 10 and 8.57 % Office
/// shows 58, 23, 10 and 9 (probe-chart-details). What rounding adds comes
/// off the parts it raised the most, the largest first.
fn shares(values: &[Option<f64>], decimals: usize) -> Vec<f64> {
    let value = |v: &Option<f64>| v.unwrap_or(0.0).max(0.0);
    let total: f64 = values.iter().map(value).sum();
    if total <= 0.0 {
        return vec![0.0; values.len()];
    }
    let unit = 100.0 * 10f64.powi(decimals.min(9) as i32);
    let exact: Vec<f64> = values.iter().map(|v| value(v) / total * unit).collect();
    let mut out: Vec<f64> = exact.iter().map(|v| v.round()).collect();
    let extra = out.iter().sum::<f64>() - unit;
    let step = extra.signum();
    let mut order: Vec<usize> = (0..out.len()).filter(|&i| exact[i] > 0.0).collect();
    order.sort_by(|&a, &b| {
        let raised = |i: usize| ((out[i] - exact[i]) * step * 1e6).round();
        let raised = raised(b).total_cmp(&raised(a));
        raised.then(exact[b].total_cmp(&exact[a]))
    });
    for &i in order.iter().take(extra.abs().round() as usize) {
        out[i] -= step;
    }
    out.iter().map(|v| v / unit).collect()
}

/// A point's value with its fill and outline.
type Slice = (f64, Option<Paint>, Option<Stroke>);

#[derive(Clone, Debug)]
struct Pie<'c> {
    plot: &'c Plot,
    /// Each ring's points (one ring in a pie, a doughnut's series from the
    /// inside out), with their fills and outlines.
    rings: Vec<Vec<Slice>>,
    labels: Vec<Vec<Option<PointLabel>>>,
}

#[derive(Clone, Debug)]
enum Body<'c> {
    Axes(Box<Axes<'c>>),
    Radar(Box<Group<'c>>),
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
    title: Option<TitlePrep>,
    legend: Option<LegendPrep>,
    body: Body<'c>,
    plot_layout: Option<Layout>,
    /// Characters the layout may still add: the ellipsis of a label cut
    /// short, and the labels of every scale an axis may choose.
    extra: Vec<Label>,
}

/// The chart's title: its paragraphs.
#[derive(Clone, Debug)]
struct TitlePrep {
    lines: Vec<Label>,
    overlay: bool,
    layout: Option<Layout>,
}

impl Prepared<'_> {
    /// Every text the chart draws, for the converter to gather fonts.
    pub fn labels(&self) -> Vec<&Label> {
        let mut labels: Vec<&Label> = self.extra.iter().collect();
        labels.extend(self.title.iter().flat_map(|t| &t.lines));
        if let Some(l) = &self.legend {
            labels.extend(l.entries.iter().map(|e| &e.label));
        }
        let groups: &[Group] = match &self.body {
            Body::Axes(a) => {
                if let Some(t) = &a.table {
                    labels.extend(&t.header);
                    for (_, name, values) in &t.rows {
                        labels.push(name);
                        labels.extend(values);
                    }
                }
                &a.groups
            }
            Body::Radar(g) => std::slice::from_ref(g),
            Body::Pie(p) => {
                let points = p.labels.iter().flatten().flatten();
                labels.extend(points.flat_map(|l| &l.lines));
                &[]
            }
            Body::Empty => &[],
        };
        for g in groups {
            for a in [&g.x, &g.y] {
                labels.extend(&a.labels);
                labels.extend(a.title.as_ref().map(|t| &t.label));
            }
            for look in g.plots.iter().flat_map(|p| &p.looks) {
                labels.extend(look.labels.iter().flatten().flat_map(|l| &l.lines));
            }
        }
        labels
    }
}

struct Ctx<'a, 'c> {
    chart: &'c ChartSpace,
    colors: &'a dyn Scheme,
}

impl<'c> Ctx<'_, 'c> {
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

    fn series_name(&self, s: &Series) -> String {
        let own = s.name.clone();
        own.unwrap_or_else(|| format!("Série{}", s.index + 1))
    }

    /// The data labels of a series, by point: its own (`c:dLbl` over
    /// `c:dLbls`), else its plot's.
    fn point_labels(&self, plot: &Plot, s: &Series) -> Vec<Option<PointLabel>> {
        let Some(set) = s.labels.as_ref().or(plot.labels.as_ref()) else {
            return Vec::new();
        };
        let values = &s.values;
        let pie = matches!(plot.kind, PlotKind::Pie { .. } | PlotKind::Doughnut { .. });
        let none = DataLabel::default();
        let one = |i: usize| -> Option<PointLabel> {
            let v = values.numbers[i]?;
            let own = set.points.iter().find(|(p, _)| *p == i).map(|(_, l)| l);
            let l = own.unwrap_or(&none);
            let all = &set.all;
            if own.map_or(all.deleted, |l| l.deleted) {
                return None;
            }
            let shows = |f: fn(&DataLabel) -> Option<bool>| f(l).or(f(all)).unwrap_or(false);
            let props = l.text.over(&all.text);
            let value = || {
                let code = match l.format.as_ref().or(all.format.as_ref()) {
                    Some((code, false)) if !(shows(|l| l.percent) && !shows(|l| l.value)) => code,
                    _ => values.format.as_deref().unwrap_or("General"),
                };
                format_number(v, code, self.chart.date1904)
            };
            let percent = || {
                let code = match l.format.as_ref().or(all.format.as_ref()) {
                    Some((code, false)) if code.contains('%') => code.as_str(),
                    _ => "0%",
                };
                let decimals = code.split_once('.').map_or(0, |(_, d)| {
                    d.chars().take_while(|c| matches!(c, '0' | '#')).count()
                });
                let share = shares(&values.numbers, decimals)[i];
                format_number(share, code, self.chart.date1904)
            };
            let category = || category_text(&[plot], i, None, self.chart.date1904);
            let lines: Vec<Label> = match &l.rich {
                Some(rich) => rich
                    .paragraphs
                    .iter()
                    .map(|p| {
                        let mut text = String::new();
                        let mut own = None;
                        for run in &p.runs {
                            match &run.kind {
                                RunKind::Text(s) => text.push_str(s),
                                RunKind::Field { kind, text: shown } => {
                                    match kind.as_deref().unwrap_or("") {
                                        "VALUE" | "YVALUE" => text.push_str(&value()),
                                        "PERCENTAGE" => text.push_str(&percent()),
                                        "CATEGORYNAME" | "XVALUE" => text.push_str(&category()),
                                        "SERIESNAME" => text.push_str(&self.series_name(s)),
                                        _ => text.push_str(shown),
                                    }
                                }
                                RunKind::Break => text.push(' '),
                            }
                            own.get_or_insert_with(|| run.props.clone());
                        }
                        let own = own.unwrap_or_default().over(&p.props.run);
                        self.label(&text, &own.over(&props))
                    })
                    .collect(),
                None => {
                    let mut parts = Vec::new();
                    if shows(|l| l.series) {
                        parts.push(self.series_name(s));
                    }
                    if shows(|l| l.category) {
                        parts.push(category());
                    }
                    if shows(|l| l.value) {
                        parts.push(value());
                    }
                    if pie && shows(|l| l.percent) {
                        parts.push(percent());
                    }
                    if shows(|l| l.bubble_size)
                        && let Some(size) = s.sizes.numbers.get(i).copied().flatten()
                    {
                        parts.push(format_number(size, "General", false));
                    }
                    // A name and a percentage go one over the other.
                    let stacked = pie && shows(|l| l.percent) && shows(|l| l.category);
                    let automatic = if stacked { "\n" } else { "; " };
                    let separator = l.separator.as_deref().or(all.separator.as_deref());
                    parts
                        .join(separator.unwrap_or(automatic))
                        .split('\n')
                        .filter(|t| !t.trim().is_empty())
                        .map(|t| self.label(t, &props))
                        .collect()
                }
            };
            if lines.is_empty() {
                return None;
            }
            let layout = l.layout.unwrap_or_default();
            let look = |l: &DataLabel| self.look_fill(&l.look);
            let line = |l: &DataLabel| self.look_stroke(&l.look);
            Some(PointLabel {
                lines,
                position: l.position.clone().or_else(|| all.position.clone()),
                rotation: l.rotation.or(all.rotation).unwrap_or(0.0),
                fill: look(l).or_else(|| look(all)).flatten(),
                stroke: line(l).or_else(|| line(all)).flatten(),
                offset: (layout.x.unwrap_or(0.0), layout.y.unwrap_or(0.0)),
            })
        };
        (0..values.len().min(MAX_TICKS)).map(one).collect()
    }

    fn series_look(&self, plot: &'c Plot, s: &'c Series, index: usize) -> SeriesLook<'c> {
        let auto = self.accent(index);
        let auto_rgb = Self::solid(&auto).unwrap_or([0, 0, 0]);
        let lines = match plot.kind {
            PlotKind::Line { .. } | PlotKind::Scatter => true,
            PlotKind::Radar { filled, .. } => !filled,
            _ => false,
        };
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
            PlotKind::Radar { markers, .. } => markers,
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
        let name = self.series_name(s);
        SeriesLook {
            fill,
            stroke,
            marker,
            points,
            labels: self.point_labels(plot, s),
            trends: s
                .trendlines
                .iter()
                .map(|line| Trend {
                    line,
                    stroke: self.look_stroke(&line.look).unwrap_or_else(|| {
                        Some(Stroke {
                            rgb: auto_rgb,
                            alpha: 1.0,
                            width: 1.5,
                            dash: Vec::new(),
                            cap: LineCap::Round,
                            join: LineJoin::Round,
                            head: None,
                            tail: None,
                        })
                    }),
                    name: line.name.clone().unwrap_or_else(|| {
                        let kind = match line.kind.as_str() {
                            "exp" => "Exponencial",
                            "log" => "Logarítmica",
                            "power" => "Potência",
                            "poly" => "Polinômio",
                            "movingAvg" => {
                                return format!("{} por Média Móvel ({name})", line.period);
                            }
                            _ => "Linear",
                        };
                        format!("{kind} ({name})")
                    }),
                })
                .collect(),
            errors: s
                .error_bars
                .iter()
                .map(|e| {
                    let line = self.look_stroke(&e.look);
                    (e, line.unwrap_or_else(|| default_line(self)))
                })
                .collect(),
        }
    }
}

/// The automatic scale of values from `lo` to `hi`, under the axis' own
/// minimum, maximum and step: the first step whose size and number of
/// intervals `fits` takes. `pad` is what stays free past the values, of
/// the range.
fn auto_scale(
    lo: f64,
    hi: f64,
    axis: Option<&Axis>,
    (percent, pad): (bool, f64),
    fits: &dyn Fn(f64, f64) -> bool,
) -> (f64, f64, f64) {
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
    let pad = if percent || empty { 0.0 } else { pad * range };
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
        for _ in 0..6 {
            for m in [1.0, 2.0, 5.0] {
                let s = m * e;
                let n = (hi_p / s).ceil() - (lo_p / s).floor();
                if n <= 1.0 || (n <= 10.0 && fits(s, n)) {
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

/// A value axis ready to choose its scale: `lo` to `hi`, with the labels
/// of every scale it may choose in `extra`.
fn value_axis<'c>(
    ctx: &Ctx<'_, 'c>,
    axis: Option<&'c Axis>,
    (lo, hi): (f64, f64),
    (percent, pad): (bool, f64),
    format: &str,
    extra: &mut Vec<Label>,
) -> AxisPrep<'c> {
    let (lo, hi) = if lo > hi { (0.0, 0.0) } else { (lo, hi) };
    let code = match axis.and_then(|a| a.format.as_ref()) {
        Some((code, false)) => code.clone(),
        _ if percent => "0%".to_string(),
        _ => format.to_string(),
    };
    let shown = axis.filter(|a| a.labels && !a.deleted);
    let spec = Spec {
        lo,
        hi,
        pad,
        percent,
        code,
        date1904: ctx.chart.date1904,
        text: shown.map(|a| text_props(&a.text, ctx.chart)),
    };
    let (scale, labels) = spec.scale(axis, &|_, _| true);
    for most in 1..10 {
        extra.extend(spec.scale(axis, &|_, n| n <= f64::from(most)).1);
    }
    AxisPrep {
        spec: Some(spec),
        ..axis_prep(ctx, axis, AxisScale::Value(scale), labels)
    }
}

fn axis_prep<'c>(
    ctx: &Ctx<'_, 'c>,
    axis: Option<&'c Axis>,
    scale: AxisScale,
    labels: Vec<Label>,
) -> AxisPrep<'c> {
    let shown = axis.filter(|a| !a.deleted);
    let grid = |look: Option<&Look>| {
        look.and_then(|g| ctx.look_stroke(g).unwrap_or_else(|| default_line(ctx)))
    };
    let title = shown.and_then(|a| a.title.as_ref()).map(|t| {
        let default = "Título do Eixo".to_string();
        let (text, own) = title_text(t).map_or((default, RunProps::default()), |mut l| {
            let own = std::mem::take(&mut l[0].1);
            let lines: Vec<String> = l.into_iter().map(|l| l.0).collect();
            (lines.join(" "), own)
        });
        AxisTitle {
            label: ctx.label(&text, &own.over(&t.text)),
            rotation: t.rotation,
            layout: t.layout,
            overlay: t.overlay,
        }
    });
    AxisPrep {
        axis,
        scale,
        spec: None,
        labels,
        size: axis.map_or(LABEL_SIZE, |a| text_size(ctx, &a.text)),
        gridlines: grid(shown.and_then(|a| a.gridlines.as_ref())),
        minor_gridlines: grid(shown.and_then(|a| a.minor_gridlines.as_ref())),
        line: shown.and_then(|a| ctx.look_stroke(&a.look).flatten()),
        title,
        lines: Vec::new(),
        angle: 0.0,
        skip: 1,
        band: 0.0,
    }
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

fn prepare_axes<'c>(
    ctx: &Ctx<'_, 'c>,
    plots: Vec<&'c Plot>,
    extra: &mut Vec<Label>,
) -> Option<Axes<'c>> {
    let first = *plots.first()?;
    let (primary, others): (Vec<_>, Vec<_>) = plots
        .into_iter()
        .partition(|p| p.axes == first.axes || p.axes.is_empty());
    let mut groups = vec![prepare_group(ctx, primary, extra)?];
    groups.extend(prepare_group(ctx, others, extra));
    let table = ctx.chart.data_table.as_ref().map(|table| {
        let label = |text: &str| ctx.label(text, &table.text);
        let shown: Vec<&Plot> = groups
            .iter()
            .flat_map(|g| g.plots.iter().map(|p| p.plot))
            .collect();
        let count = shown.iter().map(|p| category_count(p)).max().unwrap_or(0);
        let count = count.min(MAX_TICKS);
        let axis = groups[0].x.axis;
        let mut rows = Vec::new();
        for p in groups.iter().flat_map(|g| &g.plots) {
            for (s, look) in p.plot.series.iter().zip(&p.looks) {
                let code = s.values.format.as_deref().unwrap_or("General");
                let value = |i: usize| {
                    let v = s.values.numbers.get(i).copied().flatten();
                    label(&v.map_or(String::new(), |v| {
                        format_number(v, code, ctx.chart.date1904)
                    }))
                };
                rows.push((
                    legend_key(p.plot, look),
                    label(&ctx.series_name(s)),
                    (0..count).map(value).collect(),
                ));
            }
        }
        Table {
            table,
            stroke: ctx
                .look_stroke(&table.look)
                .unwrap_or_else(|| default_line(ctx)),
            size: text_size(ctx, &table.text),
            header: (0..count)
                .map(|i| label(&category_text(&shown, i, axis, ctx.chart.date1904)))
                .collect(),
            rows,
        }
    });
    Some(Axes {
        groups,
        table,
        blanks: ctx.chart.blanks.as_deref(),
    })
}

fn prepare_group<'c>(
    ctx: &Ctx<'_, 'c>,
    plots: Vec<&'c Plot>,
    extra: &mut Vec<Label>,
) -> Option<Group<'c>> {
    let chart = ctx.chart;
    let first = *plots.first()?;
    // Plots on a third pair of axes: no chart has them.
    let plots: Vec<&Plot> = plots
        .into_iter()
        .filter(|p| p.axes == first.axes || p.axes.is_empty())
        .collect();
    let axes: Vec<&Axis> = first.axes.iter().filter_map(|id| chart.axis(*id)).collect();
    let scatter = matches!(first.kind, PlotKind::Scatter | PlotKind::Bubble { .. });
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
    // Bubbles take more room past the values.
    let pad = match first.kind {
        PlotKind::Bubble { .. } => 0.25,
        _ => 0.05,
    };

    // The value axis.
    let (mut lo, mut hi) = (f64::INFINITY, f64::NEG_INFINITY);
    for p in &plots {
        let (l, h) = value_range(p);
        lo = lo.min(l);
        hi = hi.max(h);
    }
    let first_series = first.series.first();
    let format = first_series.and_then(|s| s.values.format.as_deref());
    let format = format.unwrap_or("General");
    let value_prep = value_axis(ctx, val_axis, (lo, hi), (percent, pad), format, extra);

    // The other axis: categories, or a scatter chart's x values.
    let cat_prep = if scatter {
        let (mut lo, mut hi) = (f64::INFINITY, f64::NEG_INFINITY);
        for s in plots.iter().flat_map(|p| &p.series) {
            for i in 0..s.values.numbers.len() {
                let x = scatter_x(s, i);
                lo = lo.min(x);
                hi = hi.max(x);
            }
        }
        let format = first_series.and_then(|s| s.categories.format.as_deref());
        let format = format.unwrap_or("General");
        value_axis(ctx, cat_axis, (lo, hi), (false, pad), format, extra)
    } else {
        let count = plots.iter().map(|p| category_count(p)).max().unwrap_or(0);
        let count = count.min(MAX_TICKS);
        let mid = val_axis.is_some_and(|a| a.mid_category);
        let labels = match cat_axis.filter(|a| a.labels && !a.deleted) {
            Some(a) => (0..count)
                .map(|i| ctx.label(&category_text(&plots, i, cat_axis, chart.date1904), &a.text))
                .collect(),
            None => Vec::new(),
        };
        // A label cut short ends in an ellipsis.
        extra.extend(labels.first().map(|l| Label::new("...", l.props.clone())));
        axis_prep(ctx, cat_axis, AxisScale::Category { count, mid }, labels)
    };

    let plots = plots
        .into_iter()
        .map(|p| PlotPrep {
            plot: p,
            looks: p
                .series
                .iter()
                .map(|s| ctx.series_look(p, s, s.index as usize))
                .collect(),
            high_low: p
                .high_low
                .as_ref()
                .and_then(|l| ctx.look_stroke(l).unwrap_or_else(|| default_line(ctx))),
            drop: p
                .drop
                .as_ref()
                .and_then(|l| ctx.look_stroke(l).unwrap_or_else(|| default_line(ctx))),
        })
        .collect();
    // A scatter chart's "categories" are its horizontal values.
    let (x, y) = if bars_horizontal {
        (value_prep, cat_prep)
    } else {
        (cat_prep, value_prep)
    };
    Some(Group {
        plots,
        x,
        y,
        categories_vertical: bars_horizontal,
    })
}

/// A title's paragraphs, each with its first run's properties over the
/// paragraph's; None when it has no text of its own.
fn title_text(t: &Title) -> Option<Vec<(String, RunProps)>> {
    let r = t.rich.as_ref()?;
    let lines: Vec<(String, RunProps)> = r
        .paragraphs
        .iter()
        .map(|p| {
            let mut text = String::new();
            let mut props = None;
            for run in &p.runs {
                match &run.kind {
                    RunKind::Text(s) | RunKind::Field { text: s, .. } => text.push_str(s),
                    RunKind::Break => text.push(' '),
                }
                props.get_or_insert_with(|| run.props.clone());
            }
            let props = props.unwrap_or_default().over(&r.list.level(0).run);
            (text, props.over(&p.props.run))
        })
        .filter(|(text, _)| !text.trim().is_empty())
        .collect();
    (!lines.is_empty()).then_some(lines)
}

fn legend_key(plot: &Plot, look: &SeriesLook) -> Key {
    match plot.kind {
        PlotKind::Line { .. } => Key::Line(look.stroke.clone(), look.marker.clone()),
        PlotKind::Scatter | PlotKind::Radar { filled: false, .. } if look.stroke.is_some() => {
            Key::Line(look.stroke.clone(), look.marker.clone())
        }
        PlotKind::Scatter => Key::Marker(look.marker.clone()),
        PlotKind::Bubble { .. } => Key::Circle(look.fill.clone(), look.stroke.clone()),
        _ => Key::Square(look.fill.clone(), look.stroke.clone()),
    }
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
    let mut extra = Vec::new();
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
            let labels = plot.series.iter().take(shown);
            Body::Pie(Pie {
                plot,
                rings,
                labels: labels.map(|s| ctx.point_labels(plot, s)).collect(),
            })
        }
        None if matches!(plots.first().map(|p| &p.kind), Some(PlotKind::Radar { .. })) => {
            prepare_group(&ctx, plots, &mut extra)
                .map(|g| Body::Radar(Box::new(g)))
                .unwrap_or(Body::Empty)
        }
        None if !plots.is_empty() => prepare_axes(&ctx, plots, &mut extra)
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
            let lines = title_text(t).unwrap_or_else(|| {
                let auto = (series_count == 1).then(first_series).flatten();
                let text = auto.unwrap_or_else(|| DEFAULT_TITLE.into());
                vec![(text, RunProps::default())]
            });
            Some(TitlePrep {
                lines: lines
                    .iter()
                    .map(|(text, own)| title_label(&ctx, text, &own.over(&t.text)))
                    .collect(),
                overlay: t.overlay,
                layout: t.layout,
            })
        }
        None if !chart.auto_title_deleted && series_count == 1 => {
            first_series().map(|name| TitlePrep {
                lines: vec![title_label(&ctx, &name, &RunProps::default())],
                overlay: false,
                layout: None,
            })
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
                hide(&mut entries, &l.hidden);
            }
            Body::Axes(_) | Body::Radar(_) => {
                let groups: &[Group] = match &body {
                    Body::Axes(a) => &a.groups,
                    Body::Radar(g) => std::slice::from_ref(g),
                    _ => &[],
                };
                let plots = || groups.iter().flat_map(|g| &g.plots);
                for p in plots() {
                    for (s, look) in p.plot.series.iter().zip(&p.looks) {
                        entries.push(Entry {
                            label: ctx.label(&ctx.series_name(s), &l.text),
                            key: legend_key(p.plot, look),
                        });
                    }
                }
                for t in plots().flat_map(|p| &p.looks).flat_map(|l| &l.trends) {
                    entries.push(Entry {
                        label: ctx.label(&t.name, &l.text),
                        key: Key::Trend(t.stroke.clone()),
                    });
                }
                hide(&mut entries, &l.hidden);
                let vertical = matches!(
                    l.position,
                    LegendPos::Left | LegendPos::Right | LegendPos::TopRight
                );
                let stacked = plots().any(|p| {
                    matches!(
                        p.plot.grouping,
                        Grouping::Stacked | Grouping::PercentStacked
                    )
                });
                if groups.iter().any(|g| g.categories_vertical) || (vertical && stacked) {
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
            layout: l.layout,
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
        plot_layout: chart.plot_layout,
        extra,
    }
}

/// Take out the legend entries `c:legendEntry` deletes.
fn hide(entries: &mut Vec<Entry>, hidden: &[usize]) {
    let mut i = 0;
    entries.retain(|_| {
        i += 1;
        !hidden.contains(&(i - 1))
    });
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

#[cfg(test)]
mod tests {
    use super::*;

    fn scale(lo: f64, hi: f64) -> (f64, f64, f64) {
        auto_scale(lo, hi, None, (false, 0.05), &|_, _| true)
    }

    #[test]
    fn automatic_scales_as_powerpoint() {
        // probe-charts: maxima 5, 12.3 (stacked), 32, 3.2 and 2.6.
        assert_eq!(scale(2.0, 5.0), (0.0, 6.0, 1.0));
        assert_eq!(scale(0.0, 12.3), (0.0, 14.0, 2.0));
        assert_eq!(scale(12.0, 32.0), (0.0, 35.0, 5.0));
        assert_eq!(scale(0.8, 3.2), (0.0, 3.5, 0.5));
        assert_eq!(scale(0.7, 2.6), (0.0, 3.0, 0.5));
        assert_eq!(scale(0.0, 0.0).1, 1.0);
        let (min, max, step) = scale(-4.0, 2.0);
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
            let (min, max, step) = scale(lo, hi);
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

    #[test]
    fn steps_leave_a_line_between_labels() {
        // probe-chart-details' data in charts 110 to 200 pt high.
        for (height, step) in [(42.5, 5.0), (62.5, 2.0), (82.5, 2.0), (102.5, 1.0)] {
            let fits = |_: f64, n: f64| height / n >= 14.61;
            assert_eq!(auto_scale(0.0, 5.0, None, (false, 0.05), &fits).2, step);
        }
    }

    #[test]
    fn logarithmic_scales_take_whole_powers() {
        let s = log_scale(1.8, 430.0, None, 10.0);
        assert_eq!((s.min, s.max), (1.0, 1000.0));
        assert_eq!(s.ticks.len(), 4);
        assert!((value_fraction(&s, 10.0) - 1.0 / 3.0).abs() < 1e-9);
        for (lo, hi) in [(-1.0, -5.0), (0.0, 0.0), (1e-300, 1e100)] {
            let s = log_scale(lo, hi, None, 10.0);
            assert!(s.max > s.min && s.min > 0.0 && s.ticks.len() > 1);
        }
    }

    #[test]
    fn percentages_make_a_hundred() {
        let shares = |v: &[f64]| -> Vec<i32> {
            let v: Vec<_> = v.iter().map(|v| Some(*v)).collect();
            let shares = super::shares(&v, 0);
            shares.iter().map(|v| (v * 100.0).round() as i32).collect()
        };
        assert_eq!(shares(&[8.2, 3.2, 1.4, 1.2]), [58, 23, 10, 9]);
        assert_eq!(shares(&[1.0, 1.0, 1.0]), [34, 33, 33]);
        assert_eq!(shares(&[0.0, 0.0]), [0, 0]);
    }
}
