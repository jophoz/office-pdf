//! DrawingML charts as written (`c:chartSpace`, a chart part): the plots of
//! the plot area with their series and cached values, the axes, the title
//! and the legend, each with its shape properties (`c:spPr`) and text
//! properties (`c:txPr`). Colours stay unresolved, as in [`crate::props`];
//! the layout is the converter's. Written here.
//!
//! Only the cached values are read (`c:strCache`, `c:numCache`): the
//! workbook a chart embeds is never opened. Series and points are capped,
//! so a hostile part cannot make the reader allocate without bound.

use crate::props::{Fill, Line};
use crate::text::{RunProps, TextBody};

/// The most series one plot keeps.
const MAX_SERIES: usize = 256;
/// The most points one series keeps.
const MAX_POINTS: usize = 10_000;
/// The largest value kept, so that sums and scales stay finite.
const MAX_VALUE: f64 = 1e100;

type Node<'a, 'i> = roxmltree::Node<'a, 'i>;

fn kids<'a, 'i: 'a>(node: Node<'a, 'i>, name: &'static str) -> impl Iterator<Item = Node<'a, 'i>> {
    node.children()
        .filter(move |n| n.is_element() && n.tag_name().name() == name)
}

fn kid<'a, 'i: 'a>(node: Node<'a, 'i>, name: &'static str) -> Option<Node<'a, 'i>> {
    kids(node, name).next()
}

/// `<c:name val="…"/>` under `node`.
fn val<'a>(node: Node<'a, '_>, name: &'static str) -> Option<&'a str> {
    kid(node, name)
        .and_then(|n| n.attribute("val"))
        .map(str::trim)
}

fn val_f64(node: Node, name: &'static str) -> Option<f64> {
    val(node, name)?
        .parse::<f64>()
        .ok()
        .filter(|v| v.is_finite())
}

/// A `CT_Boolean`: the attribute defaults to true.
fn val_bool(node: Node, name: &'static str) -> Option<bool> {
    let n = kid(node, name)?;
    Some(!matches!(
        n.attribute("val").map(str::trim),
        Some("0" | "false")
    ))
}

/// `c:spPr`: what a chart element fills and outlines with.
#[derive(Clone, Debug, Default)]
pub struct Look {
    pub fill: Option<Fill>,
    pub line: Option<Line>,
}

impl Look {
    fn parse_in(parent: Node) -> Self {
        let Some(sp) = kid(parent, "spPr") else {
            return Self::default();
        };
        Self {
            fill: Fill::parse_in(sp, &mut |_| None),
            line: sp
                .children()
                .find(|n| n.is_element() && n.tag_name().name() == "ln")
                .map(|ln| Line::parse(ln, &mut |_| None)),
        }
    }
}

/// `c:layout/c:manualLayout`: a place in fractions of the chart.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct Layout {
    /// `layoutTarget val="inner"`: the plot without its tick labels.
    pub inner: bool,
    /// Whether `x` and `y` count from the chart's corner (`edge`), else
    /// from the automatic place (`factor`).
    pub x_edge: bool,
    pub y_edge: bool,
    pub x: Option<f64>,
    pub y: Option<f64>,
    /// The size, or with `wMode`/`hMode` `edge` the far side (already
    /// taken off here).
    pub w: Option<f64>,
    pub h: Option<f64>,
}

impl Layout {
    fn parse_in(parent: Node) -> Option<Self> {
        let m = kid(kid(parent, "layout")?, "manualLayout")?;
        let edge = |name| val(m, name) == Some("edge");
        let num = |name| val_f64(m, name).map(|v| v.clamp(-10.0, 10.0));
        let (x, y) = (num("x"), num("y"));
        let size = |name, mode, from: Option<f64>| {
            let v = num(name)?;
            Some(if edge(mode) {
                v - from.unwrap_or(0.0)
            } else {
                v
            })
            .filter(|v| *v > 0.0)
        };
        Some(Self {
            inner: val(m, "layoutTarget") == Some("inner"),
            x_edge: edge("xMode"),
            y_edge: edge("yMode"),
            x,
            y,
            w: size("w", "wMode", x),
            h: size("h", "hMode", y),
        })
    }
}

/// The rotation a text body gives in degrees clockwise (`rot`, or `vert`);
/// None where it leaves it to the chart (`rot="-60000000"`).
fn rotation(text: Node) -> Option<f64> {
    let body = kid(text, "bodyPr")?;
    match body.attribute("vert") {
        Some("vert270") => return Some(-90.0),
        Some("vert" | "eaVert") => return Some(90.0),
        _ => {}
    }
    let deg = body.attribute("rot")?.trim().parse::<f64>().ok()? / 60_000.0;
    (deg.abs() <= 90.0).then_some(deg)
}

/// The rotation of a `c:txPr`.
fn text_rotation(parent: Node) -> Option<f64> {
    rotation(kid(parent, "txPr")?)
}

/// `c:dLbl`, or what `c:dLbls` says for every point.
#[derive(Clone, Debug, Default)]
pub struct DataLabel {
    pub deleted: bool,
    /// `c:dLblPos` (`outEnd`, `ctr`, `bestFit` …).
    pub position: Option<String>,
    pub value: Option<bool>,
    pub category: Option<bool>,
    pub series: Option<bool>,
    pub percent: Option<bool>,
    pub bubble_size: Option<bool>,
    pub separator: Option<String>,
    /// `c:numFmt`: the code and whether it follows the data's.
    pub format: Option<(String, bool)>,
    /// `c:tx/c:rich`: a text of its own.
    pub rich: Option<TextBody>,
    pub text: RunProps,
    pub rotation: Option<f64>,
    pub look: Look,
    pub layout: Option<Layout>,
}

impl DataLabel {
    fn parse(node: Node) -> Self {
        Self {
            deleted: val_bool(node, "delete").unwrap_or(false),
            position: val(node, "dLblPos").map(String::from),
            value: val_bool(node, "showVal"),
            category: val_bool(node, "showCatName"),
            series: val_bool(node, "showSerName"),
            percent: val_bool(node, "showPercent"),
            bubble_size: val_bool(node, "showBubbleSize"),
            separator: kid(node, "separator").map(|s| s.text().unwrap_or("").to_string()),
            format: number_format(node),
            rich: kid(node, "tx")
                .and_then(|t| kid(t, "rich"))
                .map(TextBody::parse),
            text: text_props(node),
            rotation: text_rotation(node),
            look: Look::parse_in(node),
            layout: Layout::parse_in(node),
        }
    }
}

/// `c:dLbls`.
#[derive(Clone, Debug, Default)]
pub struct DataLabels {
    pub all: DataLabel,
    /// By point index.
    pub points: Vec<(usize, DataLabel)>,
}

impl DataLabels {
    fn parse(node: Node) -> Self {
        Self {
            all: DataLabel::parse(node),
            points: kids(node, "dLbl")
                .filter_map(|l| {
                    let idx = val_f64(l, "idx").filter(|i| (0.0..MAX_POINTS as f64).contains(i))?;
                    Some((idx as usize, DataLabel::parse(l)))
                })
                .collect(),
        }
    }
}

/// `c:numFmt`: the code and whether it follows the data's.
fn number_format(node: Node) -> Option<(String, bool)> {
    let f = kid(node, "numFmt")?;
    let linked = !matches!(f.attribute("sourceLinked"), Some("0" | "false"));
    Some((f.attribute("formatCode")?.to_string(), linked))
}

/// `c:trendline`.
#[derive(Clone, Debug, Default)]
pub struct Trendline {
    /// `c:trendlineType` (`linear`, `exp`, `log`, `power`, `poly`,
    /// `movingAvg`).
    pub kind: String,
    pub name: Option<String>,
    pub order: usize,
    pub period: usize,
    /// How far it runs past the data, in categories (or x values).
    pub forward: f64,
    pub backward: f64,
    pub intercept: Option<f64>,
    pub look: Look,
}

impl Trendline {
    fn parse(node: Node) -> Self {
        let count = |name| val_f64(node, name).map_or(2, |v| v.clamp(2.0, 255.0) as usize);
        let reach = |name| val_f64(node, name).unwrap_or(0.0).clamp(0.0, 1e6);
        Self {
            kind: val(node, "trendlineType").unwrap_or("linear").into(),
            name: kid(node, "name").and_then(|n| n.text()).map(String::from),
            order: count("order").min(6),
            period: count("period"),
            forward: reach("forward"),
            backward: reach("backward"),
            intercept: val_f64(node, "intercept"),
            look: Look::parse_in(node),
        }
    }
}

/// `c:errBars`.
#[derive(Clone, Debug, Default)]
pub struct ErrorBars {
    /// `errDir val="x"`: along x (scatter charts).
    pub along_x: bool,
    pub plus: bool,
    pub minus: bool,
    /// `c:errValType` (`fixedVal`, `percentage`, `stdDev`, `stdErr`,
    /// `cust`).
    pub kind: String,
    pub no_cap: bool,
    pub value: f64,
    /// Of `cust`: each point's own.
    pub plus_values: Values,
    pub minus_values: Values,
    pub look: Look,
}

impl ErrorBars {
    fn parse(node: Node) -> Self {
        let kind = val(node, "errBarType").unwrap_or("both");
        let values = |name| kid(node, name).map(Values::parse).unwrap_or_default();
        Self {
            along_x: val(node, "errDir") == Some("x"),
            plus: kind != "minus",
            minus: kind != "plus",
            kind: val(node, "errValType").unwrap_or("fixedVal").into(),
            no_cap: val_bool(node, "noEndCap").unwrap_or(false),
            value: val_f64(node, "val").unwrap_or(0.0),
            plus_values: values("plus"),
            minus_values: values("minus"),
            look: Look::parse_in(node),
        }
    }
}

/// The run properties a `c:txPr` gives (its first paragraph's `a:defRPr`).
fn text_props(parent: Node) -> RunProps {
    kid(parent, "txPr")
        .and_then(|t| {
            t.descendants()
                .find(|n| n.is_element() && n.tag_name().name() == "defRPr")
        })
        .map(RunProps::parse)
        .unwrap_or_default()
}

/// `c:title`.
#[derive(Clone, Debug, Default)]
pub struct Title {
    /// `c:tx/c:rich`; None for a title that shows its default text.
    pub rich: Option<TextBody>,
    /// `c:txPr`, the defaults of the text.
    pub text: RunProps,
    pub overlay: bool,
    pub look: Look,
    /// Its own rotation, in degrees clockwise.
    pub rotation: Option<f64>,
    pub layout: Option<Layout>,
}

impl Title {
    fn parse(node: Node) -> Self {
        Self {
            rich: kid(node, "tx")
                .and_then(|t| kid(t, "rich"))
                .map(TextBody::parse),
            text: text_props(node),
            overlay: val_bool(node, "overlay").unwrap_or(false),
            look: Look::parse_in(node),
            rotation: match kid(node, "tx").and_then(|t| kid(t, "rich")) {
                Some(rich) => rotation(rich),
                None => text_rotation(node),
            },
            layout: Layout::parse_in(node),
        }
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Grouping {
    Standard,
    Clustered,
    Stacked,
    PercentStacked,
}

#[derive(Clone, Debug, PartialEq)]
pub enum PlotKind {
    /// `c:barChart` (`c:bar3DChart` drawn flat): `horizontal` for
    /// `barDir="bar"`; gap and overlap in percent of a bar.
    Bar {
        horizontal: bool,
        gap_width: f64,
        overlap: f64,
    },
    /// `c:lineChart`: `markers` is the chart's `c:marker` flag.
    Line {
        markers: bool,
    },
    Area,
    /// `c:pieChart`: the first slice's angle, clockwise from 12 o'clock.
    Pie {
        first_slice: f64,
    },
    /// `c:doughnutChart`: the hole in percent of the diameter.
    Doughnut {
        first_slice: f64,
        hole: f64,
    },
    /// `c:scatterChart`.
    Scatter,
    /// `c:bubbleChart`: `scale` in percent; `by_width` sizes the diameter,
    /// not the area.
    Bubble {
        scale: f64,
        by_width: bool,
    },
    /// `c:radarChart`: `filled` for `radarStyle="filled"`.
    Radar {
        filled: bool,
        markers: bool,
    },
}

/// `c:marker` of a series.
#[derive(Clone, Debug, Default)]
pub struct Marker {
    /// `c:symbol` (`circle`, `square`, `diamond`, `triangle`, `none` …).
    pub symbol: Option<String>,
    /// In points.
    pub size: Option<f64>,
    pub look: Look,
}

impl Marker {
    fn parse(node: Node) -> Self {
        Self {
            symbol: val(node, "symbol").map(String::from),
            size: val_f64(node, "size").map(|v| v.clamp(2.0, 72.0)),
            look: Look::parse_in(node),
        }
    }
}

/// Cached values of a `c:cat`, `c:val`, `c:xVal` or `c:yVal`.
#[derive(Clone, Debug, Default)]
pub struct Values {
    /// By point index; None where the cache has no point.
    pub text: Vec<Option<String>>,
    pub numbers: Vec<Option<f64>>,
    /// `c:numCache/c:formatCode`.
    pub format: Option<String>,
}

impl Values {
    fn parse(node: Node) -> Self {
        let mut out = Self::default();
        let Some(cache) = node.descendants().find(|n| {
            n.is_element()
                && matches!(
                    n.tag_name().name(),
                    "strCache" | "numCache" | "strLit" | "numLit"
                )
        }) else {
            return out;
        };
        let numeric = matches!(cache.tag_name().name(), "numCache" | "numLit");
        let count = val_f64(cache, "ptCount")
            .map_or(0, |c| c.max(0.0) as usize)
            .min(MAX_POINTS);
        out.format = kid(cache, "formatCode")
            .and_then(|f| f.text())
            .map(|t| t.trim().to_string());
        let mut text = vec![None; count];
        let mut numbers = vec![None; count];
        for pt in kids(cache, "pt") {
            let Some(idx) = pt
                .attribute("idx")
                .and_then(|i| i.trim().parse::<usize>().ok())
                .filter(|&i| i < MAX_POINTS)
            else {
                continue;
            };
            let v = kid(pt, "v").and_then(|v| v.text()).unwrap_or("");
            if idx >= text.len() {
                text.resize(idx + 1, None);
                numbers.resize(idx + 1, None);
            }
            text[idx] = Some(v.to_string());
            let number = v.trim().parse::<f64>().ok().filter(|n| n.is_finite());
            numbers[idx] = number.map(|n| n.clamp(-MAX_VALUE, MAX_VALUE));
        }
        if !numeric {
            numbers.iter_mut().for_each(|n| *n = None);
        }
        out.text = text;
        out.numbers = numbers;
        out
    }

    pub fn len(&self) -> usize {
        self.text.len()
    }

    pub fn is_empty(&self) -> bool {
        self.text.is_empty()
    }
}

/// `c:ser`.
#[derive(Clone, Debug, Default)]
pub struct Series {
    pub index: u32,
    pub order: u32,
    /// `c:tx`: the cached name or literal text.
    pub name: Option<String>,
    pub look: Look,
    pub marker: Option<Marker>,
    /// `c:dPt`: one point's own look, by point index.
    pub points: Vec<(usize, Look)>,
    /// `c:cat`, or `c:xVal` for a scatter chart.
    pub categories: Values,
    /// `c:val`, or `c:yVal` for a scatter chart.
    pub values: Values,
    /// `c:bubbleSize`.
    pub sizes: Values,
    pub smooth: bool,
    pub labels: Option<DataLabels>,
    pub trendlines: Vec<Trendline>,
    pub error_bars: Vec<ErrorBars>,
}

impl Series {
    fn parse(node: Node) -> Self {
        let name = kid(node, "tx").and_then(|tx| {
            kid(tx, "v")
                .and_then(|v| v.text())
                .map(String::from)
                .or_else(|| Values::parse(tx).text.into_iter().flatten().next())
        });
        let values = |names: [&'static str; 2]| {
            names
                .iter()
                .find_map(|&n| kid(node, n))
                .map(Values::parse)
                .unwrap_or_default()
        };
        Self {
            index: val_f64(node, "idx").map_or(0, |v| v.clamp(0.0, 1e6) as u32),
            order: val_f64(node, "order").map_or(0, |v| v.clamp(0.0, 1e6) as u32),
            name,
            look: Look::parse_in(node),
            marker: kid(node, "marker").map(Marker::parse),
            points: kids(node, "dPt")
                .filter_map(|p| {
                    let idx = val_f64(p, "idx")?;
                    (0.0..MAX_POINTS as f64)
                        .contains(&idx)
                        .then(|| (idx as usize, Look::parse_in(p)))
                })
                .collect(),
            categories: values(["cat", "xVal"]),
            values: values(["val", "yVal"]),
            sizes: kid(node, "bubbleSize")
                .map(Values::parse)
                .unwrap_or_default(),
            smooth: val_bool(node, "smooth").unwrap_or(false),
            labels: kid(node, "dLbls").map(DataLabels::parse),
            trendlines: kids(node, "trendline")
                .take(MAX_SERIES)
                .map(Trendline::parse)
                .collect(),
            error_bars: kids(node, "errBars")
                .take(2)
                .map(ErrorBars::parse)
                .collect(),
        }
    }

    /// The look of point `i`: its `c:dPt`, else the series'.
    pub fn point_look(&self, i: usize) -> Option<&Look> {
        self.points.iter().find(|(p, _)| *p == i).map(|(_, l)| l)
    }
}

/// One chart of the plot area (`c:barChart`, `c:lineChart` …).
#[derive(Clone, Debug)]
pub struct Plot {
    pub kind: PlotKind,
    pub grouping: Grouping,
    pub vary_colors: bool,
    pub series: Vec<Series>,
    /// `c:axId`: the axes it is drawn against.
    pub axes: Vec<u32>,
    /// `c:dLbls`: of the series that have none of their own.
    pub labels: Option<DataLabels>,
    pub high_low: Option<Look>,
    pub drop: Option<Look>,
}

impl Plot {
    fn parse(node: Node) -> Option<Self> {
        let first_slice = || {
            val_f64(node, "firstSliceAng")
                .unwrap_or(0.0)
                .rem_euclid(360.0)
        };
        let kind = match node.tag_name().name() {
            "barChart" | "bar3DChart" => PlotKind::Bar {
                horizontal: val(node, "barDir") == Some("bar"),
                gap_width: val_f64(node, "gapWidth").unwrap_or(150.0).clamp(0.0, 500.0),
                overlap: val_f64(node, "overlap").unwrap_or(0.0).clamp(-100.0, 100.0),
            },
            "lineChart" | "line3DChart" => PlotKind::Line {
                markers: val_bool(node, "marker").unwrap_or(true),
            },
            "areaChart" | "area3DChart" => PlotKind::Area,
            "pieChart" | "pie3DChart" => PlotKind::Pie {
                first_slice: first_slice(),
            },
            "doughnutChart" => PlotKind::Doughnut {
                first_slice: first_slice(),
                hole: val_f64(node, "holeSize").unwrap_or(50.0).clamp(10.0, 90.0),
            },
            "scatterChart" => PlotKind::Scatter,
            "bubbleChart" => PlotKind::Bubble {
                scale: val_f64(node, "bubbleScale")
                    .unwrap_or(100.0)
                    .clamp(0.0, 300.0),
                by_width: val(node, "sizeRepresents") == Some("w"),
            },
            "radarChart" => PlotKind::Radar {
                filled: val(node, "radarStyle") == Some("filled"),
                markers: val(node, "radarStyle") == Some("marker"),
            },
            _ => return None,
        };
        let grouping = match val(node, "grouping") {
            Some("stacked") => Grouping::Stacked,
            Some("percentStacked") => Grouping::PercentStacked,
            Some("clustered") => Grouping::Clustered,
            Some("standard") => Grouping::Standard,
            _ if matches!(kind, PlotKind::Bar { .. }) => Grouping::Clustered,
            _ => Grouping::Standard,
        };
        let mut series: Vec<Series> = kids(node, "ser")
            .take(MAX_SERIES)
            .map(Series::parse)
            .collect();
        series.sort_by_key(|s| s.order);
        Some(Self {
            kind,
            grouping,
            vary_colors: val_bool(node, "varyColors").unwrap_or(false),
            series,
            axes: kids(node, "axId")
                .filter_map(|a| a.attribute("val")?.trim().parse().ok())
                .collect(),
            labels: kid(node, "dLbls").map(DataLabels::parse),
            high_low: kid(node, "hiLowLines").map(Look::parse_in),
            drop: kid(node, "dropLines").map(Look::parse_in),
        })
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum AxisKind {
    Category,
    Date,
    Value,
    Series,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Side {
    Bottom,
    Left,
    Right,
    Top,
}

impl Side {
    fn parse(v: Option<&str>) -> Option<Self> {
        Some(match v? {
            "b" => Side::Bottom,
            "l" => Side::Left,
            "r" => Side::Right,
            "t" => Side::Top,
            _ => return None,
        })
    }
}

/// `c:majorTickMark`, `c:minorTickMark`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TickMark {
    None,
    Inside,
    Outside,
    Cross,
}

/// Where an axis crosses the other one (`c:crosses`, `c:crossesAt`).
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub enum Crossing {
    #[default]
    AutoZero,
    Min,
    Max,
    At(f64),
}

/// `c:tickLblPos`.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum LabelPlace {
    #[default]
    NextTo,
    Low,
    High,
}

/// `c:dTable`.
#[derive(Clone, Debug, Default)]
pub struct DataTable {
    pub horizontal: bool,
    pub vertical: bool,
    pub outline: bool,
    pub keys: bool,
    pub look: Look,
    pub text: RunProps,
}

/// What `c:dispUnits` divides the labels by.
fn display_unit(node: Node) -> Option<f64> {
    let units = kid(node, "dispUnits")?;
    let named = match val(units, "builtInUnit") {
        Some("hundreds") => 1e2,
        Some("thousands") => 1e3,
        Some("tenThousands") => 1e4,
        Some("hundredThousands") => 1e5,
        Some("millions") => 1e6,
        Some("tenMillions") => 1e7,
        Some("hundredMillions") => 1e8,
        Some("billions") => 1e9,
        Some("trillions") => 1e12,
        _ => val_f64(units, "custUnit")?,
    };
    (named > 0.0).then_some(named)
}

/// `c:catAx`, `c:dateAx`, `c:valAx` or `c:serAx`.
#[derive(Clone, Debug)]
pub struct Axis {
    pub id: u32,
    pub kind: AxisKind,
    pub side: Side,
    pub deleted: bool,
    /// `c:scaling/c:orientation val="maxMin"`.
    pub reversed: bool,
    pub min: Option<f64>,
    pub max: Option<f64>,
    pub major_unit: Option<f64>,
    /// `c:numFmt`: the code and whether it follows the data's.
    pub format: Option<(String, bool)>,
    pub gridlines: Option<Look>,
    pub major_tick: TickMark,
    /// `c:tickLblPos` is not `none`.
    pub labels: bool,
    pub look: Look,
    pub text: RunProps,
    pub crosses_axis: Option<u32>,
    pub crossing: Crossing,
    pub label_place: LabelPlace,
    /// The labels' own rotation, in degrees clockwise.
    pub rotation: Option<f64>,
    pub title: Option<Title>,
    /// `c:scaling/c:logBase`.
    pub log_base: Option<f64>,
    pub minor_unit: Option<f64>,
    pub minor_gridlines: Option<Look>,
    pub minor_tick: TickMark,
    /// `c:dispUnits`: what the labels are divided by.
    pub display_unit: Option<f64>,
    /// `c:tickLblSkip`.
    pub label_skip: Option<usize>,
    /// `c:crossBetween val="midCat"`: categories sit on the gridlines.
    pub mid_category: bool,
}

impl Axis {
    fn parse(node: Node) -> Option<Self> {
        let kind = match node.tag_name().name() {
            "catAx" => AxisKind::Category,
            "dateAx" => AxisKind::Date,
            "valAx" => AxisKind::Value,
            "serAx" => AxisKind::Series,
            _ => return None,
        };
        let scaling = kid(node, "scaling");
        let scale = |name| scaling.and_then(|s| val_f64(s, name));
        let tick = |name, default| match val(node, name) {
            Some("none") => TickMark::None,
            Some("in") => TickMark::Inside,
            Some("out") => TickMark::Outside,
            Some("cross") => TickMark::Cross,
            _ => default,
        };
        Some(Self {
            id: val(node, "axId")?.parse().ok()?,
            kind,
            side: Side::parse(val(node, "axPos")).unwrap_or(Side::Bottom),
            deleted: val_bool(node, "delete").unwrap_or(false),
            reversed: scaling.and_then(|s| val(s, "orientation")) == Some("maxMin"),
            min: scale("min"),
            max: scale("max"),
            major_unit: val_f64(node, "majorUnit").filter(|u| *u > 0.0),
            format: number_format(node),
            gridlines: kid(node, "majorGridlines").map(Look::parse_in),
            major_tick: tick("majorTickMark", TickMark::Outside),
            crossing: match (val(node, "crosses"), val_f64(node, "crossesAt")) {
                (_, Some(at)) => Crossing::At(at),
                (Some("min"), _) => Crossing::Min,
                (Some("max"), _) => Crossing::Max,
                _ => Crossing::AutoZero,
            },
            label_place: match val(node, "tickLblPos") {
                Some("low") => LabelPlace::Low,
                Some("high") => LabelPlace::High,
                _ => LabelPlace::NextTo,
            },
            rotation: text_rotation(node),
            title: kid(node, "title").map(Title::parse),
            log_base: scale("logBase").filter(|b| (2.0..=1000.0).contains(b)),
            minor_unit: val_f64(node, "minorUnit").filter(|u| *u > 0.0),
            minor_gridlines: kid(node, "minorGridlines").map(Look::parse_in),
            minor_tick: tick("minorTickMark", TickMark::None),
            display_unit: display_unit(node),
            label_skip: val_f64(node, "tickLblSkip")
                .filter(|s| *s >= 1.0)
                .map(|s| s.min(MAX_POINTS as f64) as usize),
            labels: val(node, "tickLblPos") != Some("none"),
            look: Look::parse_in(node),
            text: text_props(node),
            crosses_axis: val(node, "crossAx").and_then(|v| v.parse().ok()),
            mid_category: val(node, "crossBetween") == Some("midCat"),
        })
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum LegendPos {
    Bottom,
    Top,
    Left,
    Right,
    TopRight,
}

/// `c:legend`.
#[derive(Clone, Debug)]
pub struct Legend {
    pub position: LegendPos,
    pub overlay: bool,
    pub text: RunProps,
    pub look: Look,
    /// `c:legendEntry` with `c:delete`: the entries left out.
    pub hidden: Vec<usize>,
    pub layout: Option<Layout>,
}

impl Legend {
    fn parse(node: Node) -> Self {
        Self {
            position: match val(node, "legendPos") {
                Some("b") => LegendPos::Bottom,
                Some("t") => LegendPos::Top,
                Some("l") => LegendPos::Left,
                Some("tr") => LegendPos::TopRight,
                _ => LegendPos::Right,
            },
            overlay: val_bool(node, "overlay").unwrap_or(false),
            text: text_props(node),
            look: Look::parse_in(node),
            hidden: kids(node, "legendEntry")
                .filter(|e| val_bool(*e, "delete") == Some(true))
                .filter_map(|e| val(e, "idx")?.parse().ok())
                .collect(),
            layout: Layout::parse_in(node),
        }
    }
}

/// A chart part.
#[derive(Clone, Debug, Default)]
pub struct ChartSpace {
    pub date1904: bool,
    pub title: Option<Title>,
    /// `c:autoTitleDeleted`: no automatic title (a single series' name).
    pub auto_title_deleted: bool,
    pub plots: Vec<Plot>,
    pub axes: Vec<Axis>,
    pub legend: Option<Legend>,
    /// `c:plotArea/c:layout`.
    pub plot_layout: Option<Layout>,
    pub data_table: Option<DataTable>,
    /// `c:dispBlanksAs`: `gap`, `span` or `zero`.
    pub blanks: Option<String>,
    /// `c:plotArea/c:spPr`.
    pub plot_look: Look,
    /// `c:chartSpace/c:spPr`.
    pub look: Look,
    /// `c:chartSpace/c:txPr`: the defaults of every text.
    pub text: RunProps,
}

impl ChartSpace {
    /// Read a `c:chartSpace` element.
    pub fn parse(root: Node) -> Self {
        let chart = kid(root, "chart");
        let plot_area = chart.and_then(|c| kid(c, "plotArea"));
        Self {
            date1904: val_bool(root, "date1904").unwrap_or(false),
            title: chart.and_then(|c| kid(c, "title")).map(Title::parse),
            auto_title_deleted: chart
                .and_then(|c| val_bool(c, "autoTitleDeleted"))
                .unwrap_or(false),
            plots: plot_area
                .into_iter()
                .flat_map(|p| p.children())
                .filter(|n| n.is_element())
                .filter_map(Plot::parse)
                .collect(),
            axes: plot_area
                .into_iter()
                .flat_map(|p| p.children())
                .filter(|n| n.is_element())
                .filter_map(Axis::parse)
                .collect(),
            legend: chart.and_then(|c| kid(c, "legend")).map(Legend::parse),
            plot_layout: plot_area.and_then(Layout::parse_in),
            data_table: plot_area.and_then(|p| kid(p, "dTable")).map(|t| {
                let shows = |name| val_bool(t, name).unwrap_or(false);
                DataTable {
                    horizontal: shows("showHorzBorder"),
                    vertical: shows("showVertBorder"),
                    outline: shows("showOutline"),
                    keys: shows("showKeys"),
                    look: Look::parse_in(t),
                    text: text_props(t),
                }
            }),
            blanks: chart.and_then(|c| val(c, "dispBlanksAs")).map(String::from),
            plot_look: plot_area.map(Look::parse_in).unwrap_or_default(),
            look: Look::parse_in(root),
            text: text_props(root),
        }
    }

    pub fn axis(&self, id: u32) -> Option<&Axis> {
        self.axes.iter().find(|a| a.id == id)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const NS: &str = r#"xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    fn parse(inner: &str) -> ChartSpace {
        let xml = format!("<c:chartSpace {NS}>{inner}</c:chartSpace>");
        let doc = roxmltree::Document::parse(&xml).unwrap();
        ChartSpace::parse(doc.root_element())
    }

    #[test]
    fn bar_chart_with_axes_and_legend() {
        let c = parse(
            r#"<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:barChart><c:barDir val="bar"/><c:grouping val="stacked"/>
            <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:tx>
              <c:val><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>1.5</c:v></c:pt><c:pt idx="2"><c:v>x</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>
            <c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>A</c:v></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></c:spPr>
              <c:dPt><c:idx val="2"/><c:spPr><a:noFill/></c:spPr></c:dPt>
              <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat></c:ser>
            <c:gapWidth val="900"/><c:overlap val="100"/><c:axId val="7"/><c:axId val="8"/></c:barChart>
            <c:catAx><c:axId val="7"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="8"/></c:catAx>
            <c:valAx><c:axId val="8"/><c:scaling><c:max val="10"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:majorGridlines/><c:numFmt formatCode="0%" sourceLinked="0"/><c:tickLblPos val="none"/><c:crossBetween val="midCat"/><c:majorUnit val="-2"/></c:valAx>
            </c:plotArea><c:legend><c:legendPos val="b"/><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr></a:p></c:txPr></c:legend></c:chart>"#,
        );
        assert!(c.auto_title_deleted);
        let p = &c.plots[0];
        assert_eq!(
            p.kind,
            PlotKind::Bar {
                horizontal: true,
                gap_width: 500.0,
                overlap: 100.0
            }
        );
        assert_eq!(p.grouping, Grouping::Stacked);
        // Sorted by order.
        assert_eq!(p.series[0].name.as_deref(), Some("A"));
        assert_eq!(p.series[1].name.as_deref(), Some("B"));
        assert_eq!(p.series[1].values.numbers, [Some(1.5), None, None]);
        assert_eq!(p.series[0].categories.text, [None, Some("Q2".into())]);
        assert!(matches!(
            p.series[0].point_look(2).and_then(|l| l.fill.as_ref()),
            Some(Fill::None)
        ));
        let cat = c.axis(7).unwrap();
        assert!(cat.reversed && !cat.deleted && cat.labels);
        assert_eq!((cat.side, cat.major_tick), (Side::Left, TickMark::None));
        let v = c.axis(8).unwrap();
        assert!(v.deleted && !v.labels && v.mid_category && v.gridlines.is_some());
        assert_eq!((v.max, v.major_unit), (Some(10.0), None));
        assert_eq!(v.format, Some(("0%".into(), false)));
        let legend = c.legend.as_ref().unwrap();
        assert_eq!(
            (legend.position, legend.text.size),
            (LegendPos::Bottom, Some(9.0))
        );
    }

    #[test]
    fn hostile_counts_are_capped() {
        let c = parse(
            r#"<c:chart><c:plotArea><c:pieChart><c:ser><c:val><c:numRef><c:numCache><c:ptCount val="1e12"/><c:pt idx="99999999"><c:v>1</c:v></c:pt><c:pt idx="-1"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:firstSliceAng val="450"/></c:pieChart><c:surfaceChart/></c:plotArea></c:chart>"#,
        );
        assert_eq!(c.plots.len(), 1);
        assert_eq!(c.plots[0].kind, PlotKind::Pie { first_slice: 90.0 });
        assert_eq!(c.plots[0].series[0].values.len(), MAX_POINTS);
        assert!(
            c.plots[0].series[0]
                .values
                .numbers
                .iter()
                .all(Option::is_none)
        );
    }
}
