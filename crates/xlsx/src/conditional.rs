//! Conditional formatting: the differential formats of `styles.xml`
//! (`dxfs`) and a worksheet's `conditionalFormatting` rules, as written.
//! Deciding which cells a rule takes is the drawing stage's job.

use std::collections::HashMap;

use crate::refs::CellRange;
use crate::styles::{Border, Color, ColorKind, Fill, Pattern, Underline};
use crate::xml::{El, attr, bool_attr, child, children, i32_attr, text, u32_attr};

/// The font changes of a differential format: only what it sets.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct DxfFont {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub strike: Option<bool>,
    pub underline: Option<Underline>,
    pub color: Option<Color>,
}

/// A differential format (`dxf`): what a rule changes in a cell's format.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Dxf {
    pub font: Option<DxfFont>,
    /// A plain fill is `Pattern::Solid` with its colour in `fg`.
    pub fill: Option<Fill>,
    /// Only the edges with a style change.
    pub border: Option<Border>,
    /// (id, format code).
    pub num_fmt: Option<(u32, String)>,
}

impl Dxf {
    pub(crate) fn parse(node: El) -> Self {
        Self {
            font: child(node, "font").map(parse_font),
            fill: child(node, "fill").and_then(parse_fill),
            border: child(node, "border").map(Border::parse),
            num_fmt: child(node, "numFmt").and_then(|n| {
                Some((
                    u32_attr(n, "numFmtId")?,
                    attr(n, "formatCode").unwrap_or("").to_string(),
                ))
            }),
        }
    }
}

fn parse_font(node: El) -> DxfFont {
    let on = |name| child(node, name).map(|n| bool_attr(n, "val").unwrap_or(true));
    DxfFont {
        bold: on("b"),
        italic: on("i"),
        strike: on("strike"),
        underline: child(node, "u").map(|u| match attr(u, "val").unwrap_or("single") {
            "double" => Underline::Double,
            "singleAccounting" => Underline::SingleAccounting,
            "doubleAccounting" => Underline::DoubleAccounting,
            "none" => Underline::None,
            _ => Underline::Single,
        }),
        color: child(node, "color").and_then(Color::parse),
    }
}

/// A dxf's fill: a `patternFill` with no type is solid in its `bgColor`
/// (Excel writes the plain fills of rules that way); a patterned one keeps
/// `fgColor` for the pattern and `bgColor` behind it.
fn parse_fill(node: El) -> Option<Fill> {
    let p = child(node, "patternFill")?;
    let fg = child(p, "fgColor").and_then(Color::parse);
    let bg = child(p, "bgColor").and_then(Color::parse);
    let pattern = match attr(p, "patternType") {
        None => Pattern::Solid,
        Some(t) => Pattern::parse(t),
    };
    match pattern {
        Pattern::None => Some(Fill::None),
        Pattern::Solid => Some(Fill::Pattern {
            pattern,
            fg: Some(bg.or(fg)?),
            bg: None,
        }),
        _ => Some(Fill::Pattern { pattern, fg, bg }),
    }
}

/// `ST_ConditionalFormattingOperator`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Operator {
    LessThan,
    LessThanOrEqual,
    Equal,
    NotEqual,
    GreaterThanOrEqual,
    GreaterThan,
    Between,
    NotBetween,
}

/// A colour scale's or a data bar's threshold (`cfvo`).
#[derive(Clone, Debug, PartialEq)]
pub enum Threshold {
    Min,
    Max,
    /// A data bar's automatic ends: the lowest value but at most 0, the
    /// highest but at least 0 (`x14:cfvo`).
    AutoMin,
    AutoMax,
    Number(String),
    Percent(String),
    Percentile(String),
    Formula(String),
}

impl Threshold {
    /// A `cfvo`; Excel 2010's (`x14:cfvo`) keep the value in `xm:f`.
    fn parse(node: El) -> Option<Self> {
        let val = || match child(node, "f") {
            Some(f) => text(f).trim().to_string(),
            None => attr(node, "val").unwrap_or("").to_string(),
        };
        Some(match attr(node, "type")? {
            "min" => Self::Min,
            "max" => Self::Max,
            "autoMin" => Self::AutoMin,
            "autoMax" => Self::AutoMax,
            "num" => Self::Number(val()),
            "percent" => Self::Percent(val()),
            "percentile" => Self::Percentile(val()),
            "formula" => Self::Formula(val()),
            _ => return None,
        })
    }
}

/// What a rule tests.
#[derive(Clone, Debug, PartialEq)]
pub enum Condition {
    /// The value against one formula, or two for `between`.
    CellIs {
        operator: Operator,
        formulas: Vec<String>,
    },
    ContainsText(String),
    NotContainsText(String),
    BeginsWith(String),
    EndsWith(String),
    ContainsBlanks,
    NotContainsBlanks,
    ContainsErrors,
    NotContainsErrors,
    Duplicate,
    Unique,
    /// The `rank` highest (or lowest) values, or that percentage of them.
    Top {
        rank: u32,
        percent: bool,
        bottom: bool,
    },
    /// Above (or below) the average, or `std_dev` deviations from it.
    Average {
        above: bool,
        equal: bool,
        std_dev: u32,
    },
    /// Thresholds and their colours, low to high.
    ColorScale(Vec<(Threshold, Color)>),
    DataBar(Box<DataBar>),
    IconSet(Box<IconSet>),
    /// A formula; true when it is.
    Expression(String),
    /// Dates in a period around today.
    TimePeriod(TimePeriod),
    /// A rule not read.
    Other,
}

/// `ST_TimePeriod`: weeks start on Sunday.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TimePeriod {
    Today,
    Yesterday,
    Tomorrow,
    Last7Days,
    ThisWeek,
    LastWeek,
    NextWeek,
    ThisMonth,
    LastMonth,
    NextMonth,
}

/// One `cfRule`.
#[derive(Clone, Debug, PartialEq)]
pub struct Rule {
    pub condition: Condition,
    /// Lower first.
    pub priority: i32,
    pub stop_if_true: bool,
    pub dxf: Option<u32>,
    /// The format an Excel 2010 rule carries itself (`x14:dxf`).
    pub inline_dxf: Option<Box<Dxf>>,
}

impl Rule {
    fn parse(node: El, extensions: &HashMap<&str, El>) -> Option<Self> {
        // Excel 2010 rules (`x14:cfRule`) keep their formulas in `xm:f`.
        let formulas: Vec<String> = children(node, "formula")
            .chain(children(node, "f"))
            .map(text)
            .collect();
        let text_attr = || attr(node, "text").unwrap_or("").to_string();
        let condition = match attr(node, "type")? {
            "cellIs" => Condition::CellIs {
                operator: match attr(node, "operator")? {
                    "lessThan" => Operator::LessThan,
                    "lessThanOrEqual" => Operator::LessThanOrEqual,
                    "equal" => Operator::Equal,
                    "notEqual" => Operator::NotEqual,
                    "greaterThanOrEqual" => Operator::GreaterThanOrEqual,
                    "greaterThan" => Operator::GreaterThan,
                    "between" => Operator::Between,
                    "notBetween" => Operator::NotBetween,
                    _ => return None,
                },
                formulas,
            },
            "containsText" => Condition::ContainsText(text_attr()),
            "notContainsText" => Condition::NotContainsText(text_attr()),
            "beginsWith" => Condition::BeginsWith(text_attr()),
            "endsWith" => Condition::EndsWith(text_attr()),
            "containsBlanks" => Condition::ContainsBlanks,
            "notContainsBlanks" => Condition::NotContainsBlanks,
            "containsErrors" => Condition::ContainsErrors,
            "notContainsErrors" => Condition::NotContainsErrors,
            "duplicateValues" => Condition::Duplicate,
            "uniqueValues" => Condition::Unique,
            "top10" => Condition::Top {
                rank: u32_attr(node, "rank").unwrap_or(10),
                percent: bool_attr(node, "percent").unwrap_or(false),
                bottom: bool_attr(node, "bottom").unwrap_or(false),
            },
            "aboveAverage" => Condition::Average {
                above: bool_attr(node, "aboveAverage").unwrap_or(true),
                equal: bool_attr(node, "equalAverage").unwrap_or(false),
                std_dev: u32_attr(node, "stdDev").unwrap_or(0).min(3),
            },
            "colorScale" => {
                let scale = child(node, "colorScale")?;
                let thresholds = children(scale, "cfvo").filter_map(Threshold::parse);
                let colors = children(scale, "color").filter_map(Color::parse);
                let stops: Vec<_> = thresholds.zip(colors).collect();
                if !(2..=3).contains(&stops.len()) {
                    return None;
                }
                Condition::ColorScale(stops)
            }
            "dataBar" => {
                let mut bar = DataBar::parse(child(node, "dataBar")?)?;
                let ext = child(node, "extLst")
                    .into_iter()
                    .flat_map(|l| children(l, "ext"))
                    .filter_map(|e| child(e, "id"))
                    .find_map(|id| extensions.get(text(id).trim()));
                if let Some(x14) = ext {
                    bar.extend(*x14);
                }
                Condition::DataBar(Box::new(bar))
            }
            "iconSet" => Condition::IconSet(Box::new(IconSet::parse(child(node, "iconSet")?)?)),
            "expression" => Condition::Expression(formulas.into_iter().next()?),
            "timePeriod" => Condition::TimePeriod(match attr(node, "timePeriod")? {
                "today" => TimePeriod::Today,
                "yesterday" => TimePeriod::Yesterday,
                "tomorrow" => TimePeriod::Tomorrow,
                "last7Days" => TimePeriod::Last7Days,
                "thisWeek" => TimePeriod::ThisWeek,
                "lastWeek" => TimePeriod::LastWeek,
                "nextWeek" => TimePeriod::NextWeek,
                "thisMonth" => TimePeriod::ThisMonth,
                "lastMonth" => TimePeriod::LastMonth,
                "nextMonth" => TimePeriod::NextMonth,
                _ => return None,
            }),
            _ => Condition::Other,
        };
        Some(Self {
            condition,
            priority: i32_attr(node, "priority").unwrap_or(i32::MAX),
            stop_if_true: bool_attr(node, "stopIfTrue").unwrap_or(false),
            dxf: u32_attr(node, "dxfId"),
            inline_dxf: child(node, "dxf").map(|d| Box::new(Dxf::parse(d))),
        })
    }
}

/// A `conditionalFormatting` element: its rules over its ranges (`sqref`).
#[derive(Clone, Debug, PartialEq)]
pub struct ConditionalFormat {
    pub ranges: Vec<CellRange>,
    pub rules: Vec<Rule>,
}

impl ConditionalFormat {
    /// `extensions`: the worksheet's Excel 2010 rules by id
    /// ([`extension_rules`]), which carry the rest of a data bar.
    pub(crate) fn parse(node: El, extensions: &HashMap<&str, El>) -> Option<Self> {
        let ranges: Vec<CellRange> = attr(node, "sqref")?
            .split_whitespace()
            .filter_map(CellRange::parse)
            .collect();
        let rules: Vec<Rule> = children(node, "cfRule")
            .filter_map(|r| Rule::parse(r, extensions))
            .collect();
        (!ranges.is_empty() && !rules.is_empty()).then_some(Self { ranges, rules })
    }
}

/// Where a data bar's axis goes.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum AxisPosition {
    /// Between the negative and the positive values, when there are
    /// negatives.
    Automatic,
    /// At the cell's middle.
    Middle,
    /// No axis: every bar grows from the start of the cell.
    None,
}

/// A data bar rule: the main element's thresholds, colour and lengths, with
/// what an Excel 2010 extension (`x14:dataBar`) adds. Without one, the
/// defaults are those of Excel 2007's bars.
#[derive(Clone, Debug, PartialEq)]
pub struct DataBar {
    pub min: Threshold,
    pub max: Threshold,
    pub color: Color,
    /// The cell's value shows over the bar.
    pub show_value: bool,
    /// The shortest and longest bar, in percent of the cell.
    pub min_length: u32,
    pub max_length: u32,
    pub gradient: bool,
    pub border: Option<Color>,
    /// Negative values' fill and border; None takes the positive ones.
    pub negative_fill: Option<Color>,
    pub negative_border: Option<Color>,
    pub axis: AxisPosition,
    pub axis_color: Color,
    pub right_to_left: bool,
}

fn rgb(r: u8, g: u8, b: u8) -> Color {
    Color {
        kind: ColorKind::Argb([0xFF, r, g, b]),
        tint: 0.0,
    }
}

impl DataBar {
    fn parse(node: El) -> Option<Self> {
        let mut cfvo = children(node, "cfvo").filter_map(Threshold::parse);
        Some(Self {
            min: cfvo.next()?,
            max: cfvo.next()?,
            color: child(node, "color").and_then(Color::parse)?,
            show_value: bool_attr(node, "showValue").unwrap_or(true),
            min_length: u32_attr(node, "minLength").unwrap_or(10).min(100),
            max_length: u32_attr(node, "maxLength").unwrap_or(90).min(100),
            gradient: true,
            border: None,
            negative_fill: None,
            negative_border: None,
            axis: AxisPosition::None,
            axis_color: rgb(0, 0, 0),
            right_to_left: false,
        })
    }

    /// Lay an `x14:dataBar` over the main element's reading.
    fn extend(&mut self, rule: El) {
        let Some(x) = child(rule, "dataBar") else {
            return;
        };
        let color = |name| child(x, name).and_then(Color::parse);
        // Its thresholds keep their formulas in `xm:f`; the main element's
        // `val` says the same, so only the automatic ends are taken.
        let mut cfvo = children(x, "cfvo");
        for slot in [&mut self.min, &mut self.max] {
            if let Some(t) = cfvo.next().and_then(Threshold::parse)
                && matches!(t, Threshold::AutoMin | Threshold::AutoMax)
            {
                *slot = t;
            }
        }
        self.min_length = u32_attr(x, "minLength").unwrap_or(10).min(100);
        self.max_length = u32_attr(x, "maxLength").unwrap_or(90).min(100);
        self.gradient = bool_attr(x, "gradient").unwrap_or(true);
        self.border = bool_attr(x, "border")
            .unwrap_or(false)
            .then(|| color("borderColor").unwrap_or(self.color));
        self.negative_fill = (!bool_attr(x, "negativeBarColorSameAsPositive").unwrap_or(false))
            .then(|| color("negativeFillColor").unwrap_or(rgb(255, 0, 0)));
        self.negative_border = (!bool_attr(x, "negativeBarBorderColorSameAsPositive")
            .unwrap_or(true))
        .then(|| color("negativeBorderColor").unwrap_or(rgb(255, 0, 0)));
        self.axis = match attr(x, "axisPosition") {
            Some("middle") => AxisPosition::Middle,
            Some("none") => AxisPosition::None,
            _ => AxisPosition::Automatic,
        };
        if let Some(c) = color("axisColor") {
            self.axis_color = c;
        }
        self.right_to_left = attr(x, "direction") == Some("rightToLeft");
    }
}

/// An icon set rule: the icon for the highest threshold a number reaches.
#[derive(Clone, Debug, PartialEq)]
pub struct IconSet {
    /// As written: `3Arrows` … `5Boxes`, `NoIcons`.
    pub name: String,
    /// From the first (any number) up, each with whether reaching it
    /// means at least (`gte`, the default) or past it.
    pub thresholds: Vec<(Threshold, bool)>,
    pub show_value: bool,
    /// The icons in the opposite order.
    pub reverse: bool,
    /// Excel 2010's chosen icons (`x14:cfIcon`), one per threshold:
    /// set and index.
    pub icons: Vec<(String, u32)>,
}

impl IconSet {
    fn parse(node: El) -> Option<Self> {
        let thresholds: Vec<(Threshold, bool)> = children(node, "cfvo")
            .filter_map(|c| Some((Threshold::parse(c)?, bool_attr(c, "gte").unwrap_or(true))))
            .collect();
        if !(2..=5).contains(&thresholds.len()) {
            return None;
        }
        let icons: Vec<(String, u32)> = children(node, "cfIcon")
            .map(|c| {
                (
                    attr(c, "iconSet").unwrap_or("NoIcons").to_string(),
                    u32_attr(c, "iconId").unwrap_or(0),
                )
            })
            .collect();
        Some(Self {
            name: attr(node, "iconSet")
                .unwrap_or("3TrafficLights1")
                .to_string(),
            thresholds,
            show_value: bool_attr(node, "showValue").unwrap_or(true),
            reverse: bool_attr(node, "reverse").unwrap_or(false),
            icons: if bool_attr(node, "custom").unwrap_or(false) {
                icons
            } else {
                Vec::new()
            },
        })
    }
}

/// The rules that only an Excel 2010 extension holds, with their ranges
/// (`xm:sqref`): icon sets that Excel 2007 lacks (`3Stars`, `3Triangles`,
/// `5Boxes`) or with icons of their own, and rules whose formulas read
/// other sheets (their format inline, `x14:dxf`).
pub(crate) fn extension_formats(root: El) -> Vec<ConditionalFormat> {
    let mut formats = Vec::new();
    let lists = child(root, "extLst")
        .into_iter()
        .flat_map(|l| children(l, "ext"));
    for ext in lists {
        for cfs in children(ext, "conditionalFormattings") {
            for cf in children(cfs, "conditionalFormatting") {
                let ranges: Vec<CellRange> = child(cf, "sqref")
                    .map(text)
                    .unwrap_or_default()
                    .split_whitespace()
                    .filter_map(CellRange::parse)
                    .collect();
                let rules: Vec<Rule> = children(cf, "cfRule")
                    // A data bar here completes the one of the main list.
                    .filter(|r| attr(*r, "type") != Some("dataBar"))
                    .filter_map(|r| Rule::parse(r, &HashMap::new()))
                    .collect();
                if !ranges.is_empty() && !rules.is_empty() {
                    formats.push(ConditionalFormat { ranges, rules });
                }
            }
        }
    }
    formats
}

/// A worksheet's Excel 2010 conditional rules (`extLst` …
/// `x14:conditionalFormatting/x14:cfRule`) by their id.
pub(crate) fn extension_rules<'a, 'i>(root: El<'a, 'i>) -> HashMap<&'a str, El<'a, 'i>> {
    let mut rules = HashMap::new();
    let lists = child(root, "extLst")
        .into_iter()
        .flat_map(|l| children(l, "ext"));
    for ext in lists {
        for cfs in children(ext, "conditionalFormattings") {
            for cf in children(cfs, "conditionalFormatting") {
                for rule in children(cf, "cfRule") {
                    if let Some(id) = attr(rule, "id") {
                        rules.insert(id.trim(), rule);
                    }
                }
            }
        }
    }
    rules
}
