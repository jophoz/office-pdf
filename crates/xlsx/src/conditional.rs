//! Conditional formatting: the differential formats of `styles.xml`
//! (`dxfs`) and a worksheet's `conditionalFormatting` rules, as written.
//! Deciding which cells a rule takes is the drawing stage's job.

use crate::refs::CellRange;
use crate::styles::{Border, Color, Fill, Pattern, Underline};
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

/// A colour scale's threshold (`cfvo`).
#[derive(Clone, Debug, PartialEq)]
pub enum Threshold {
    Min,
    Max,
    Number(String),
    Percent(String),
    Percentile(String),
    Formula(String),
}

impl Threshold {
    fn parse(node: El) -> Option<Self> {
        let val = || attr(node, "val").unwrap_or("").to_string();
        Some(match attr(node, "type")? {
            "min" => Self::Min,
            "max" => Self::Max,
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
    /// A formula; true when it is.
    Expression(String),
    /// A rule not read (data bars, icon sets, time periods).
    Other,
}

/// One `cfRule`.
#[derive(Clone, Debug, PartialEq)]
pub struct Rule {
    pub condition: Condition,
    /// Lower first.
    pub priority: i32,
    pub stop_if_true: bool,
    pub dxf: Option<u32>,
}

impl Rule {
    fn parse(node: El) -> Option<Self> {
        let formulas: Vec<String> = children(node, "formula").map(text).collect();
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
            "expression" => Condition::Expression(formulas.into_iter().next()?),
            _ => Condition::Other,
        };
        Some(Self {
            condition,
            priority: i32_attr(node, "priority").unwrap_or(i32::MAX),
            stop_if_true: bool_attr(node, "stopIfTrue").unwrap_or(false),
            dxf: u32_attr(node, "dxfId"),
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
    pub(crate) fn parse(node: El) -> Option<Self> {
        let ranges: Vec<CellRange> = attr(node, "sqref")?
            .split_whitespace()
            .filter_map(CellRange::parse)
            .collect();
        let rules: Vec<Rule> = children(node, "cfRule").filter_map(Rule::parse).collect();
        (!ranges.is_empty() && !rules.is_empty()).then_some(Self { ranges, rules })
    }
}
