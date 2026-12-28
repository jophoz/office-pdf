//! A prepared chart laid out in its frame and drawn: where the title, the
//! legend and the plot go, the axes with their labels, the series, and what
//! stands on them (docs/MEASUREMENTS.md, "Gráficos" and "Detalhes dos
//! gráficos").

use drawingml::chart::{ErrorBars, TickMark};
use drawingml::geometry::ResolvedCommand as Cmd;

use super::*;
use crate::paint::Painter;
use crate::place::Placement;

/// A line of text's height and how far its baseline stands under its
/// centre, of the size (Calibri's, as the rest was measured).
const LINE: f64 = 1.2207;
const BASELINE: f64 = 0.346;
/// The top and the bottom of a title's line inside its band, `a + b × size`
/// to the baseline.
const TITLE_TOP: (f64, f64) = (1.56, 0.952);
const TITLE_BOTTOM: (f64, f64) = (1.4, 0.2685);
/// From an axis to the box of its labels under it, of their size, and how
/// far that box may pass the room's edge.
const LABEL_DROP: f64 = 0.638;
const LABEL_SINK: f64 = 4.5;
/// From the plot to the baseline of labels over it, of their size.
const LABEL_RISE: f64 = 1.0117;
/// The room between a data label's box and what it labels, and its insets.
const POINT_GAP: f64 = 3.0;
const INSETS: (f64, f64) = (3.0, 1.5);
/// Half a marker, which a line's label clears even without one.
const MARKER_REACH: f64 = 2.5;
/// The most of the chart's height turned labels take.
const TURNED_MAX: f64 = 0.4;
/// And the most wrapped ones do: 0.337 still wraps, 0.365 turns.
const WRAPPED_MAX: f64 = 0.35;
/// How much of a turned label's width counts against the left margin.
const TURNED_LEAN: f64 = 0.958;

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

/// A line of text to draw: from `x` on the baseline `y`, turned `angle`
/// degrees clockwise about that point.
struct Text {
    label: Label,
    x: f64,
    y: f64,
    angle: f64,
}

fn label_width(l: &Label, fonts: &dyn TextHost) -> f64 {
    f64::from(fonts.width(l))
}

/// `label` broken into lines at most `max` wide, after spaces and hyphens;
/// a longer word stays whole.
fn wrap(label: &Label, max: f64, fonts: &dyn TextHost) -> Vec<Label> {
    if label_width(label, fonts) <= max {
        return vec![label.clone()];
    }
    let line = |text: &str| Label::new(text.trim_end(), label.props.clone());
    let mut out = Vec::new();
    let mut held = String::new();
    for word in label.text.split_inclusive([' ', '-']) {
        let longer = format!("{held}{word}");
        if !held.is_empty() && label_width(&line(&longer), fonts) > max {
            out.push(line(&held));
            held = word.to_string();
        } else {
            held = longer;
        }
    }
    out.push(line(&held));
    out
}

/// `label` cut to `max` wide, ending in an ellipsis.
fn cut(label: &Label, max: f64, fonts: &dyn TextHost) -> Label {
    if label_width(label, fonts) <= max {
        return label.clone();
    }
    let ends: Vec<usize> = label.text.char_indices().map(|(i, _)| i).collect();
    let at = |n: usize| {
        let text = format!("{}...", label.text[..ends[n]].trim_end());
        Label::new(&text, label.props.clone())
    };
    let fits = ends.partition_point(|&i| {
        let text = format!("{}...", label.text[..i].trim_end());
        label_width(&Label::new(&text, label.props.clone()), fonts) <= max
    });
    at(fits.saturating_sub(1))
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

/// How a legend spaces its entries: a key's width, the gap to its text and
/// the gap after the entry; every key as wide as a line's when it has one,
/// and wider with a trend line's.
#[derive(Clone, Copy)]
struct Keys {
    width: f64,
    gap: f64,
    after: Option<f64>,
}

impl Keys {
    fn of(l: &LegendPrep) -> Self {
        let has = |f: fn(&Key) -> bool| l.entries.iter().any(|e| f(&e.key));
        let k = l.size / LABEL_SIZE;
        if has(|k| matches!(k, Key::Trend(_))) {
            Self {
                width: TREND_KEY.0,
                gap: TREND_KEY.1,
                after: Some(TREND_KEY.2),
            }
        } else if has(|k| matches!(k, Key::Line(..))) {
            Self {
                width: LINE_KEY,
                gap: LINE_KEY_GAP,
                after: Some(affine(LINE_ENTRY_GAP, l.size)),
            }
        } else {
            Self {
                width: KEY_SIZE * k,
                gap: KEY_GAP * k,
                after: None,
            }
        }
    }
}

/// The key, the gap to its text and the gap between entries in a legend
/// with a trend line.
const TREND_KEY: (f64, f64, f64) = (25.2, 2.82, 15.47);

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

/// Where a manual layout puts something `auto` would put at (`x`, `y`).
fn moved(layout: &Layout, (x, y): (f64, f64), (w, h): (f64, f64)) -> (f64, f64) {
    let place = |at: Option<f64>, edge: bool, auto: f64, size: f64| match at {
        Some(v) if edge => v * size,
        Some(v) => auto + v * size,
        None => auto,
    };
    (
        place(layout.x, layout.x_edge, x, w),
        place(layout.y, layout.y_edge, y, h),
    )
}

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
    let mut room = Rect {
        x0: PAD,
        y0: PAD,
        x1: w - PAD,
        y1: h - PAD,
    };
    let mut texts: Vec<Text> = Vec::new();

    if let Some(title) = &t.title {
        let lines = title.lines.iter();
        let lines: Vec<Label> = lines.flat_map(|l| wrap(l, w - 2.0 * PAD, fonts)).collect();
        let widths: Vec<f64> = lines.iter().map(|l| label_width(l, fonts)).collect();
        let widest = widths.iter().copied().fold(0.0, f64::max);
        let ts = lines.first().map_or(TITLE_SIZE, |l| f64::from(l.size()));
        let pitch = LINE * ts;
        // The title's box, for a layout of its own to move.
        let (mut x, mut y) = (
            w / 2.0 - widest / 2.0 - POINT_GAP,
            PAD + affine(TITLE_BASELINE, ts) - affine(TITLE_TOP, ts),
        );
        if let Some(l) = &title.layout {
            (x, y) = moved(l, (x, y), (w, h));
        }
        let extra = lines.len().saturating_sub(1) as f64 * pitch;
        for (i, (l, tw)) in lines.into_iter().zip(&widths).enumerate() {
            texts.push(Text {
                label: l,
                x: x + POINT_GAP + (widest - tw) / 2.0,
                y: y + affine(TITLE_TOP, ts) + pitch * i as f64,
                angle: 0.0,
            });
        }
        if !title.overlay {
            room.y0 = PAD + affine(TITLE_BAND, ts) + extra;
        }
    }

    // The legend takes its band from the space left, also when a layout of
    // its own moves it.
    let legend = t.legend.as_ref().filter(|l| !l.entries.is_empty());
    let legend_draw = legend.map_or(Vec::new(), |l| place_legend(l, fonts, (w, h), &mut room));

    let draw_plot = |painter: &mut Painter, r: Rect| {
        if t.plot_fill.is_some() || t.plot_border.is_some() {
            painter.paths(
                place,
                vec![frame.rect(r.x0, r.y0, r.x1, r.y1)],
                t.plot_fill.as_ref(),
                t.plot_border.as_ref(),
            );
        }
    };
    // A plot area with a layout of its own.
    let manual = t.plot_layout.and_then(|l| {
        let (x, y) = moved(&l, (room.x0, room.y0), (w, h));
        let (pw, ph) = (l.w? * w, l.h? * h);
        Some((
            Rect {
                x0: x,
                y0: y,
                x1: x + pw,
                y1: y + ph,
            },
            l.inner,
        ))
    });
    match &t.body {
        Body::Pie(pie) => {
            let r = manual.map_or(room, |m| m.0);
            let d = (r.x1 - r.x0).min(r.y1 - r.y0).max(0.0);
            let mut radius = d / 2.0;
            // Labels that may stand outside take an eighth of it.
            let inside = |l: &PointLabel| matches!(l.position.as_deref(), Some("ctr" | "inEnd"));
            let mut labels = pie.labels.iter().flatten().flatten();
            if manual.is_none() && labels.any(|l| !inside(l)) {
                radius = (0.875 * radius - 1.37).max(0.0);
            }
            let center = ((r.x0 + r.x1) / 2.0, (r.y0 + r.y1) / 2.0);
            draw_pie(painter, &frame, pie, center, radius, (w, fonts), &mut texts);
        }
        Body::Axes(a) => {
            let mut a = a.clone();
            let r = arrange(&mut a, fonts, room, manual, (w, h));
            if r.x1 > r.x0 && r.y1 > r.y0 {
                draw_plot(painter, r);
                draw_axes(painter, &frame, &a, r, (w, fonts), &mut texts);
            }
        }
        Body::Radar(g) => {
            let mut g = g.clone();
            draw_radar(
                painter,
                &frame,
                &mut g,
                manual.map_or(room, |m| m.0),
                fonts,
                &mut texts,
            );
        }
        Body::Empty => {}
    }

    for (e, keys, x, baseline) in legend_draw {
        let k = legend.map_or(1.0, |l| l.size / LABEL_SIZE);
        let kw = keys.width;
        let cy = baseline - LINE_CENTER * k;
        draw_key(painter, &frame, &e.key, (x, cy), (kw, KEY_SIZE * k));
        texts.push(Text {
            label: e.label.clone(),
            x: x + kw + keys.gap,
            y: baseline,
            angle: 0.0,
        });
    }

    let content: &mut Content = &mut painter.content;
    content.save_state();
    content.transform(place.matrix(painter.page_height));
    for t in texts {
        let (x, y) = (t.x as f32, (h - t.y) as f32);
        if !(x.is_finite() && y.is_finite()) {
            continue;
        }
        if t.angle == 0.0 {
            fonts.draw(content, &t.label, x, y);
        } else {
            let (sin, cos) = (-t.angle.to_radians()).sin_cos();
            let (sin, cos) = (sin as f32, cos as f32);
            content.save_state();
            content.transform([cos, sin, -sin, cos, x, y]);
            fonts.draw(content, &t.label, 0.0, 0.0);
            content.restore_state();
        }
    }
    content.restore_state();
}

/// A legend key centred on `cy` from `x`, `kw` wide, `size` high.
fn draw_key(
    painter: &mut Painter,
    frame: &Frame,
    key: &Key,
    (x, cy): (f64, f64),
    (kw, size): (f64, f64),
) {
    let place = frame.place;
    let line = |painter: &mut Painter, stroke: &Option<Stroke>| {
        if let Some(s) = stroke {
            let path = frame.poly(&[(x, cy), (x + kw, cy)], false);
            painter.paths(place, vec![path], None, Some(s));
        }
    };
    match key {
        Key::Square(fill, stroke) => painter.paths(
            place,
            vec![frame.rect(x, cy - size / 2.0, x + kw, cy + size / 2.0)],
            fill.as_ref(),
            stroke.as_ref(),
        ),
        Key::Circle(fill, stroke) => painter.paths(
            place,
            vec![frame.circle(x + kw / 2.0, cy, size / 2.0)],
            fill.as_ref(),
            stroke.as_ref(),
        ),
        Key::Trend(stroke) => line(painter, stroke),
        Key::Line(stroke, marker) => {
            line(painter, stroke);
            if let Some(m) = marker {
                draw_marker(painter, frame, m, x + kw / 2.0, cy);
            }
        }
        Key::Marker(Some(m)) => draw_marker(painter, frame, m, x + kw / 2.0, cy),
        Key::Marker(None) => {}
    }
}

/// Where a legend's entries go, taking its band from `room`.
fn place_legend<'l>(
    l: &'l LegendPrep,
    fonts: &dyn TextHost,
    (w, h): (f64, f64),
    room: &mut Rect,
) -> Vec<(&'l Entry, Keys, f64, f64)> {
    let k = l.size / LABEL_SIZE;
    let keys = Keys::of(l);
    let labels: Vec<f64> = l
        .entries
        .iter()
        .map(|e| label_width(&e.label, fonts))
        .collect();
    let widths: Vec<f64> = labels.iter().map(|lw| keys.width + keys.gap + lw).collect();
    let pitch = affine(LEGEND_PITCH, l.size);
    let bottom0 = room.y1;
    let mut out = Vec::new();
    match l.position {
        LegendPos::Bottom | LegendPos::Top => {
            let (rows, gap) = match keys.after {
                // One row, each entry's gap after it, or as many as fit.
                Some(gap) => {
                    let all: Vec<usize> = (0..widths.len()).collect();
                    let widest = widths.iter().copied().fold(0.0, f64::max);
                    let total = widths.iter().sum::<f64>() + gap * (widths.len() - 1) as f64;
                    let columns = if total <= room.x1 - room.x0 {
                        all.len()
                    } else {
                        (((room.x1 - room.x0 + gap) / (widest + gap)) as usize).max(1)
                    };
                    (all.chunks(columns).map(<[usize]>::to_vec).collect(), gap)
                }
                None => legend_rows(&widths, &labels, l.size, w),
            };
            // Columns as wide as their widest entry when the legend wraps.
            let columns = rows.first().map_or(0, Vec::len);
            let mut column_width = vec![0.0f64; columns];
            for row in &rows {
                for (c, &i) in row.iter().enumerate() {
                    column_width[c] = column_width[c].max(widths[i]);
                }
            }
            let total: f64 =
                column_width.iter().sum::<f64>() + gap * columns.saturating_sub(1) as f64;
            let shift = if keys.after.is_some() {
                LINE_LEGEND_SHIFT
            } else {
                LEGEND_SHIFT * k
            };
            let extra = rows.len().saturating_sub(1) as f64;
            // A top legend mirrors a bottom one; a wrapped legend's
            // last row sinks a little further.
            let first = if l.position == LegendPos::Bottom {
                let sink = if extra > 0.0 { WRAP_SINK } else { 0.0 };
                bottom0 - affine(LEGEND_SINK, l.size) + sink - extra * pitch
            } else {
                room.y0 + affine(LEGEND_SINK, l.size) + 2.0 * LINE_CENTER * k
            };
            for (r, row) in rows.iter().enumerate() {
                let mut x = w / 2.0 - total / 2.0 + shift;
                for (c, &i) in row.iter().enumerate() {
                    out.push((&l.entries[i], keys, x, first + r as f64 * pitch));
                    x += column_width[c] + gap;
                }
            }
            if !l.overlay {
                let band = affine(LEGEND_BAND, l.size) + extra * (pitch - WRAP_SINK);
                if l.position == LegendPos::Bottom {
                    room.y1 = bottom0 - band;
                } else {
                    room.y0 += band;
                }
            }
        }
        _ => {
            let ew = widths.iter().copied().fold(0.0, f64::max);
            let mid = (room.y0 + bottom0) / 2.0;
            let first = mid - pitch * (l.entries.len() - 1) as f64 / 2.0;
            let x = if l.position == LegendPos::Left {
                room.x0 - LEGEND_OVERHANG
            } else {
                room.x1 + LEGEND_OVERHANG - ew
            };
            for (i, e) in l.entries.iter().enumerate() {
                out.push((e, keys, x, first + pitch * i as f64 + LINE_CENTER * k));
            }
            if !l.overlay {
                if l.position == LegendPos::Left {
                    room.x0 = x + ew + affine(LEGEND_GAP, l.size);
                } else {
                    room.x1 = x - affine(LEGEND_GAP, l.size);
                }
            }
        }
    }
    if let Some(layout) = &l.layout {
        let (mut x0, mut y0) = (f64::MAX, f64::MAX);
        for (_, _, x, y) in &out {
            x0 = x0.min(*x);
            y0 = y0.min(*y);
        }
        match (layout.w, layout.h) {
            // As many columns as the box holds, the room left between them.
            (Some(bw), Some(bh)) => {
                let (bw, bh) = (bw * w, bh * h);
                let (x, y) = moved(layout, (x0, y0 - bh / 2.0), (w, h));
                let widest = widths.iter().copied().fold(0.0, f64::max);
                let n = widths.len();
                let columns = ((bw / widest.max(1.0)) as usize).clamp(1, n);
                let rows = n.div_ceil(columns);
                let columns = n.div_ceil(rows);
                let free = (bw - widest * columns as f64).max(0.0);
                let gap = 0.3 * free * 2.0 / columns.saturating_sub(1).max(2) as f64;
                let total = widest * columns as f64 + gap * (columns - 1) as f64;
                let start = x + (bw - total) / 2.0 + if columns > 1 { POINT_GAP } else { 0.0 };
                for (i, (_, _, ex, ey)) in out.iter_mut().enumerate() {
                    let (c, r) = (i % columns, i / columns);
                    *ex = start + (widest + gap) * c as f64;
                    *ey = y + bh * (r as f64 + 0.5) / rows as f64 + LINE_CENTER * k;
                }
            }
            _ => {
                let (x, y) = moved(layout, (x0, y0), (w, h));
                for (_, _, ex, ey) in &mut out {
                    *ex += x - x0;
                    *ey += y - y0;
                }
            }
        }
    }
    out
}

/// `a + b × size`.
fn affine((a, b): (f64, f64), size: f64) -> f64 {
    a + b * size
}

/// An axis title's band.
fn title_band(a: &AxisPrep) -> f64 {
    let title = a.title.as_ref().filter(|t| !t.overlay);
    title.map_or(0.0, |t| affine(TITLE_BAND, f64::from(t.label.size())))
}

/// Choose the axis' scale for `len` points, its labels `space(step)` apart
/// at least.
fn rescale(a: &mut AxisPrep, len: f64, space: &dyn Fn(&str) -> f64) {
    let Some(spec) = &a.spec else {
        return;
    };
    let unit = a.axis.and_then(|x| x.display_unit).unwrap_or(1.0);
    let fits = |step: f64, n: f64| {
        let label = format_number(step / unit, &spec.code, spec.date1904);
        len / n >= space(&label)
    };
    let (scale, labels) = spec.scale(a.axis, &fits);
    a.scale = AxisScale::Value(scale);
    a.labels = labels;
}

/// The labels of a category axis along the bottom or top, `band` points to
/// each: on one line, wrapped, or turned when a word does not fit; one in
/// how many shows when even turned they would touch.
fn arrange_categories(a: &mut AxisPrep, band: f64, high: f64, fonts: &dyn TextHost) {
    let line = LINE * a.size;
    let skip = a.axis.and_then(|x| x.label_skip);
    let own = a.axis.and_then(|x| x.rotation);
    let room = band * skip.unwrap_or(1) as f64;
    let longest = |l: &Label| {
        // A hyphenated word breaks at the hyphen, but has to fit whole.
        let words = l.text.split(' ');
        words
            .map(|t| label_width(&Label::new(t, l.props.clone()), fonts))
            .fold(0.0, f64::max)
    };
    let word = a.labels.iter().map(longest).fold(0.0, f64::max);
    let wraps = |l: &Label| wrap(l, room, fonts).len() as f64 * line <= WRAPPED_MAX * high;
    let turned = 45f64.to_radians().sin();
    a.angle = own.unwrap_or(if word <= room && a.labels.iter().all(wraps) {
        0.0
    } else if room * turned >= line {
        -45.0
    } else {
        -90.0
    });
    let sin = a.angle.abs().to_radians().sin();
    let cos = a.angle.abs().to_radians().cos();
    let (touch, lines): (f64, Vec<Vec<Label>>) = if a.angle == 0.0 {
        let room = room.max(word);
        let lines = a.labels.iter().map(|l| wrap(l, room, fonts));
        (word, lines.collect())
    } else {
        let max = (TURNED_MAX * high - line * cos) / sin;
        let lines = a.labels.iter().map(|l| vec![cut(l, max, fonts)]);
        (line / sin.max(0.1), lines.collect())
    };
    a.skip = skip.unwrap_or_else(|| (touch / band.max(1e-6) - 1e-6).ceil().max(1.0) as usize);
    a.lines = lines;
    let shown = || a.lines.iter().step_by(a.skip.max(1));
    a.band = if a.angle == 0.0 {
        let most = shown().map(Vec::len).max().unwrap_or(1);
        affine(AXIS_BAND, a.size).max(0.0) + (most.max(1) - 1) as f64 * line
    } else {
        let widest = shown().flatten().map(|l| label_width(l, fonts));
        let widest = widest.fold(0.0, f64::max);
        LABEL_DROP * a.size + widest * sin + line * cos - LABEL_SINK
    };
}

/// Lay the axes out inside `room`, or in the layout `manual` gives (the
/// plot itself with `true`): choose the scales, wrap the labels, and
/// return where the plot goes.
fn arrange(
    a: &mut Axes,
    fonts: &dyn TextHost,
    room: Rect,
    manual: Option<(Rect, bool)>,
    (w, h): (f64, f64),
) -> Rect {
    let mut r = match manual {
        Some((r, true)) => r,
        // Its box holds the labels, 6 pt inside.
        Some((r, false)) => Rect {
            x0: r.x0 + TOP_REACH,
            y0: r.y0 + TOP_REACH,
            x1: r.x1,
            y1: r.y1 - TOP_REACH,
        },
        None => room,
    };
    let inner = manual.is_some_and(|m| m.1);
    let low = |s: f64| s < 1e-9;
    let far = |s: f64| s > 1.0 - 1e-9;
    let table = a.table.as_ref().map(|t| {
        let line = LINE * t.size;
        (line + 3.8, line + 3.37, t.rows.len() as f64)
    });
    if manual.is_none() {
        for g in &a.groups {
            let (x, y) = (title_band(&g.x), title_band(&g.y));
            if far(g.x.label_side(&g.y)) {
                r.y0 += x;
            } else {
                r.y1 -= x;
            }
            if far(g.y.label_side(&g.x)) {
                r.x1 -= y;
            } else {
                r.x0 += y;
            }
        }
    }

    // The vertical axes: their scales by the height left, then the width
    // of their labels.
    let under = |g: &Group| match (table, g.x.labels.is_empty()) {
        (Some((head, row, n)), _) => head + row * n - TOP_REACH,
        (None, true) => 0.0,
        _ if low(g.x.label_side(&g.y)) || far(g.x.label_side(&g.y)) => {
            affine(AXIS_BAND, g.x.size).max(0.0)
        }
        _ => 0.0,
    };
    let taken = if inner {
        0.0
    } else {
        a.groups.iter().map(under).fold(0.0, f64::max)
    };
    let (left, right) = (r.x0, r.x1);
    for g in &mut a.groups {
        let line = LINE * g.y.size;
        rescale(&mut g.y, r.y1 - r.y0 - taken, &|_| line);
        let max = (w - 2.0 * PAD) / 2.0;
        g.y.lines = g.y.labels.iter().map(|l| wrap(l, max, fonts)).collect();
        if let Some(skip) = g.y.axis.and_then(|x| x.label_skip) {
            g.y.skip = skip;
        }
        let widest = g.y.lines.iter().flatten().map(|l| label_width(l, fonts));
        g.y.band = widest.fold(0.0, f64::max);
        if g.y.labels.is_empty() || inner {
            continue;
        }
        let k = g.y.size / LABEL_SIZE;
        let side = g.y.label_side(&g.x);
        let taken = g.y.band + LABEL_GAP * k - LABEL_OUTDENT;
        if low(side) {
            r.x0 = r.x0.max(left + taken);
        } else if far(side) {
            r.x1 = r.x1.min(right - taken);
        }
    }
    if let Some(t) = a.table.as_ref().filter(|_| !inner) {
        let names = t.rows.iter().map(|r| label_width(&r.1, fonts));
        r.x0 = r.x0.max(left + names.fold(0.0, f64::max) + table_key(t));
    }

    // The horizontal ones.
    let mut bands = (0.0f64, 0.0f64);
    for g in &mut a.groups {
        let size = g.x.size;
        // A label and twice its size to each interval.
        let props = g.x.labels.first().map(|l| l.props.clone());
        rescale(&mut g.x, r.x1 - r.x0, &|text| {
            let label = props.clone().map(|p| Label::new(text, p));
            label.map_or(0.0, |l| label_width(&l, fonts)) + 2.0 * size
        });
        if g.x.labels.is_empty() || table.is_some() {
            continue;
        }
        if let AxisScale::Category { count, mid } = g.x.scale {
            let n = if mid { count.max(2) - 1 } else { count.max(1) };
            arrange_categories(&mut g.x, (r.x1 - r.x0) / n as f64, h, fonts);
        } else {
            g.x.lines = g.x.labels.iter().map(|l| vec![l.clone()]).collect();
            g.x.band = affine(AXIS_BAND, size).max(0.0);
        }
        let side = g.x.label_side(&g.y);
        if low(side) {
            bands.1 = bands.1.max(g.x.band);
        } else if far(side) {
            bands.0 = bands.0.max(g.x.band);
        }
        if inner {
            continue;
        }
        if g.x.angle < 0.0 && g.x.angle > -90.0 && low(side) {
            // The first labels, turned, end inside the margin.
            let cos = g.x.angle.to_radians().cos();
            for (i, l) in g.x.lines.iter().enumerate().step_by(g.x.skip.max(1)) {
                let f = category_fraction(&g.x, i);
                let reach = l.first().map_or(0.0, |l| label_width(l, fonts)) * cos * TURNED_LEAN;
                if f < 0.9 {
                    r.x0 = r.x0.max((left + reach - r.x1 * f) / (1.0 - f));
                }
            }
            r.x0 = r.x0.min((r.x0 + r.x1) / 2.0);
        } else if g.x.angle == 0.0 && g.x.labels_on_edges() {
            let (first, last) = (g.x.labels.first(), g.x.labels.last());
            let (first, last) = if g.x.reversed() {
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
    if inner {
        return r;
    }
    // A label on the plot's edge pushes it in by what it passes the room.
    let edge = a.groups.iter().map(|g| &g.y);
    let edge = edge.filter(|y| !y.labels.is_empty() && y.labels_on_edges());
    let reach = edge
        .map(|y| (HALF_LINE * y.size - TOP_REACH).max(0.0))
        .fold(0.0, f64::max);
    r.y0 += if bands.0 > 0.0 { bands.0 } else { reach };
    r.y1 -= match table {
        Some((head, row, n)) => head + row * n - TOP_REACH,
        None if bands.1 > 0.0 => bands.1,
        None => reach,
    };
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

pub(super) fn value_fraction(s: &Scale, v: f64) -> f64 {
    if s.max <= s.min {
        return 0.0;
    }
    match s.log {
        Some(_) if v <= 0.0 => 0.0,
        Some(_) => (v / s.min).ln() / (s.max / s.min).ln(),
        None => (v - s.min) / (s.max - s.min),
    }
}

/// Fractions along an axis where its gridlines and tick marks go.
fn tick_fractions(axis: &AxisPrep, minor: bool) -> Vec<f64> {
    match &axis.scale {
        AxisScale::Value(s) => {
            let ticks = if minor { &s.minor } else { &s.ticks };
            let at = ticks.iter().map(|v| value_fraction(s, *v));
            at.filter(|f| (-1e-9..=1.0 + 1e-9).contains(f)).collect()
        }
        AxisScale::Category { .. } if minor => Vec::new(),
        AxisScale::Category { count, mid: true } if *count > 1 => (0..*count)
            .map(|i| i as f64 / (*count - 1) as f64)
            .collect(),
        AxisScale::Category { mid: true, .. } => vec![0.5],
        AxisScale::Category { count, .. } => (0..=*count)
            .map(|i| i as f64 / (*count).max(1) as f64)
            .collect(),
    }
}

/// A category's centre (or point, between gridlines) as a fraction.
fn category_fraction(axis: &AxisPrep, i: usize) -> f64 {
    match axis.scale {
        AxisScale::Category { count, mid: true } if count > 1 => i as f64 / (count - 1) as f64,
        AxisScale::Category { count, .. } => (i as f64 + 0.5) / count.max(1) as f64,
        AxisScale::Value(_) => 0.0,
    }
}

impl Group<'_> {
    /// Where (`along the categories or x`, `value`), both fractions, is.
    fn point(&self, r: Rect, (c, v): (f64, f64)) -> (f64, f64) {
        let x = along(&self.x, r.x0, r.x1);
        let y = along(&self.y, r.y1, r.y0);
        if self.categories_vertical {
            (x(v), y(c))
        } else {
            (x(c), y(v))
        }
    }

    fn categories(&self) -> &AxisPrep<'_> {
        if self.categories_vertical {
            &self.y
        } else {
            &self.x
        }
    }

    fn values(&self) -> &AxisPrep<'_> {
        if self.categories_vertical {
            &self.x
        } else {
            &self.y
        }
    }
}

/// A bar as placed: its corners along the values (`from` the base `to` the
/// tip) and across them.
#[derive(Clone, Copy, Debug)]
struct Bar {
    point: usize,
    value: f64,
    from: f64,
    to: f64,
    side: (f64, f64),
}

impl Bar {
    fn middle(&self) -> f64 {
        (self.side.0 + self.side.1) / 2.0
    }
}

/// Each series' bars.
fn bars(g: &Group, r: Rect, plot: &Plot) -> Vec<Vec<Bar>> {
    let PlotKind::Bar {
        gap_width, overlap, ..
    } = plot.kind
    else {
        return Vec::new();
    };
    let (cat, val) = (g.categories(), g.values());
    let (AxisScale::Category { count, .. }, AxisScale::Value(scale)) = (&cat.scale, &val.scale)
    else {
        return Vec::new();
    };
    let count = *count;
    let ((c0, c1), (v0, v1)) = if g.categories_vertical {
        ((r.y1, r.y0), (r.x0, r.x1))
    } else {
        ((r.x0, r.x1), (r.y1, r.y0))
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
    let base = cat.crossing(val);
    let mut pos = vec![0.0; count];
    let mut neg = vec![0.0; count];
    let value = |s: &Series, i: usize| s.values.numbers.get(i).copied().flatten();
    let totals: Vec<f64> = (0..count)
        .map(|i| {
            let all = plot.series.iter();
            all.map(|s| value(s, i).unwrap_or(0.0).abs()).sum()
        })
        .collect();
    let mut out = Vec::new();
    for (si, s) in plot.series.iter().enumerate() {
        let mut placed = Vec::new();
        for i in 0..count {
            let Some(value) = value(s, i) else {
                continue;
            };
            let mut v = value;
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
            placed.push(Bar {
                point: i,
                value,
                from: vpos(from.clamp(0.0, 1.0)),
                to: vpos(to.clamp(0.0, 1.0)),
                side: (c0 + s0, c0 + s1),
            });
        }
        out.push(placed);
    }
    out
}

/// The points of each series, placed: cumulative when stacked, None for a
/// gap.
fn points(g: &Group, r: Rect, plot: &Plot, blanks: Option<&str>) -> Vec<Vec<Option<(f64, f64)>>> {
    let AxisScale::Value(scale) = &g.values().scale else {
        return Vec::new();
    };
    if let AxisScale::Value(xscale) = &g.x.scale {
        let point = |s: &Series, i: usize, v: f64| {
            let x = value_fraction(xscale, scatter_x(s, i));
            g.point(r, (x, value_fraction(scale, v)))
        };
        let series = plot.series.iter();
        return series
            .map(|s| {
                let values = s.values.numbers.iter().enumerate();
                values.map(|(i, v)| v.map(|v| point(s, i, v))).collect()
            })
            .collect();
    }
    let AxisScale::Category { count, .. } = g.categories().scale else {
        return Vec::new();
    };
    let stacked = matches!(plot.grouping, Grouping::Stacked | Grouping::PercentStacked);
    let mut acc = vec![0.0; count];
    let value = |s: &Series, i: usize| s.values.numbers.get(i).copied().flatten();
    let totals: Vec<f64> = (0..count)
        .map(|i| {
            let all = plot.series.iter();
            all.map(|s| value(s, i).unwrap_or(0.0)).sum()
        })
        .collect();
    let mut out = Vec::new();
    for s in &plot.series {
        let mut placed = Vec::new();
        for i in 0..count {
            let v = match (value(s, i), stacked) {
                (v, true) => {
                    acc[i] += v.unwrap_or(0.0);
                    acc[i]
                }
                (Some(v), false) => v,
                (None, false) if blanks == Some("zero") => 0.0,
                (None, false) => {
                    placed.push(None);
                    continue;
                }
            };
            let v = if plot.grouping == Grouping::PercentStacked && totals[i] != 0.0 {
                v / totals[i]
            } else {
                v
            };
            let c = category_fraction(g.categories(), i);
            placed.push(Some(g.point(r, (c, value_fraction(scale, v)))));
        }
        out.push(placed);
    }
    out
}

/// A block of text lines centred on a point, as a data label places it.
struct Block {
    /// Half its size, insets included, as turned.
    half: (f64, f64),
}

impl Block {
    fn of(l: &PointLabel, fonts: &dyn TextHost) -> Self {
        let widest = l.lines.iter().map(|t| label_width(t, fonts));
        let size = l.lines.first().map_or(0.0, |t| f64::from(t.size()));
        let hw = widest.fold(0.0, f64::max) / 2.0 + INSETS.0;
        let hh = l.lines.len() as f64 * LINE * size / 2.0 + INSETS.1;
        let (sin, cos) = l.rotation.to_radians().sin_cos();
        let (sin, cos) = (sin.abs(), cos.abs());
        Self {
            half: (hw * cos + hh * sin, hw * sin + hh * cos),
        }
    }

    /// From the centre to the edge along the unit vector (`dx`, `dy`).
    fn exit(&self, (dx, dy): (f64, f64)) -> f64 {
        let along = |half: f64, d: f64| {
            if d.abs() < 1e-9 {
                f64::INFINITY
            } else {
                half / d.abs()
            }
        };
        along(self.half.0, dx).min(along(self.half.1, dy))
    }
}

/// Draw a data label's box centred on (`x`, `y`) and queue its text.
fn put_label(
    painter: &mut Painter,
    frame: &Frame,
    l: &PointLabel,
    (x, y): (f64, f64),
    (w, fonts): (f64, &dyn TextHost),
    texts: &mut Vec<Text>,
) {
    let (x, y) = (x + l.offset.0 * w, y + l.offset.1 * frame.h);
    let (hw, hh) = Block::of(l, fonts).half;
    if l.fill.is_some() || l.stroke.is_some() {
        painter.paths(
            frame.place,
            vec![frame.rect(x - hw, y - hh, x + hw, y + hh)],
            l.fill.as_ref(),
            l.stroke.as_ref(),
        );
    }
    let (sin, cos) = l.rotation.to_radians().sin_cos();
    let n = l.lines.len() as f64;
    for (i, t) in l.lines.iter().enumerate() {
        let size = f64::from(t.size());
        let dx = -label_width(t, fonts) / 2.0;
        let dy = (i as f64 + 0.5 - n / 2.0) * LINE * size + BASELINE * size;
        texts.push(Text {
            label: t.clone(),
            x: x + dx * cos - dy * sin,
            y: y + dx * sin + dy * cos,
            angle: l.rotation,
        });
    }
}

fn draw_axes(
    painter: &mut Painter,
    frame: &Frame,
    a: &Axes,
    r: Rect,
    host: (f64, &dyn TextHost),
    texts: &mut Vec<Text>,
) {
    let fonts = host.1;
    for g in &a.groups {
        draw_grid(painter, frame, g, r);
    }

    // Filled series first.
    let plots = || {
        let groups = a.groups.iter();
        groups.flat_map(|g| g.plots.iter().map(move |p| (g, p)))
    };
    for (g, p) in plots() {
        match p.plot.kind {
            PlotKind::Bar { .. } => draw_bars(painter, frame, g, r, p),
            PlotKind::Area => draw_areas(painter, frame, g, r, p),
            _ => {}
        }
    }
    for (g, p) in plots() {
        draw_errors(painter, frame, g, r, p, a.blanks);
    }
    for g in &a.groups {
        draw_axis_lines(painter, frame, g, r);
    }
    // Lines and markers over the axes.
    for (g, p) in plots() {
        match p.plot.kind {
            PlotKind::Line { .. } | PlotKind::Scatter => {
                draw_lines(painter, frame, g, r, p, a.blanks);
            }
            PlotKind::Bubble { scale, by_width } => {
                draw_bubbles(painter, frame, g, r, p, (scale, by_width));
            }
            _ => {}
        }
        draw_trends(painter, frame, g, r, p);
    }
    for (g, p) in plots() {
        draw_point_labels(painter, frame, (g, r), p, a.blanks, host, texts);
    }
    if let Some(t) = &a.table {
        draw_table(painter, frame, t, r, fonts, texts);
    }
    for (i, g) in a.groups.iter().enumerate() {
        let labels = i > 0 || a.table.is_none();
        axis_texts(frame, g, r, labels, host, texts);
    }
}

fn draw_grid(painter: &mut Painter, frame: &Frame, g: &Group, r: Rect) {
    let xpos = along(&g.x, r.x0, r.x1);
    let ypos = along(&g.y, r.y1, r.y0);
    // Gridlines: the vertical axis' run across, the horizontal one's up;
    // the minor ones first.
    for (axis, vertical, minor) in [
        (&g.x, false, true),
        (&g.y, true, true),
        (&g.x, false, false),
        (&g.y, true, false),
    ] {
        let stroke = if minor {
            &axis.minor_gridlines
        } else {
            &axis.gridlines
        };
        let Some(stroke) = stroke else {
            continue;
        };
        // The other axis' line runs where it crosses this one.
        let other = if vertical { &g.x } else { &g.y };
        let mut skip = Vec::new();
        skip.extend(other.line.as_ref().map(|_| other.crossing(axis)));
        if minor && axis.gridlines.is_some() {
            skip.extend(tick_fractions(axis, false));
        }
        let mut paths = Vec::new();
        for f in tick_fractions(axis, minor) {
            if skip.iter().any(|s| (s - f).abs() < 1e-9) {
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
        painter.paths(frame.place, paths, None, Some(stroke));
    }
}

/// The axis lines and their tick marks.
fn draw_axis_lines(painter: &mut Painter, frame: &Frame, g: &Group, r: Rect) {
    let xpos = along(&g.x, r.x0, r.x1);
    let ypos = along(&g.y, r.y1, r.y0);
    for (axis, vertical) in [(&g.x, false), (&g.y, true)] {
        let Some(stroke) = &axis.line else {
            continue;
        };
        let (p0, p1) = if vertical {
            let x = xpos(axis.crossing(&g.x));
            ((x, r.y1), (x, r.y0))
        } else {
            let y = ypos(axis.crossing(&g.y));
            ((r.x0, y), (r.x1, y))
        };
        painter.paths(
            frame.place,
            vec![frame.poly(&[p0, p1], false)],
            None,
            Some(stroke),
        );
        // Outside is where the labels are: past the far edge for an axis
        // there.
        let out = if vertical {
            if p0.0 > r.x0 && p0.0 >= r.x1 - 1e-6 {
                1.0
            } else {
                -1.0
            }
        } else if p0.1 < r.y1 && p0.1 <= r.y0 + 1e-6 {
            -1.0
        } else {
            1.0
        };
        let mut paths = Vec::new();
        for (minor, length) in [(false, TICK), (true, TICK / 2.0)] {
            let tick = axis.axis.map_or(TickMark::None, |a| {
                if minor { a.minor_tick } else { a.major_tick }
            });
            let (inside, outside) = match tick {
                TickMark::None => continue,
                TickMark::Inside => (length, 0.0),
                TickMark::Outside => (0.0, length),
                TickMark::Cross => (length, length),
            };
            let (inside, outside) = (-inside * out, outside * out);
            for f in tick_fractions(axis, minor) {
                paths.push(if vertical {
                    let y = ypos(f);
                    frame.poly(&[(p0.0 + outside, y), (p0.0 + inside, y)], false)
                } else {
                    let x = xpos(f);
                    frame.poly(&[(x, p0.1 + inside), (x, p0.1 + outside)], false)
                });
            }
        }
        painter.paths(frame.place, paths, None, Some(stroke));
    }
}

/// Where label `i` of an axis stands along it.
fn label_fraction(axis: &AxisPrep, i: usize) -> f64 {
    match &axis.scale {
        AxisScale::Value(s) => s.ticks.get(i).map_or(0.0, |v| value_fraction(s, *v)),
        AxisScale::Category { .. } => category_fraction(axis, i),
    }
}

/// The tick labels and the axis titles.
fn axis_texts(
    frame: &Frame,
    g: &Group,
    r: Rect,
    labels: bool,
    (w, fonts): (f64, &dyn TextHost),
    texts: &mut Vec<Text>,
) {
    let xpos = along(&g.x, r.x0, r.x1);
    let ypos = along(&g.y, r.y1, r.y0);
    let ky = g.y.size / LABEL_SIZE;
    let side = g.y.label_side(&g.x);
    let at = r.x0 + (r.x1 - r.x0) * side;
    let far = side > 1.0 - 1e-9;
    let line = LINE * g.y.size;
    for (i, lines) in g.y.lines.iter().enumerate().step_by(g.y.skip.max(1)) {
        let middle = ypos(label_fraction(&g.y, i));
        let first = middle - (lines.len() as f64 - 1.0) * line / 2.0;
        let widest = lines.iter().map(|l| label_width(l, fonts));
        let widest = widest.fold(0.0, f64::max);
        for (j, l) in lines.iter().enumerate() {
            let lw = label_width(l, fonts);
            let x = if far {
                at + LABEL_GAP * ky
            } else {
                at - LABEL_GAP * ky - lw - (widest - lw) / 2.0
            };
            texts.push(Text {
                label: l.clone(),
                x,
                y: first + j as f64 * line + LINE_CENTER * ky,
                angle: 0.0,
            });
        }
    }
    if let Some(t) = &g.y.title {
        let size = f64::from(t.label.size());
        let tw = label_width(&t.label, fonts);
        let band = affine(TITLE_BAND, size);
        let reach = if g.y.labels.is_empty() || (side > 1e-9 && !far) {
            0.0
        } else {
            LABEL_GAP * ky + g.y.band - LABEL_OUTDENT
        };
        let left = if far {
            r.x1 + reach
        } else {
            r.x0 - reach - band
        };
        let middle = (r.y0 + r.y1) / 2.0;
        let angle = t.rotation.unwrap_or(-90.0);
        let (x, y) = if angle < 0.0 {
            let x = if far {
                left + band - affine(TITLE_BOTTOM, size)
            } else {
                left + affine(TITLE_TOP, size)
            };
            (x, middle + tw / 2.0)
        } else if angle > 0.0 {
            (left + band - affine(TITLE_TOP, size), middle - tw / 2.0)
        } else if far {
            (left + POINT_GAP, middle + BASELINE * size)
        } else {
            (left + band - tw - POINT_GAP, middle + BASELINE * size)
        };
        push_title(frame, t, (x, y), angle, w, texts);
    }

    let k = g.x.size / LABEL_SIZE;
    let line = LINE * g.x.size;
    let side = g.x.label_side(&g.y);
    let at = r.y1 + (r.y0 - r.y1) * side;
    let far = side > 1.0 - 1e-9;
    let lines = if labels { &g.x.lines[..] } else { &[] };
    for (i, lines) in lines.iter().enumerate().step_by(g.x.skip.max(1)) {
        let x = xpos(label_fraction(&g.x, i));
        if g.x.angle == 0.0 {
            let first = if far {
                at - LABEL_RISE * g.x.size - (lines.len() as f64 - 1.0) * line
            } else {
                at + AXIS_BASELINE * k
            };
            for (j, l) in lines.iter().enumerate() {
                texts.push(Text {
                    label: l.clone(),
                    x: x - label_width(l, fonts) / 2.0,
                    y: first + j as f64 * line,
                    angle: 0.0,
                });
            }
            continue;
        }
        // Turned, the end nearest the axis stands on the category's middle.
        let angle = g.x.angle;
        let (sin, cos) = angle.to_radians().sin_cos();
        for l in lines {
            let lw = label_width(l, fonts);
            let away = LABEL_DROP * g.x.size + line / 2.0 * cos;
            let y = if far { at - away } else { at + away };
            let back = if (angle < 0.0) == far { 0.0 } else { lw };
            texts.push(Text {
                label: l.clone(),
                x: x - back * cos - BASELINE * g.x.size * sin,
                y: y - back * sin + BASELINE * g.x.size * cos,
                angle,
            });
        }
    }
    if let Some(t) = &g.x.title {
        let size = f64::from(t.label.size());
        let tw = label_width(&t.label, fonts);
        let band = affine(TITLE_BAND, size);
        let x = (r.x0 + r.x1) / 2.0 - tw / 2.0;
        let reach = if side > 1e-9 && !far { 0.0 } else { g.x.band };
        let y = if far {
            r.y0 - reach - band + affine(TITLE_TOP, size)
        } else {
            r.y1 + reach + band - affine(TITLE_BOTTOM, size)
        };
        push_title(frame, t, (x, y), t.rotation.unwrap_or(0.0), w, texts);
    }
}

/// Queue an axis title, where its layout moves it from (`x`, `y`).
fn push_title(
    frame: &Frame,
    t: &AxisTitle,
    (x, y): (f64, f64),
    angle: f64,
    w: f64,
    texts: &mut Vec<Text>,
) {
    let size = f64::from(t.label.size());
    let (mut x, mut y) = (x, y);
    if let Some(l) = &t.layout {
        // From the box's corner to the text's start.
        let (dx, dy) = if angle < 0.0 {
            (affine(TITLE_TOP, size), y - (y - POINT_GAP))
        } else {
            (POINT_GAP, affine(TITLE_TOP, size))
        };
        (x, y) = moved(l, (x - dx, y - dy), (w, frame.h));
        (x, y) = (x + dx, y + dy);
    }
    texts.push(Text {
        label: t.label.clone(),
        x,
        y,
        angle,
    });
}

/// A data table's room left of its names: the outdent, the key and the
/// gaps around them.
fn table_key(t: &Table) -> f64 {
    let k = t.size / LABEL_SIZE;
    let key = if t.table.keys {
        (KEY_SIZE + KEY_GAP) * k
    } else {
        0.0
    };
    TOP_REACH + 4.04 + key + 2.67
}

/// The data table under the plot: a header of categories, then a row to
/// each series.
fn draw_table(
    painter: &mut Painter,
    frame: &Frame,
    t: &Table,
    r: Rect,
    fonts: &dyn TextHost,
    texts: &mut Vec<Text>,
) {
    let k = t.size / LABEL_SIZE;
    let line = LINE * t.size;
    let (head, row) = (line + 3.8, line + 3.37);
    let names = t.rows.iter().map(|r| label_width(&r.1, fonts));
    let left = r.x0 - names.fold(0.0, f64::max) - table_key(t) + TOP_REACH;
    let n = t.header.len().max(1);
    let column = (r.x1 - r.x0) / n as f64;
    let top = r.y1 + head;
    let bottom = top + row * t.rows.len() as f64;
    let mut paths = Vec::new();
    let mut line_to = |a: (f64, f64), b: (f64, f64)| paths.push(frame.poly(&[a, b], false));
    if t.table.outline {
        line_to((left, top), (left, bottom));
        line_to((left, bottom), (r.x1, bottom));
        line_to((r.x1, r.y1), (r.x1, bottom));
        line_to((r.x0, r.y1), (r.x0, top));
        line_to((left, top), (r.x0, top));
    }
    if t.table.horizontal {
        for i in 0..t.rows.len() {
            let y = top + row * i as f64;
            line_to((left, y), (r.x1, y));
        }
    }
    if t.table.vertical {
        for i in 0..n {
            let x = r.x0 + column * i as f64;
            line_to((x, r.y1), (x, bottom));
        }
    }
    if let Some(s) = &t.stroke {
        painter.paths(frame.place, paths, None, Some(s));
    }
    let mut center = |l: &Label, i: usize, y: f64| {
        let l = cut(l, column, fonts);
        texts.push(Text {
            x: r.x0 + column * (i as f64 + 0.5) - label_width(&l, fonts) / 2.0,
            y,
            angle: 0.0,
            label: l,
        });
    };
    for (i, l) in t.header.iter().enumerate() {
        center(l, i, r.y1 + 1.0618 * t.size);
    }
    let mut starts = Vec::new();
    for (j, (key, name, values)) in t.rows.iter().enumerate() {
        let y = top + row * j as f64;
        let mut x = left + 4.04;
        if t.table.keys {
            let size = KEY_SIZE * k;
            draw_key(painter, frame, key, (x, y + 0.73 * t.size), (size, size));
            x += (KEY_SIZE + KEY_GAP) * k;
        }
        starts.push((name.clone(), x, y + 1.0234 * t.size));
        for (i, v) in values.iter().enumerate() {
            center(v, i, y + 1.046 * t.size);
        }
    }
    texts.extend(starts.into_iter().map(|(label, x, y)| Text {
        label,
        x,
        y,
        angle: 0.0,
    }));
}

fn draw_bars(painter: &mut Painter, frame: &Frame, g: &Group, r: Rect, p: &PlotPrep) {
    for (series, look) in bars(g, r, p.plot).iter().zip(&p.looks) {
        let mut paths = Vec::new();
        let mut own = Vec::new();
        for b in series {
            let path = if g.categories_vertical {
                frame.rect(b.from, b.side.0, b.to, b.side.1)
            } else {
                frame.rect(b.side.0, b.from, b.side.1, b.to)
            };
            match look.points.iter().find(|p| p.0 == b.point) {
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

/// The top of each series' area and what lies under it.
#[allow(clippy::type_complexity)]
fn areas(g: &Group, r: Rect, plot: &Plot) -> Vec<(Vec<(f64, f64)>, Vec<(f64, f64)>)> {
    let zero = g.categories().crossing(g.values());
    let stacked = matches!(plot.grouping, Grouping::Stacked | Grouping::PercentStacked);
    let clamp = |(x, y): (f64, f64)| (x, y.clamp(r.y0, r.y1));
    let floor = |i: usize| g.point(r, (category_fraction(g.categories(), i), zero));
    let mut below: Option<Vec<(f64, f64)>> = None;
    let mut out = Vec::new();
    for pts in points(g, r, plot, Some("zero")) {
        let top: Vec<_> = pts
            .iter()
            .enumerate()
            .map(|(i, p)| clamp(p.unwrap_or_else(|| floor(i))))
            .collect();
        let under = match &below {
            Some(b) if stacked => b.clone(),
            _ => (0..top.len()).map(floor).collect(),
        };
        below = Some(top.clone());
        out.push((top, under));
    }
    out
}

fn draw_areas(painter: &mut Painter, frame: &Frame, g: &Group, r: Rect, p: &PlotPrep) {
    for ((top, under), look) in areas(g, r, p.plot).into_iter().zip(&p.looks) {
        if top.is_empty() {
            continue;
        }
        let mut poly = top;
        poly.extend(under.iter().rev());
        painter.paths(
            frame.place,
            vec![frame.poly(&poly, true)],
            look.fill.as_ref(),
            look.stroke.as_ref(),
        );
    }
}

/// A line through `pts`, or the curve Office smooths it to: cubics whose
/// tangent at each point follows its neighbours.
fn line_path(frame: &Frame, pts: &[(f64, f64)], smooth: bool) -> Vec<Cmd> {
    if !smooth || pts.len() < 3 {
        return frame.poly(pts, false);
    }
    let mut out = frame.poly(&pts[..1], false);
    let n = pts.len();
    for i in 0..n - 1 {
        let (p0, p3) = (pts[i], pts[i + 1]);
        // A sixth of the chord around an inner point; a third of the end
        // segment at an end.
        let chord = |a: (f64, f64), b: (f64, f64), by: f64| ((b.0 - a.0) / by, (b.1 - a.1) / by);
        let t0 = if i == 0 {
            chord(p0, p3, 3.0)
        } else {
            chord(pts[i - 1], p3, 6.0)
        };
        let t1 = if i + 2 == n {
            chord(p0, p3, 3.0)
        } else {
            chord(p0, pts[i + 2], 6.0)
        };
        let (x1, y1) = frame.pt(p0.0 + t0.0, p0.1 + t0.1);
        let (x2, y2) = frame.pt(p3.0 - t1.0, p3.1 - t1.1);
        let (x, y) = frame.pt(p3.0, p3.1);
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

fn draw_lines(
    painter: &mut Painter,
    frame: &Frame,
    g: &Group,
    r: Rect,
    p: &PlotPrep,
    blanks: Option<&str>,
) {
    let series = points(g, r, p.plot, blanks);
    for ((placed, look), s) in series.iter().zip(&p.looks).zip(&p.plot.series) {
        if let Some(stroke) = &look.stroke {
            let mut paths = Vec::new();
            let mut line = |run: Vec<(f64, f64)>| {
                if run.len() > 1 {
                    paths.push(line_path(frame, &run, s.smooth));
                }
            };
            if blanks == Some("span") {
                line(placed.iter().flatten().copied().collect());
            } else {
                for run in placed.split(|p| p.is_none()) {
                    line(run.iter().flatten().copied().collect());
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
    // From the highest point of each category down to the lowest, or to
    // the axis.
    let count = series.iter().map(Vec::len).max().unwrap_or(0);
    let floor = g.categories().crossing(g.values());
    for (stroke, drop) in [(&p.high_low, false), (&p.drop, true)] {
        let Some(stroke) = stroke else {
            continue;
        };
        let mut paths = Vec::new();
        for i in 0..count {
            let at = || series.iter().filter_map(|s| s.get(i).copied().flatten());
            let Some((x, _)) = at().next() else {
                continue;
            };
            let top = at().map(|p| p.1).fold(f64::INFINITY, f64::min);
            let bottom = if drop {
                along(&g.y, r.y1, r.y0)(floor)
            } else {
                at().map(|p| p.1).fold(f64::NEG_INFINITY, f64::max)
            };
            paths.push(frame.poly(&[(x, top), (x, bottom)], false));
        }
        painter.paths(frame.place, paths, None, Some(stroke));
    }
}

/// The largest bubble's diameter by the plot's shorter side (40 to 77 pt in
/// plots of 101 to 301 pt).
const BUBBLE: (f64, f64) = (7.16, 0.2308);

/// A bubble's centre and radius, None for a gap.
type Bubble = Option<((f64, f64), f64)>;

/// Each series' bubbles.
fn bubbles(g: &Group, r: Rect, plot: &Plot, (scale, by_width): (f64, bool)) -> Vec<Vec<Bubble>> {
    let sizes = plot.series.iter().flat_map(|s| s.sizes.numbers.iter());
    let most = sizes.flatten().map(|v| v.abs()).fold(0.0, f64::max);
    let side = (r.x1 - r.x0).min(r.y1 - r.y0);
    let widest = affine(BUBBLE, side) / 2.0 * scale / 100.0;
    points(g, r, plot, None)
        .into_iter()
        .zip(&plot.series)
        .map(|(pts, s)| {
            let place = |(i, p): (usize, Option<(f64, f64)>)| {
                let size = s.sizes.numbers.get(i).copied().flatten()?;
                let share = if most > 0.0 { size / most } else { 0.0 };
                if share <= 0.0 {
                    return None;
                }
                Some((p?, widest * if by_width { share } else { share.sqrt() }))
            };
            pts.into_iter().enumerate().map(place).collect()
        })
        .collect()
}

fn draw_bubbles(
    painter: &mut Painter,
    frame: &Frame,
    g: &Group,
    r: Rect,
    p: &PlotPrep,
    size: (f64, bool),
) {
    for (series, look) in bubbles(g, r, p.plot, size).iter().zip(&p.looks) {
        for (i, b) in series.iter().enumerate() {
            let Some(((x, y), radius)) = b else {
                continue;
            };
            let own = look.points.iter().find(|p| p.0 == i);
            let (fill, stroke) = own.map_or((&look.fill, &look.stroke), |p| (&p.1, &p.2));
            painter.paths(
                frame.place,
                vec![frame.circle(*x, *y, *radius)],
                fill.as_ref(),
                stroke.as_ref(),
            );
        }
    }
}

/// How far each point's error bars reach, by what `c:errValType` says.
fn error_amount(e: &ErrorBars, values: &[Option<f64>], i: usize, plus: bool) -> f64 {
    let own = |v: &Values| v.numbers.get(i).copied().flatten().unwrap_or(0.0);
    let known: Vec<f64> = values.iter().flatten().copied().collect();
    let n = known.len() as f64;
    let deviation = || {
        if n < 2.0 {
            return 0.0;
        }
        let mean = known.iter().sum::<f64>() / n;
        let squares: f64 = known.iter().map(|v| (v - mean).powi(2)).sum();
        (squares / (n - 1.0)).sqrt()
    };
    match e.kind.as_str() {
        "percentage" => values[i].unwrap_or(0.0).abs() * e.value / 100.0,
        "stdDev" => deviation() * e.value,
        "stdErr" => deviation() / n.max(1.0).sqrt(),
        "cust" if plus => own(&e.plus_values),
        "cust" => own(&e.minus_values),
        _ => e.value,
    }
}

fn draw_errors(
    painter: &mut Painter,
    frame: &Frame,
    g: &Group,
    r: Rect,
    p: &PlotPrep,
    blanks: Option<&str>,
) {
    if p.looks.iter().all(|l| l.errors.is_empty()) {
        return;
    }
    const CAP: f64 = 2.25;
    let placed = bars(g, r, p.plot);
    let lines = if placed.is_empty() {
        points(g, r, p.plot, blanks)
    } else {
        Vec::new()
    };
    for (si, (s, look)) in p.plot.series.iter().zip(&p.looks).enumerate() {
        for (e, stroke) in &look.errors {
            let xs: Vec<Option<f64>> = (0..s.values.len()).map(|i| Some(scatter_x(s, i))).collect();
            let (values, axis, upright) = if e.along_x {
                (&xs, &g.x, false)
            } else {
                (&s.values.numbers, g.values(), !g.categories_vertical)
            };
            let AxisScale::Value(scale) = &axis.scale else {
                continue;
            };
            let (from, to) = if upright { (r.y1, r.y0) } else { (r.x0, r.x1) };
            let pos = along(axis, from, to);
            let mut paths = Vec::new();
            for (i, v) in values.iter().enumerate() {
                let Some(v) = v else {
                    continue;
                };
                let across = match placed.get(si) {
                    Some(series) => series.iter().find(|b| b.point == i).map(Bar::middle),
                    None => lines
                        .get(si)
                        .and_then(|l| l.get(i).copied().flatten())
                        .map(|(x, y)| if upright { x } else { y }),
                };
                let Some(across) = across else {
                    continue;
                };
                for (shown, sign) in [(e.minus, -1.0), (e.plus, 1.0)] {
                    let by = error_amount(e, values, i, sign > 0.0);
                    if !shown || !by.is_finite() {
                        continue;
                    }
                    let at = |v: f64| pos(value_fraction(scale, v).clamp(0.0, 1.0));
                    let (a, b) = (at(*v), at(v + sign * by));
                    let line = |p: (f64, f64), q: (f64, f64)| {
                        let turn = |(u, v): (f64, f64)| if upright { (u, v) } else { (v, u) };
                        frame.poly(&[turn(p), turn(q)], false)
                    };
                    paths.push(line((across, a), (across, b)));
                    if !e.no_cap {
                        paths.push(line((across - CAP, b), (across + CAP, b)));
                    }
                }
            }
            painter.paths(frame.place, paths, None, stroke.as_ref());
        }
    }
}

/// The least-squares fit of a trend line: its value at x.
fn fit(t: &Trendline, xy: &[(f64, f64)]) -> Option<Box<dyn Fn(f64) -> f64>> {
    let kind = t.kind.as_str();
    let (log_x, log_y) = (
        matches!(kind, "log" | "power"),
        matches!(kind, "exp" | "power"),
    );
    let data: Vec<(f64, f64)> = xy
        .iter()
        .filter(|(x, y)| !(log_x && *x <= 0.0 || log_y && *y <= 0.0))
        .map(|&(x, y)| {
            (
                if log_x { x.ln() } else { x },
                if log_y { y.ln() } else { y },
            )
        })
        .collect();
    let order = if kind == "poly" { t.order } else { 1 };
    if data.len() <= order.min(1) || data.len() < 2 {
        return None;
    }
    // Centred and scaled, so high powers stay well conditioned.
    let n = data.len() as f64;
    let mean = data.iter().map(|p| p.0).sum::<f64>() / n;
    let spread = data.iter().map(|p| (p.0 - mean).abs()).fold(0.0, f64::max);
    if spread <= 0.0 || !spread.is_finite() {
        return None;
    }
    let order = order.min(data.len() - 1);
    let intercept = t
        .intercept
        .filter(|v| !log_y || *v > 0.0)
        .map(|v| if log_y { v.ln() } else { v })
        .filter(|_| !log_x);
    let size = order + 1;
    let mut m = vec![vec![0.0; size + 1]; size];
    let powers = |x: f64| -> Vec<f64> {
        let u = (x - mean) / spread;
        (0..size).map(|k| u.powi(k as i32)).collect()
    };
    let mut add = |x: f64, y: f64, weight: f64| {
        let p = powers(x);
        for i in 0..size {
            for j in 0..size {
                m[i][j] += weight * p[i] * p[j];
            }
            m[i][size] += weight * p[i] * y;
        }
    };
    for &(x, y) in &data {
        add(x, y, 1.0);
    }
    // A fixed intercept is a point that outweighs the rest.
    if let Some(y) = intercept {
        add(0.0, y, 1e9);
    }
    for i in 0..size {
        let pivot = (i..size).max_by(|&a, &b| m[a][i].abs().total_cmp(&m[b][i].abs()))?;
        m.swap(i, pivot);
        if m[i][i].abs() < 1e-12 {
            return None;
        }
        for j in 0..size {
            if j != i {
                let f = m[j][i] / m[i][i];
                let row = m[i].clone();
                for (v, p) in m[j].iter_mut().zip(row) {
                    *v -= f * p;
                }
            }
        }
    }
    let c: Vec<f64> = (0..size).map(|i| m[i][size] / m[i][i]).collect();
    Some(Box::new(move |x| {
        let x = if log_x { x.max(1e-300).ln() } else { x };
        let u = (x - mean) / spread;
        let y = c.iter().rev().fold(0.0, |acc, k| acc * u + k);
        if log_y { y.exp() } else { y }
    }))
}

fn draw_trends(painter: &mut Painter, frame: &Frame, g: &Group, r: Rect, p: &PlotPrep) {
    const STEPS: usize = 64;
    if p.looks.iter().all(|l| l.trends.is_empty()) {
        return;
    }
    let placed = bars(g, r, p.plot);
    let AxisScale::Value(scale) = &g.values().scale else {
        return;
    };
    for (si, (s, look)) in p.plot.series.iter().zip(&p.looks).enumerate() {
        // Categories count from 1; a scatter chart has its own x.
        let x = |i: usize| match g.x.scale {
            AxisScale::Value(_) if !g.categories_vertical => scatter_x(s, i),
            _ => (i + 1) as f64,
        };
        let across = |x: f64| match &g.categories().scale {
            AxisScale::Value(s) => value_fraction(s, x),
            AxisScale::Category { count, mid: true } => (x - 1.0) / (*count).max(2) as f64,
            AxisScale::Category { count, .. } => (x - 0.5) / (*count).max(1) as f64,
        };
        let numbers = s.values.numbers.iter().enumerate();
        let xy: Vec<(f64, f64)> = numbers.filter_map(|(i, v)| Some((x(i), (*v)?))).collect();
        let place = |x: f64, y: f64| g.point(r, (across(x), value_fraction(scale, y)));
        for t in &look.trends {
            let pts: Vec<(f64, f64)> = if t.line.kind == "movingAvg" {
                let windows = xy.windows(t.line.period);
                windows
                    .map(|w| {
                        let mean = w.iter().map(|p| p.1).sum::<f64>() / w.len() as f64;
                        let last = w[w.len() - 1].0;
                        let mut at = place(last, mean);
                        // Over the bars, their middle, not the category's.
                        let bar = placed.get(si);
                        let bar = bar.and_then(|b| b.iter().find(|b| x(b.point) == last));
                        if let Some(b) = bar {
                            if g.categories_vertical {
                                at.1 = b.middle();
                            } else {
                                at.0 = b.middle();
                            }
                        }
                        at
                    })
                    .collect()
            } else {
                let (Some(f), Some(first), Some(last)) = (fit(t.line, &xy), xy.first(), xy.last())
                else {
                    continue;
                };
                let (a, b) = (
                    first.0.min(last.0) - t.line.backward,
                    first.0.max(last.0) + t.line.forward,
                );
                let steps = if t.line.kind == "linear" { 1 } else { STEPS };
                (0..=steps)
                    .map(|i| a + (b - a) * i as f64 / steps as f64)
                    .map(|x| place(x, f(x)))
                    .filter(|(x, y)| x.is_finite() && y.is_finite())
                    .map(|(x, y)| (x.clamp(r.x0, r.x1), y.clamp(r.y0, r.y1)))
                    .collect()
            };
            if pts.len() > 1 {
                painter.paths(
                    frame.place,
                    vec![frame.poly(&pts, false)],
                    None,
                    t.stroke.as_ref(),
                );
            }
        }
    }
}

/// The data labels of a plot against axes.
fn draw_point_labels(
    painter: &mut Painter,
    frame: &Frame,
    (g, r): (&Group, Rect),
    p: &PlotPrep,
    blanks: Option<&str>,
    host: (f64, &dyn TextHost),
    texts: &mut Vec<Text>,
) {
    if p.looks.iter().all(|l| l.labels.is_empty()) {
        return;
    }
    let label = |look: &'_ SeriesLook, i: usize| look.labels.get(i).cloned().flatten();
    let place = |half: (f64, f64), at: (f64, f64), reach: f64, side: &str| {
        let (dx, dy) = (half.0 + POINT_GAP + reach, half.1 + POINT_GAP + reach);
        match side {
            "ctr" => at,
            "l" => (at.0 - dx, at.1),
            "t" => (at.0, at.1 - dy),
            "b" => (at.0, at.1 + dy),
            _ => (at.0 + dx, at.1),
        }
    };
    match p.plot.kind {
        PlotKind::Bar { .. } => {
            let stacked =
                p.plot.grouping != Grouping::Clustered && p.plot.grouping != Grouping::Standard;
            for (series, look) in bars(g, r, p.plot).iter().zip(&p.looks) {
                for b in series {
                    let Some(l) = label(look, b.point) else {
                        continue;
                    };
                    let half = Block::of(&l, host.1).half;
                    // Up and right are away from the base, but for a bar
                    // under it.
                    let away = if b.from == b.to {
                        if b.value < 0.0 { 1.0 } else { -1.0 }
                    } else {
                        (b.to - b.from).signum()
                    };
                    let away = if g.categories_vertical && b.from == b.to {
                        -away
                    } else {
                        away
                    };
                    let reach = POINT_GAP
                        + if g.categories_vertical {
                            half.0
                        } else {
                            half.1
                        };
                    let default = if stacked { "ctr" } else { "outEnd" };
                    let along = match l.position.as_deref().unwrap_or(default) {
                        "ctr" => (b.from + b.to) / 2.0,
                        "inEnd" => b.to - away * reach,
                        "inBase" => b.from + away * reach,
                        _ => b.to + away * reach,
                    };
                    let at = if g.categories_vertical {
                        (along, b.middle())
                    } else {
                        (b.middle(), along)
                    };
                    put_label(painter, frame, &l, at, host, texts);
                }
            }
        }
        PlotKind::Area => {
            for ((top, under), look) in areas(g, r, p.plot).iter().zip(&p.looks) {
                for (i, (t, u)) in top.iter().zip(under).enumerate() {
                    if let Some(l) = label(look, i) {
                        let at = (t.0, (t.1 + u.1) / 2.0);
                        put_label(painter, frame, &l, at, host, texts);
                    }
                }
            }
        }
        PlotKind::Bubble { scale, by_width } => {
            let placed = bubbles(g, r, p.plot, (scale, by_width));
            for (series, look) in placed.iter().zip(&p.looks) {
                for (i, b) in series.iter().enumerate() {
                    if let (Some(l), Some((at, radius))) = (label(look, i), b) {
                        let half = Block::of(&l, host.1).half;
                        let side = l.position.as_deref().unwrap_or("r");
                        let at = place(half, *at, *radius, side);
                        put_label(painter, frame, &l, at, host, texts);
                    }
                }
            }
        }
        _ => {
            let placed = points(g, r, p.plot, blanks);
            for (series, look) in placed.iter().zip(&p.looks) {
                let marker = look.marker.as_ref();
                let reach = marker.map_or(MARKER_REACH, |m| m.size / 2.0);
                for (i, at) in series.iter().enumerate() {
                    if let (Some(l), Some(at)) = (label(look, i), at) {
                        let half = Block::of(&l, host.1).half;
                        let side = l.position.as_deref().unwrap_or("r");
                        let at = place(half, *at, reach, side);
                        put_label(painter, frame, &l, at, host, texts);
                    }
                }
            }
        }
    }
}

/// A radar: each category a spoke from the middle, the first upwards, the
/// value axis' ticks rings through them.
fn draw_radar(
    painter: &mut Painter,
    frame: &Frame,
    g: &mut Group,
    room: Rect,
    fonts: &dyn TextHost,
    texts: &mut Vec<Text>,
) {
    /// From a vertex to its label, along the spoke.
    const AWAY: f64 = 3.7;
    let AxisScale::Category { count: n, .. } = g.x.scale else {
        return;
    };
    if n < 1 {
        return;
    }
    let spoke = |i: usize| {
        let (sin, cos) = (std::f64::consts::TAU * i as f64 / n as f64).sin_cos();
        (sin, -cos)
    };
    let size = g.x.size;
    let k = size / LABEL_SIZE;
    let shown = !g.x.labels.is_empty();
    let half = (room.x1 - room.x0) / 2.0;
    let mut radius = (room.y1 - room.y0) / 2.0 - if shown { 13.1 * k } else { 0.0 };
    // The labels at the sides stay in the margin.
    for (i, l) in g.x.labels.iter().enumerate() {
        let sin = spoke(i).0.abs();
        if sin > 0.2 {
            let left = half + LABEL_OUTDENT - AWAY - label_width(l, fonts);
            radius = radius.min(left / sin);
        }
    }
    if radius <= 0.0 {
        return;
    }
    let line = LINE * g.y.size;
    rescale(&mut g.y, radius, &|_| line);
    let AxisScale::Value(scale) = &g.y.scale else {
        return;
    };
    let center = (room.x0 + half, (room.y0 + room.y1) / 2.0);
    let at = |i: usize, f: f64| {
        let (dx, dy) = spoke(i);
        (center.0 + radius * f * dx, center.1 + radius * f * dy)
    };
    if let Some(stroke) = &g.y.gridlines {
        let rings = scale.ticks.iter().map(|v| value_fraction(scale, *v));
        let rings = rings.filter(|f| *f > 1e-9);
        let paths = rings
            .map(|f| frame.poly(&(0..n).map(|i| at(i, f)).collect::<Vec<_>>(), true))
            .collect();
        painter.paths(frame.place, paths, None, Some(stroke));
    }
    if let Some(stroke) = &g.y.line {
        let spokes = (0..n).map(|i| frame.poly(&[center, at(i, 1.0)], false));
        painter.paths(frame.place, spokes.collect(), None, Some(stroke));
    }
    for p in &g.plots {
        for (s, look) in p.plot.series.iter().zip(&p.looks) {
            let numbers = s.values.numbers.iter().take(n).enumerate();
            let placed: Vec<(f64, f64)> = numbers
                .filter_map(|(i, v)| Some(at(i, value_fraction(scale, (*v)?).clamp(0.0, 1.0))))
                .collect();
            if placed.len() > 1 {
                painter.paths(
                    frame.place,
                    vec![frame.poly(&placed, true)],
                    look.fill.as_ref(),
                    look.stroke.as_ref(),
                );
            }
            if let Some(m) = &look.marker {
                for (x, y) in &placed {
                    draw_marker(painter, frame, m, *x, *y);
                }
            }
        }
    }
    for (l, v) in g.y.labels.iter().zip(&scale.ticks) {
        let ky = g.y.size / LABEL_SIZE;
        texts.push(Text {
            label: l.clone(),
            x: center.0 - 12.1 * ky - label_width(l, fonts),
            y: at(0, value_fraction(scale, *v)).1 + BASELINE * g.y.size,
            angle: 0.0,
        });
    }
    for (i, l) in g.x.labels.iter().enumerate() {
        let (dx, dy) = spoke(i);
        let (x, y) = at(i, 1.0 + AWAY / radius);
        let lw = label_width(l, fonts);
        let (x, y) = if dx.abs() < 1e-6 {
            let y = y + if dy < 0.0 { -4.45 * k } else { 0.952 * size };
            (x - lw / 2.0, y)
        } else if dx > 0.0 {
            (x, y + LINE_CENTER * k)
        } else {
            (x - lw, y + LINE_CENTER * k)
        };
        texts.push(Text {
            label: l.clone(),
            x,
            y,
            angle: 0.0,
        });
    }
}

/// A pie, or a doughnut's rings: the series split the band between the
/// hole and the edge evenly, the first innermost (probe-charts, xlsx).
fn draw_pie(
    painter: &mut Painter,
    frame: &Frame,
    pie: &Pie,
    (cx, cy): (f64, f64),
    r: f64,
    host: (f64, &dyn TextHost),
    texts: &mut Vec<Text>,
) {
    if r <= 0.0 {
        return;
    }
    let (first, hole) = match pie.plot.kind {
        PlotKind::Pie { first_slice } => (first_slice, 0.0),
        PlotKind::Doughnut { first_slice, hole } => (first_slice, hole / 100.0),
        _ => (0.0, 0.0),
    };
    let n = pie.rings.len().max(1) as f64;
    let bounds = |k: usize| {
        (
            r * (hole + (1.0 - hole) * k as f64 / n),
            r * (hole + (1.0 - hole) * (k + 1) as f64 / n),
        )
    };
    for (k, ring) in pie.rings.iter().enumerate() {
        draw_ring(painter, frame, ring, (cx, cy), bounds(k), first);
    }
    for (k, (ring, labels)) in pie.rings.iter().zip(&pie.labels).enumerate() {
        let (inner, outer) = bounds(k);
        let total: f64 = ring.iter().map(|s| s.0).sum();
        let mut from = first;
        for (i, (v, ..)) in ring.iter().enumerate() {
            let sweep = if total > 0.0 { 360.0 * v / total } else { 0.0 };
            let (sin, cos) = (from + sweep / 2.0).to_radians().sin_cos();
            from += sweep;
            let Some(l) = labels.get(i).and_then(Option::as_ref) else {
                continue;
            };
            let dir = (sin, -cos);
            let block = Block::of(l, host.1);
            let exit = block.exit(dir);
            let inside = outer - exit - 3.3;
            let outside = 1.05 * outer + exit;
            let distance = match l.position.as_deref() {
                _ if inner > 0.0 => (inner + outer) / 2.0,
                Some("ctr") => outer / 2.0,
                Some("inEnd") => inside,
                Some("outEnd") => outside,
                // The best fit: inside its slice when that holds it.
                _ => {
                    let across = block.half.0 * cos.abs() + block.half.1 * sin.abs();
                    let half = (sweep / 2.0).min(89.0).to_radians().tan();
                    if across <= inside * half {
                        inside
                    } else {
                        outside
                    }
                }
            };
            let at = (cx + dir.0 * distance, cy + dir.1 * distance);
            put_label(painter, frame, l, at, host, texts);
        }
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
