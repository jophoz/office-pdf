//! The icons of conditional icon sets, drawn as vectors of our own in a
//! 24-unit box (y down), with the fill and outline colours Excel prints
//! (`xlsx/probe-icon-sets`, docs/MEASUREMENTS.md "Conjuntos de ícones").
//! Excel prints its own bitmaps; the shapes here only follow what each
//! icon shows.

use pdf_out::canvas::Content;
use pdf_writer::types::{LineCapStyle, LineJoinStyle};

type Rgb = [u8; 3];

/// A fill and its outline.
#[derive(Clone, Copy)]
struct Ink(Rgb, Rgb);

const RED: Ink = Ink([0xD6, 0x55, 0x32], [0x9D, 0x37, 0x1B]);
const YELLOW: Ink = Ink([0xEA, 0xC2, 0x82], [0xA4, 0x80, 0x2B]);
const GREEN: Ink = Ink([0x68, 0xA4, 0x90], [0x32, 0x6F, 0x5B]);
const GRAY: Ink = Ink([0x80, 0x80, 0x80], [0x64, 0x62, 0x62]);
const BLACK: Ink = Ink([0x50, 0x50, 0x50], [0x2F, 0x2F, 0x2F]);
const SILVER: Ink = Ink([0xB1, 0xB1, 0xB1], [0x71, 0x71, 0x71]);
const PINK: Ink = Ink([0xED, 0xB2, 0xA3], [0xAF, 0x81, 0x74]);
const BRICK: Ink = Ink([0xD8, 0x63, 0x44], [0x9D, 0x37, 0x1B]);
const BLUE: Ink = Ink([0x4A, 0x7D, 0xB1], [0x33, 0x5F, 0x8C]);
const EMPTY: Ink = Ink([0xB3, 0xB3, 0xB3], [0x72, 0x72, 0x72]);
const WHITE: Ink = Ink([0xFF, 0xFF, 0xFF], [0x71, 0x71, 0x71]);
const PALE_YELLOW: Ink = Ink([0xED, 0xC8, 0x7E], [0xA4, 0x80, 0x2B]);
const PALE_GREEN: Ink = Ink([0x76, 0xA7, 0x97], [0x31, 0x6E, 0x5A]);
const POLE: Rgb = [0x72, 0x72, 0x72];
/// What a diagonal arrow spans, outline aside.
const DIAGONAL_SPAN: f32 = 16.8;
const RIM: Ink = Ink([0x50, 0x50, 0x50], [0x30, 0x30, 0x30]);

/// What one icon shows.
#[derive(Clone, Copy)]
enum Shape {
    /// An arrow turned clockwise from up, in eighths of a turn.
    Arrow(u8, Ink),
    Flag(Ink),
    Circle(Ink),
    /// A traffic light in its dark box.
    Rimmed(Ink),
    Diamond(Ink),
    Warning(Ink),
    /// A cross, an exclamation mark or a tick in a circle.
    CircledCross,
    CircledMark,
    CircledTick,
    Cross,
    Mark,
    Tick,
    /// Signal bars, this many of four lit.
    Bars(u8),
    /// A circle this many quarters dark.
    Quarters(u8),
    /// A star empty, half or full (0, 1, 2).
    Star(u8),
    TriangleDown,
    Dash,
    TriangleUp,
    /// Four boxes, this many lit.
    Boxes(u8),
}

/// The icon `index` (lowest values first) of the set Excel names `set`.
fn shape(set: &str, index: u32) -> Option<Shape> {
    use Shape::*;
    let i = index as usize;
    let pick = |shapes: &[Shape]| shapes.get(i).copied();
    match set {
        "3Arrows" => pick(&[Arrow(4, RED), Arrow(2, YELLOW), Arrow(0, GREEN)]),
        "3ArrowsGray" => pick(&[Arrow(4, GRAY), Arrow(2, GRAY), Arrow(0, GRAY)]),
        "3Flags" => pick(&[Flag(RED), Flag(YELLOW), Flag(GREEN)]),
        "3TrafficLights1" => pick(&[Circle(RED), Circle(YELLOW), Circle(GREEN)]),
        "3TrafficLights2" => pick(&[Rimmed(RED), Rimmed(YELLOW), Rimmed(GREEN)]),
        "3Signs" => pick(&[Diamond(RED), Warning(YELLOW), Circle(GREEN)]),
        "3Symbols" => pick(&[CircledCross, CircledMark, CircledTick]),
        "3Symbols2" => pick(&[Cross, Mark, Tick]),
        "4Arrows" => pick(&[
            Arrow(4, RED),
            Arrow(3, YELLOW),
            Arrow(1, YELLOW),
            Arrow(0, GREEN),
        ]),
        "4ArrowsGray" => pick(&[
            Arrow(4, GRAY),
            Arrow(3, GRAY),
            Arrow(1, GRAY),
            Arrow(0, GRAY),
        ]),
        "4RedToBlack" => pick(&[Circle(BLACK), Circle(SILVER), Circle(PINK), Circle(BRICK)]),
        "4Rating" => pick(&[Bars(1), Bars(2), Bars(3), Bars(4)]),
        "4TrafficLights" => pick(&[Circle(BLACK), Circle(RED), Circle(YELLOW), Circle(GREEN)]),
        "5Arrows" => pick(&[
            Arrow(4, RED),
            Arrow(3, YELLOW),
            Arrow(2, YELLOW),
            Arrow(1, YELLOW),
            Arrow(0, GREEN),
        ]),
        "5ArrowsGray" => pick(&[
            Arrow(4, GRAY),
            Arrow(3, GRAY),
            Arrow(2, GRAY),
            Arrow(1, GRAY),
            Arrow(0, GRAY),
        ]),
        "5Rating" => pick(&[Bars(0), Bars(1), Bars(2), Bars(3), Bars(4)]),
        "5Quarters" => pick(&[
            Quarters(0),
            Quarters(1),
            Quarters(2),
            Quarters(3),
            Quarters(4),
        ]),
        "3Stars" => pick(&[Star(0), Star(1), Star(2)]),
        "3Triangles" => pick(&[TriangleDown, Dash, TriangleUp]),
        "5Boxes" => pick(&[Boxes(0), Boxes(1), Boxes(2), Boxes(3), Boxes(4)]),
        _ => None,
    }
}

/// Whether the set has such an icon (`NoIcons` and unknown names do not).
pub fn exists(set: &str, index: u32) -> bool {
    shape(set, index).is_some()
}

/// Draw the icon with its top-left corner at (`x`, `y`), `size` wide and
/// high, in a space whose y grows downward.
pub fn draw(content: &mut Content, set: &str, index: u32, x: f32, y: f32, size: f32) {
    let Some(shape) = shape(set, index) else {
        return;
    };
    content.save_state();
    let k = size / 24.0;
    content.transform([k, 0.0, 0.0, k, x, y]);
    content.set_line_join(LineJoinStyle::MiterJoin);
    content.set_line_width(1.0);
    draw_shape(content, shape);
    content.restore_state();
}

fn fill(content: &mut Content, c: Rgb) {
    let [r, g, b] = c.map(|v| f32::from(v) / 255.0);
    content.set_fill_rgb(r, g, b);
}

fn stroke(content: &mut Content, c: Rgb) {
    let [r, g, b] = c.map(|v| f32::from(v) / 255.0);
    content.set_stroke_rgb(r, g, b);
}

fn polygon(content: &mut Content, points: &[(f32, f32)]) {
    if let Some(&(x, y)) = points.first() {
        content.move_to(x, y);
        for &(x, y) in &points[1..] {
            content.line_to(x, y);
        }
        content.close_path();
    }
}

/// A filled shape with its outline.
fn inked(content: &mut Content, ink: Ink, path: impl FnOnce(&mut Content)) {
    fill(content, ink.0);
    stroke(content, ink.1);
    path(content);
    content.fill_nonzero_and_stroke();
}

fn circle(content: &mut Content, cx: f32, cy: f32, r: f32) {
    // Four cubic arcs.
    let k = 0.552_284_8 * r;
    content.move_to(cx + r, cy);
    content.cubic_to(cx + r, cy + k, cx + k, cy + r, cx, cy + r);
    content.cubic_to(cx - k, cy + r, cx - r, cy + k, cx - r, cy);
    content.cubic_to(cx - r, cy - k, cx - k, cy - r, cx, cy - r);
    content.cubic_to(cx + k, cy - r, cx + r, cy - k, cx + r, cy);
    content.close_path();
}

/// A thick line or polyline with an outline: the outline's stroke, then
/// the fill's narrower one over it.
fn thick(content: &mut Content, ink: Ink, width: f32, lines: &[&[(f32, f32)]]) {
    for (color, w) in [(ink.1, width + 2.0), (ink.0, width)] {
        stroke(content, color);
        content.set_line_width(w);
        for line in lines {
            if let Some(&(x, y)) = line.first() {
                content.move_to(x, y);
                for &(x, y) in &line[1..] {
                    content.line_to(x, y);
                }
            }
        }
        content.stroke();
    }
    content.set_line_width(1.0);
}

/// White strokes over a circled symbol.
fn white_strokes(content: &mut Content, width: f32, lines: &[&[(f32, f32)]]) {
    stroke(content, [255, 255, 255]);
    content.set_line_width(width);
    for line in lines {
        if let Some(&(x, y)) = line.first() {
            content.move_to(x, y);
            for &(x, y) in &line[1..] {
                content.line_to(x, y);
            }
        }
    }
    content.stroke();
    content.set_line_width(1.0);
}

fn star(content: &mut Content) {
    let (cx, cy) = (12.0f32, 12.8f32);
    let mut points = Vec::with_capacity(10);
    for k in 0..10 {
        let r = if k % 2 == 0 { 11.0 } else { 4.5 };
        let a = std::f32::consts::PI * (k as f32) / 5.0;
        points.push((cx + r * a.sin(), cy - r * a.cos()));
    }
    polygon(content, &points);
}

fn draw_shape(content: &mut Content, shape: Shape) {
    match shape {
        Shape::Arrow(eighths, ink) => {
            // Up, with swept-back wings. Every point is within 12 of the
            // centre, so any turn stays inside the box.
            let up = [
                (12.0, 1.5),
                (20.5, 10.0),
                (20.5, 15.5),
                (15.5, 10.5),
                (15.5, 22.5),
                (8.5, 22.5),
                (8.5, 10.5),
                (3.5, 15.5),
                (3.5, 10.0),
            ];
            let angle = std::f32::consts::FRAC_PI_4 * f32::from(eighths);
            let (sin, cos) = angle.sin_cos();
            let mut turned: Vec<(f32, f32)> = up
                .iter()
                .map(|&(x, y)| {
                    let (dx, dy) = (x - 12.0, y - 12.0);
                    (12.0 + dx * cos - dy * sin, 12.0 + dx * sin + dy * cos)
                })
                .collect();
            if eighths % 2 == 1 {
                // A diagonal one fills a centred square of its own.
                let (mut lo, mut hi) = ((f32::MAX, f32::MAX), (f32::MIN, f32::MIN));
                for &(x, y) in &turned {
                    lo = (lo.0.min(x), lo.1.min(y));
                    hi = (hi.0.max(x), hi.1.max(y));
                }
                let k = DIAGONAL_SPAN / (hi.0 - lo.0).max(hi.1 - lo.1);
                let mid = ((lo.0 + hi.0) / 2.0, (lo.1 + hi.1) / 2.0);
                for p in &mut turned {
                    *p = (12.0 + (p.0 - mid.0) * k, 12.0 + (p.1 - mid.1) * k);
                }
            }
            inked(content, ink, |c| polygon(c, &turned));
        }
        Shape::Flag(ink) => {
            fill(content, POLE);
            content.rect(5.0, 1.0, 1.6, 22.0);
            content.fill_nonzero();
            inked(content, ink, |c| {
                polygon(c, &[(7.5, 2.0), (20.5, 8.5), (7.5, 15.0)])
            });
        }
        Shape::Circle(ink) => inked(content, ink, |c| circle(c, 12.0, 12.0, 10.5)),
        Shape::Rimmed(ink) => {
            inked(content, RIM, |c| {
                c.rect(1.5, 1.5, 21.0, 21.0);
            });
            inked(content, ink, |c| circle(c, 12.0, 12.0, 6.5));
        }
        Shape::Diamond(ink) => inked(content, ink, |c| {
            polygon(c, &[(12.0, 1.5), (22.5, 12.0), (12.0, 22.5), (1.5, 12.0)])
        }),
        Shape::Warning(ink) => inked(content, ink, |c| {
            polygon(c, &[(12.0, 2.5), (22.5, 20.5), (1.5, 20.5)])
        }),
        Shape::CircledCross => {
            inked(content, RED, |c| circle(c, 12.0, 12.0, 10.5));
            white_strokes(
                content,
                3.0,
                &[&[(7.5, 7.5), (16.5, 16.5)], &[(16.5, 7.5), (7.5, 16.5)]],
            );
        }
        Shape::CircledMark => {
            inked(content, YELLOW, |c| circle(c, 12.0, 12.0, 10.5));
            white_strokes(content, 3.2, &[&[(12.0, 5.0), (12.0, 13.5)]]);
            fill(content, [255, 255, 255]);
            circle(content, 12.0, 17.8, 1.9);
            content.fill_nonzero();
        }
        Shape::CircledTick => {
            inked(content, GREEN, |c| circle(c, 12.0, 12.0, 10.5));
            content.set_line_cap(LineCapStyle::RoundCap);
            white_strokes(content, 3.0, &[&[(6.5, 12.5), (10.5, 16.5), (17.5, 8.0)]]);
        }
        Shape::Cross => thick(
            content,
            BRICK,
            4.5,
            &[&[(3.5, 3.5), (20.5, 20.5)], &[(20.5, 3.5), (3.5, 20.5)]],
        ),
        Shape::Mark => {
            content.set_line_cap(LineCapStyle::RoundCap);
            thick(content, PALE_YELLOW, 4.5, &[&[(12.0, 4.5), (12.0, 14.0)]]);
            inked(content, PALE_YELLOW, |c| circle(c, 12.0, 20.0, 2.5));
        }
        Shape::Tick => {
            content.set_line_cap(LineCapStyle::RoundCap);
            thick(
                content,
                PALE_GREEN,
                4.0,
                &[&[(3.5, 13.0), (9.0, 18.5), (20.5, 5.5)]],
            );
        }
        Shape::Bars(lit) => {
            for i in 0..4u8 {
                let height = 6.0 + 5.0 * f32::from(i);
                let ink = if i < lit { BLUE } else { EMPTY };
                let x0 = 1.5 + 5.0 * f32::from(i);
                inked(content, ink, |c| {
                    c.rect(x0, 22.5 - height, 5.0, height);
                });
            }
        }
        Shape::Quarters(dark) => {
            if dark >= 4 {
                inked(content, BLACK, |c| circle(c, 12.0, 12.0, 10.5));
                return;
            }
            inked(content, Ink([255, 255, 255], BLACK.0), |c| {
                circle(c, 12.0, 12.0, 10.5)
            });
            if dark > 0 {
                // A sector clockwise from twelve o'clock.
                fill(content, BLACK.0);
                content.move_to(12.0, 12.0);
                content.line_to(12.0, 1.5);
                let steps = u32::from(dark) * 8;
                for s in 1..=steps {
                    let a = std::f32::consts::FRAC_PI_2 * (s as f32) / 8.0;
                    content.line_to(12.0 + 10.5 * a.sin(), 12.0 - 10.5 * a.cos());
                }
                content.close_path();
                content.fill_nonzero();
            }
        }
        Shape::Star(level) => {
            // Rounded corners keep the points' outline from spiking.
            content.set_line_join(LineJoinStyle::RoundJoin);
            match level {
                0 => inked(content, WHITE, star),
                1 => {
                    inked(content, WHITE, star);
                    content.save_state();
                    content.rect(0.0, 0.0, 12.0, 24.0);
                    content.clip_nonzero();
                    content.end_path();
                    inked(content, YELLOW, star);
                    content.restore_state();
                }
                _ => inked(content, YELLOW, star),
            }
        }
        Shape::TriangleDown => inked(content, RED, |c| {
            polygon(c, &[(1.5, 5.5), (22.5, 5.5), (12.0, 17.5)])
        }),
        Shape::Dash => inked(content, PALE_YELLOW, |c| {
            c.rect(1.5, 8.7, 21.0, 6.6);
        }),
        Shape::TriangleUp => inked(content, GREEN, |c| {
            polygon(c, &[(12.0, 6.5), (22.5, 18.5), (1.5, 18.5)])
        }),
        Shape::Boxes(lit) => {
            // Lit from the bottom left: bottom row, then the top left.
            let order = [(1.0, 12.5), (12.5, 12.5), (1.0, 1.0), (12.5, 1.0)];
            for (k, &(x0, y0)) in order.iter().enumerate() {
                let ink = if (k as u8) < lit { BLUE } else { EMPTY };
                inked(content, ink, |c| {
                    c.rect(x0, y0, 10.5, 10.5);
                });
            }
        }
    }
}
