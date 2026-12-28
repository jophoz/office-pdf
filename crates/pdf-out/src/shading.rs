//! Axial gradients as shading patterns. Written here; the stitching of
//! exponential functions follows docxide-pdf `src/pdf/assembly.rs`.
//!
//! A pattern lives in the page's default space, not under the current
//! transformation, so the caller passes the matrix that maps the gradient's
//! own space (where `coords` are given) to the page: usually the shape's
//! transformation at the moment it is filled.

use pdf_writer::types::FunctionShadingType;
use pdf_writer::{Pdf, Ref};

/// How the colour varies from the start of the axis (0) to its end (1).
#[derive(Clone, Debug, PartialEq)]
pub enum GradientFunction {
    /// Stops at increasing offsets in `[0, 1]`, sRGB components in `[0, 1]`,
    /// interpolated linearly between neighbours; the ends hold the first and
    /// last colour.
    Stops(Vec<(f32, [f32; 3])>),
    /// Evenly spaced RGB samples from 0 to 1 (at least two), for curves the
    /// stops cannot express.
    Samples(Vec<[u8; 3]>),
}

#[derive(Clone, Debug, PartialEq)]
pub struct AxialGradient {
    /// `[x0, y0, x1, y1]`, in the gradient's space.
    pub coords: [f32; 4],
    /// The gradient's space to the page's default space.
    pub matrix: [f32; 6],
    pub function: GradientFunction,
}

/// Write `gradient` as a shading pattern (`/PatternType 2`), extended past
/// both ends of the axis, and return its reference. None without colours.
pub fn write_axial_pattern(
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    gradient: &AxialGradient,
) -> Option<Ref> {
    let function = write_function(pdf, alloc, &gradient.function)?;
    let pattern = alloc();
    let mut p = pdf.shading_pattern(pattern);
    p.matrix(gradient.matrix);
    let mut shading = p.function_shading();
    shading
        .shading_type(FunctionShadingType::Axial)
        .color_space()
        .device_rgb();
    shading
        .function(function)
        .coords(gradient.coords)
        .extend([true, true]);
    Some(pattern)
}

/// Write `gradient` as a radial shading pattern, from the centre of the unit
/// circle of its space (`coords` are left aside) out to its edge and past it.
pub fn write_radial_pattern(
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    gradient: &AxialGradient,
) -> Option<Ref> {
    let function = write_function(pdf, alloc, &gradient.function)?;
    let pattern = alloc();
    let mut p = pdf.shading_pattern(pattern);
    p.matrix(gradient.matrix);
    let mut shading = p.function_shading();
    shading
        .shading_type(FunctionShadingType::Radial)
        .color_space()
        .device_rgb();
    shading
        .function(function)
        .coords([0.0, 0.0, 0.0, 0.0, 0.0, 1.0])
        .extend([true, true]);
    Some(pattern)
}

impl GradientFunction {
    /// `n` (at least two) evenly spaced colours from the start to the end;
    /// black without colours.
    pub fn samples(&self, n: usize) -> Vec<[u8; 3]> {
        let n = n.max(2);
        let at = |i: usize| i as f32 / (n - 1) as f32;
        match self {
            GradientFunction::Samples(s) => {
                let nearest = |t: f32| (t * s.len().saturating_sub(1) as f32).round() as usize;
                let color = |i| s.get(nearest(at(i))).copied().unwrap_or([0; 3]);
                (0..n).map(color).collect()
            }
            GradientFunction::Stops(stops) => {
                let stops = clean_stops(stops);
                let color = |t: f32| {
                    let after = stops.partition_point(|s| s.0 <= t);
                    let (Some(a), Some(b)) = (
                        stops.get(after.saturating_sub(1)),
                        stops.get(after).or(stops.last()),
                    ) else {
                        return [0; 3];
                    };
                    let u = if b.0 > a.0 {
                        ((t - a.0) / (b.0 - a.0)).clamp(0.0, 1.0)
                    } else {
                        0.0
                    };
                    let mix = |k: usize| a.1[k] + (b.1[k] - a.1[k]) * u;
                    [mix(0), mix(1), mix(2)].map(|v| (v * 255.0).round() as u8)
                };
                (0..n).map(|i| color(at(i))).collect()
            }
        }
    }
}

fn write_function(
    pdf: &mut Pdf,
    alloc: &mut dyn FnMut() -> Ref,
    function: &GradientFunction,
) -> Option<Ref> {
    match function {
        GradientFunction::Samples(samples) => {
            let samples: Vec<[u8; 3]> = match samples.as_slice() {
                [] => return None,
                [one] => vec![*one, *one],
                many => many.to_vec(),
            };
            let bytes: Vec<u8> = samples.iter().flatten().copied().collect();
            let r = alloc();
            pdf.sampled_function(r, &bytes)
                .domain([0.0, 1.0])
                .range([0.0, 1.0, 0.0, 1.0, 0.0, 1.0])
                .size([samples.len() as i32])
                .bits_per_sample(8);
            Some(r)
        }
        GradientFunction::Stops(stops) => {
            let stops = clean_stops(stops);
            let (first, last) = (*stops.first()?, *stops.last()?);
            let exponential = |pdf: &mut Pdf, r: Ref, c0: [f32; 3], c1: [f32; 3]| {
                pdf.exponential_function(r)
                    .domain([0.0, 1.0])
                    .c0(c0)
                    .c1(c1)
                    .n(1.0);
            };
            // The colour before the first stop and after the last one.
            let mut pieces = Vec::new();
            if first.0 > 0.0 {
                pieces.push((first.0, first.1, first.1));
            }
            for pair in stops.windows(2) {
                if pair[1].0 > pair[0].0 {
                    pieces.push((pair[1].0, pair[0].1, pair[1].1));
                }
            }
            if last.0 < 1.0 || pieces.is_empty() {
                pieces.push((1.0, last.1, last.1));
            }
            if let [(_, c0, c1)] = pieces.as_slice() {
                let r = alloc();
                exponential(pdf, r, *c0, *c1);
                return Some(r);
            }
            let functions: Vec<Ref> = pieces
                .iter()
                .map(|&(_, c0, c1)| {
                    let r = alloc();
                    exponential(pdf, r, c0, c1);
                    r
                })
                .collect();
            let bounds: Vec<f32> = pieces[..pieces.len() - 1].iter().map(|p| p.0).collect();
            let encode: Vec<f32> = pieces.iter().flat_map(|_| [0.0, 1.0]).collect();
            let r = alloc();
            pdf.stitching_function(r)
                .domain([0.0, 1.0])
                .functions(functions)
                .bounds(bounds)
                .encode(encode);
            Some(r)
        }
    }
}

/// Finite stops, offsets clamped to `[0, 1]`, sorted (stable: equal offsets
/// keep their order and make a hard edge).
fn clean_stops(stops: &[(f32, [f32; 3])]) -> Vec<(f32, [f32; 3])> {
    let mut out: Vec<(f32, [f32; 3])> = stops
        .iter()
        .filter(|(o, c)| o.is_finite() && c.iter().all(|v| v.is_finite()))
        .map(|&(o, c)| (o.clamp(0.0, 1.0), c.map(|v| v.clamp(0.0, 1.0))))
        .collect();
    out.sort_by(|a, b| a.0.total_cmp(&b.0));
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    fn write(function: GradientFunction) -> (Option<Ref>, String) {
        let mut pdf = Pdf::new();
        let mut next = 1;
        let mut alloc = || {
            next += 1;
            Ref::new(next)
        };
        let g = AxialGradient {
            coords: [0.0, 0.0, 1.0, 0.0],
            matrix: [100.0, 0.0, 0.0, 50.0, 10.0, 20.0],
            function,
        };
        let r = write_axial_pattern(&mut pdf, &mut alloc, &g);
        (r, String::from_utf8_lossy(&pdf.finish()).into_owned())
    }

    #[test]
    fn two_stops_are_one_function() {
        let (r, pdf) = write(GradientFunction::Stops(vec![
            (0.0, [1.0, 0.0, 0.0]),
            (1.0, [0.0, 0.0, 1.0]),
        ]));
        assert!(r.is_some());
        assert!(pdf.contains("/FunctionType 2"));
        assert!(!pdf.contains("/FunctionType 3"));
        assert!(pdf.contains("/Matrix [100 0 0 50 10 20]"));
        assert!(pdf.contains("/Extend [true true]"));
    }

    #[test]
    fn unsorted_and_inner_stops_stitch() {
        let (_, pdf) = write(GradientFunction::Stops(vec![
            (1.0, [0.0, 0.0, 1.0]),
            (0.5, [1.0, 1.0, 0.0]),
            (0.2, [1.0, 0.0, 0.0]),
        ]));
        // A flat piece before 0.2, then two ramps.
        assert!(pdf.contains("/FunctionType 3"));
        assert!(pdf.contains("/Bounds [0.2 0.5]"));
    }

    #[test]
    fn samples_and_degenerate_input() {
        let (r, pdf) = write(GradientFunction::Samples(vec![[0, 0, 0], [255, 255, 255]]));
        assert!(r.is_some());
        assert!(pdf.contains("/FunctionType 0"));
        assert!(pdf.contains("/Size [2]"));
        assert_eq!(write(GradientFunction::Stops(Vec::new())).0, None);
        assert_eq!(write(GradientFunction::Samples(Vec::new())).0, None);
        let (r, _) = write(GradientFunction::Stops(vec![(f32::NAN, [0.0; 3])]));
        assert_eq!(r, None);
    }
}
