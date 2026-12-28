//! Shapes, connectors and groups on a sheet (`xlsx/probe-shapes`): painted
//! by `drawingml_pdf` as the PPTX converter paints its shapes, with the
//! workbook's theme for colours and style references, and their text laid
//! out by `drawingml_pdf::text` (docs/MEASUREMENTS.md, "Formas no Excel").
//!
//! A shape with its own anchor takes the anchor's box; a group's members
//! are placed in it through the group's child space.

use std::collections::HashSet;

use drawingml::props::{Color, Fill};
use drawingml::text::{TextChain, font_ref_list};
use drawingml::{ShapeGeometry, Theme};
use drawingml_pdf::colors::Scheme;
use drawingml_pdf::paint::Painter;
use drawingml_pdf::place::{GroupTransform, Placement};
use drawingml_pdf::text;
use office_fonts::FontIndex;
use xlsx::Workbook;
use xlsx::drawing::{DrawnShape, ShapeKind, SheetPicture};

use crate::chart::WorkbookScheme;

/// A shape's text, prepared; None without any.
pub(crate) fn shape_text(
    shape: &DrawnShape,
    theme: &Theme,
    fonts: &FontIndex,
) -> Option<text::Prepared> {
    let ShapeKind::Shape {
        props,
        text: Some(body),
    } = &shape.kind
    else {
        return None;
    };
    let font_ref = font_ref_list(props.style.as_ref());
    let chain = TextChain {
        lists: vec![&body.list, &font_ref],
        bodies: vec![&body.body],
    };
    let resolved = chain.resolve(body, theme);
    let scheme = WorkbookScheme(theme);
    let color = |c: &Color| scheme.resolve(c, None).map(|(rgb, _)| rgb);
    let env = text::Env {
        theme,
        color: &color,
        slide_number: 0,
        fonts,
    };
    let prepared = text::prepare(&resolved, &env);
    (!prepared.is_empty()).then_some(prepared)
}

/// Every drawn member of `shape` (itself, or a group's members), with its
/// placement and the fill `a:grpFill` takes, bottom first. `visit` says
/// whether a group's members are still to be visited.
pub(crate) fn walk<'s>(
    shape: &'s DrawnShape,
    place: Placement,
    group_fill: Option<&'s Fill>,
    visit: &mut dyn FnMut(&'s DrawnShape, &Placement, Option<&'s Fill>) -> bool,
) {
    match &shape.kind {
        ShapeKind::Group { fill, children, .. } => {
            // First the group itself, for its effects.
            if !visit(shape, &place, group_fill) {
                return;
            }
            let Some(xfrm) = &shape.xfrm else {
                return;
            };
            let t = GroupTransform::new(place, xfrm);
            let inner = fill.as_ref().or(group_fill);
            for c in children {
                let Some(x) = &c.xfrm else {
                    continue;
                };
                walk(c, t.apply(&Placement::of(x)), inner, visit);
            }
        }
        _ => {
            visit(shape, &place, group_fill);
        }
    }
}

/// The fonts and characters of the text of a sheet's shapes.
pub(crate) fn collect(
    wb: &Workbook,
    sheet: usize,
    index: &FontIndex,
    keys: &mut HashSet<text::FontKey>,
    chars: &mut HashSet<char>,
) {
    let Some(s) = wb.sheets.get(sheet) else {
        return;
    };
    let unit = Placement {
        x: 0.0,
        y: 0.0,
        w: 1.0,
        h: 1.0,
        rotation: 0.0,
        flip_h: false,
        flip_v: false,
    };
    for sheet_shape in &s.shapes {
        walk(&sheet_shape.shape, unit, None, &mut |shape, _, _| {
            if let Some(t) = shape_text(shape, &wb.theme, index) {
                t.collect(keys, chars);
            }
            true
        });
    }
}

/// Where a shape of its own anchor lands: the anchor's box (grid space,
/// y down), turned and flipped as its `a:xfrm` says. Turned between 45°
/// and 135° (or 225° and 315°), the anchor holds the turned box: the
/// shape is that box's height wide, about the same centre.
pub(crate) fn anchored(shape: &DrawnShape, (x, y, w, h): (f32, f32, f32, f32)) -> Placement {
    let (x, y, w, h) = (f64::from(x), f64::from(y), f64::from(w), f64::from(h));
    let (rotation, flip_h, flip_v) = shape
        .xfrm
        .as_ref()
        .map(|x| (x.rotation, x.flip_h, x.flip_v))
        .unwrap_or_default();
    let turned = (45.0..135.0).contains(&rotation.rem_euclid(180.0));
    let (x, y, w, h) = if turned {
        let (cx, cy) = (x + w / 2.0, y + h / 2.0);
        (cx - h / 2.0, cy - w / 2.0, h, w)
    } else {
        (x, y, w, h)
    };
    Placement {
        x,
        y,
        w,
        h,
        rotation,
        flip_h,
        flip_v,
    }
}

/// Paint one shape with its effects and text (a group with effects draws
/// its members too), in a space `page_height` points tall
/// (the painter's). Whether a group's members are still to be drawn.
pub(crate) fn draw(
    painter: &mut Painter,
    fonts: &text::Fonts,
    wb: &Workbook,
    index: &FontIndex,
    shape: &DrawnShape,
    place: &Placement,
    group_fill: Option<&Fill>,
) -> bool {
    if !place.is_drawable() {
        return true;
    }
    let scheme = WorkbookScheme(&wb.theme);
    let styles = &wb.theme_styles;
    let (props, picture) = match &shape.kind {
        ShapeKind::Shape { props, .. } | ShapeKind::Connector { props } => (props, None),
        ShapeKind::Picture { props, picture } => (props, picture.as_deref()),
        ShapeKind::Group { effects, .. } => {
            let effects = scheme
                .shape_effects(effects.as_ref(), None, styles)
                .of_group();
            if effects.is_empty() {
                return true;
            }
            let draw = |painter: &mut Painter| {
                walk(shape, *place, group_fill, &mut |member, place, fill| {
                    std::ptr::eq(member, shape)
                        || draw(painter, fonts, wb, index, member, place, fill)
                });
            };
            painter.with_effects(&effects, place, fonts, &draw, None);
            return false;
        }
    };
    let geometry = props.geometry.clone().unwrap_or_default();
    let fill = scheme.shape_fill(
        props.fill.as_ref(),
        props.style.as_ref(),
        styles,
        group_fill,
    );
    let stroke = scheme.shape_stroke(props.line.as_ref(), props.style.as_ref(), styles);
    let paint = |painter: &mut Painter| match (&shape.kind, picture) {
        (ShapeKind::Picture { .. }, Some(p)) => {
            painter.picture(place, p, &geometry, stroke.as_ref());
        }
        (ShapeKind::Picture { .. }, None) => {
            painter.shape(place, &geometry, None, stroke.as_ref());
        }
        _ => painter.shape(place, &geometry, fill.as_ref(), stroke.as_ref()),
    };
    let text = shape_text(shape, &wb.theme, index);
    let draw_text = |painter: &mut Painter| {
        if let Some(t) = &text {
            let height = painter.page_height;
            text::draw(&mut painter.content, fonts, t, place, &geometry, height);
        }
    };
    let effects = scheme.shape_effects(props.effects.as_ref(), props.style.as_ref(), styles);
    painter.with_effects(&effects, place, fonts, &paint, Some(&draw_text));
    false
}

/// Draw a picture of its own anchor that has effects, printed in the box
/// `(x, y, w, h)` (y down); false, and nothing drawn, without any.
pub(crate) fn draw_with_effects(
    painter: &mut Painter,
    fonts: &text::Fonts,
    wb: &Workbook,
    picture: &SheetPicture,
    (x, y, w, h): (f32, f32, f32, f32),
) -> bool {
    let place = Placement {
        x: f64::from(x),
        y: f64::from(y),
        w: f64::from(w),
        h: f64::from(h),
        rotation: 0.0,
        flip_h: false,
        flip_v: false,
    };
    let effects = WorkbookScheme(&wb.theme).shape_effects(
        picture.effects.as_ref(),
        picture.style.as_ref(),
        &wb.theme_styles,
    );
    if effects.is_empty() {
        return false;
    }
    let draw = |painter: &mut Painter| {
        painter.picture(&place, &picture.picture, &ShapeGeometry::default(), None);
    };
    painter.with_effects(&effects, &place, fonts, &draw, None);
    true
}
