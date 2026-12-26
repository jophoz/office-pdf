//! Where a shape lands on the slide: its box, rotation and flips after the
//! transforms of the groups around it.
//!
//! PowerPoint does not shear a shape inside a group stretched unevenly: the
//! shape's centre goes through the group's scale, its box is scaled along
//! its own axes (width by the group's x scale, unless the shape is turned
//! near 90°, when the scales swap) and the group's flips and rotation add to
//! the shape's own. A child's matrix is therefore never skewed.

use drawingml::props::Xfrm;

/// A shape's box in slide points (y down), turned `rotation` degrees
/// clockwise about its centre after the flips.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct Placement {
    pub x: f64,
    pub y: f64,
    pub w: f64,
    pub h: f64,
    pub rotation: f64,
    pub flip_h: bool,
    pub flip_v: bool,
}

impl Placement {
    pub fn of(x: &Xfrm) -> Self {
        Self {
            x: x.x,
            y: x.y,
            w: x.w,
            h: x.h,
            rotation: x.rotation,
            flip_h: x.flip_h,
            flip_v: x.flip_v,
        }
    }

    fn center(&self) -> (f64, f64) {
        (self.x + self.w / 2.0, self.y + self.h / 2.0)
    }

    /// The PDF matrix that maps the box's own space (y up, origin at its
    /// bottom-left corner, as `drawingml` draws geometry) to a page
    /// `page_height` points tall.
    pub fn matrix(&self, page_height: f64) -> [f32; 6] {
        let (sin, cos) = self.rotation.to_radians().sin_cos();
        let fx = if self.flip_h { -1.0 } else { 1.0 };
        let fy = if self.flip_v { -1.0 } else { 1.0 };
        // Clockwise on the slide is clockwise on the page too; in y-up
        // coordinates that is a rotation by -rotation.
        let a = cos * fx;
        let b = -sin * fx;
        let c = sin * fy;
        let d = cos * fy;
        let (cx, cy) = self.center();
        let e = cx - (a * self.w + c * self.h) / 2.0;
        let f = (page_height - cy) - (b * self.w + d * self.h) / 2.0;
        [a, b, c, d, e, f].map(|v| v as f32)
    }

    /// Whether the box and matrix are usable (finite, not absurdly large).
    pub fn is_drawable(&self) -> bool {
        const LIMIT: f64 = 1.0e7;
        [self.x, self.y, self.w, self.h, self.rotation]
            .iter()
            .all(|v| v.is_finite() && v.abs() < LIMIT)
    }
}

/// A group's mapping from its child space to its parent's.
#[derive(Clone, Copy, Debug)]
pub struct GroupTransform {
    group: Placement,
    child: [f64; 4],
}

impl GroupTransform {
    /// `group` is the group's own placement in the parent space; `xfrm` its
    /// `a:xfrm` (for the child offset and extent).
    pub fn new(group: Placement, xfrm: &Xfrm) -> Self {
        let child = xfrm.child.unwrap_or([xfrm.x, xfrm.y, xfrm.w, xfrm.h]);
        Self { group, child }
    }

    /// A child's placement in the parent space.
    pub fn apply(&self, p: &Placement) -> Placement {
        let g = &self.group;
        let [cx, cy, cw, ch] = self.child;
        let sx = if cw > 0.0 { g.w / cw } else { 1.0 };
        let sy = if ch > 0.0 { g.h / ch } else { 1.0 };
        let (pcx, pcy) = p.center();
        let mut x = g.x + (pcx - cx) * sx;
        let mut y = g.y + (pcy - cy) * sy;
        let turned = {
            let r = p.rotation.rem_euclid(180.0);
            (45.0..135.0).contains(&r)
        };
        let (w, h) = if turned {
            (p.w * sy, p.h * sx)
        } else {
            (p.w * sx, p.h * sy)
        };
        let (gcx, gcy) = g.center();
        if g.flip_h {
            x = 2.0 * gcx - x;
        }
        if g.flip_v {
            y = 2.0 * gcy - y;
        }
        let (sin, cos) = g.rotation.to_radians().sin_cos();
        let (dx, dy) = (x - gcx, y - gcy);
        let (x, y) = (gcx + dx * cos - dy * sin, gcy + dx * sin + dy * cos);
        let mirrored = g.flip_h != g.flip_v;
        let own = if mirrored { -p.rotation } else { p.rotation };
        Placement {
            x: x - w / 2.0,
            y: y - h / 2.0,
            w,
            h,
            rotation: (g.rotation + own).rem_euclid(360.0),
            flip_h: p.flip_h != g.flip_h,
            flip_v: p.flip_v != g.flip_v,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn xfrm(x: f64, y: f64, w: f64, h: f64) -> Xfrm {
        Xfrm {
            x,
            y,
            w,
            h,
            rotation: 0.0,
            flip_h: false,
            flip_v: false,
            child: None,
        }
    }

    fn close(a: f64, b: f64) -> bool {
        (a - b).abs() < 1e-9
    }

    #[test]
    fn matrix_of_plain_rotated_and_flipped_boxes() {
        let p = Placement::of(&xfrm(10.0, 20.0, 100.0, 50.0));
        // y up: the box's bottom-left corner is at page y 540 - 70.
        assert_eq!(p.matrix(540.0), [1.0, 0.0, 0.0, 1.0, 10.0, 470.0]);
        let mut r = p;
        r.rotation = 90.0;
        // A quarter turn clockwise about the centre (60, 45 on the slide).
        let m = r.matrix(540.0);
        let at = |u: f32, v: f32| (m[0] * u + m[2] * v + m[4], m[1] * u + m[3] * v + m[5]);
        // The box's top-left corner (0, 50 in its own space) goes to the
        // top-right of the turned box: slide (85, -5) → page y 545.
        let (x, y) = at(0.0, 50.0);
        assert!(
            (x - 85.0).abs() < 1e-4 && (y - 545.0).abs() < 1e-4,
            "{x} {y}"
        );
        let mut f = p;
        f.flip_h = true;
        let m = f.matrix(540.0);
        assert_eq!((m[0], m[4]), (-1.0, 110.0));
    }

    #[test]
    fn group_scales_without_shearing() {
        // probe-shapes slide 3: a group of 240 x 60 pt stretched to 300 x 120.
        let mut g = xfrm(40.0, 40.0, 300.0, 120.0);
        g.child = Some([40.0, 40.0, 240.0, 60.0]);
        let t = GroupTransform::new(Placement::of(&g), &g);
        let child = Placement::of(&xfrm(150.0, 40.0, 60.0, 60.0));
        let p = t.apply(&child);
        assert!(close(p.x, 177.5) && close(p.y, 40.0), "{p:?}");
        assert!(close(p.w, 75.0) && close(p.h, 120.0));
        // A child turned 90° takes the scales the other way round.
        let mut turned = child;
        turned.rotation = 90.0;
        let p = t.apply(&turned);
        assert!(close(p.w, 120.0) && close(p.h, 75.0), "{p:?}");
    }

    #[test]
    fn group_flip_and_rotation_compose() {
        let mut g = xfrm(0.0, 0.0, 100.0, 100.0);
        g.child = Some([0.0, 0.0, 100.0, 100.0]);
        g.flip_h = true;
        g.rotation = 30.0;
        let t = GroupTransform::new(Placement::of(&g), &g);
        let mut child = Placement::of(&xfrm(0.0, 40.0, 20.0, 20.0));
        child.rotation = 10.0;
        let p = t.apply(&child);
        // Mirrored: the child's own turn reverses, then the group's adds.
        assert!(close(p.rotation, 20.0));
        assert!(p.flip_h && !p.flip_v);
        // Its centre (10, 50) mirrors to (90, 50), then turns 30° about (50, 50).
        let (s, c) = 30f64.to_radians().sin_cos();
        assert!(close(p.x + 10.0, 50.0 + 40.0 * c) && close(p.y + 10.0, 50.0 + 40.0 * s));
    }

    #[test]
    fn empty_child_space_and_bad_numbers() {
        let mut g = xfrm(5.0, 5.0, 10.0, 10.0);
        g.child = Some([0.0, 0.0, 0.0, 0.0]);
        let t = GroupTransform::new(Placement::of(&g), &g);
        let p = t.apply(&Placement::of(&xfrm(1.0, 1.0, 2.0, 2.0)));
        assert!(p.is_drawable());
        let mut bad = p;
        bad.w = f64::NAN;
        assert!(!bad.is_drawable());
    }
}
