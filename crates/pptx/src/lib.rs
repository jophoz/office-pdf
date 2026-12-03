//! PresentationML reader for the PPTX converter (roadmap P1).
//!
//! [`Presentation::from_bytes`] (or [`Presentation::read`]) reads a package
//! through `opc` (which caps part sizes): `ppt/presentation.xml` (slide size,
//! the slides in show order, the masters), each slide master with its theme,
//! colour map and layouts, each layout and each slide with their colour map
//! overrides. The XML of every slide, layout and master is kept for the
//! shape tree (P2), which is read later.
//!
//! Malformed input never panics. A missing or unreadable presentation part
//! is an error; a slide, layout or master whose part is missing or not XML
//! is kept empty with `error` saying why, and a missing theme reads as
//! Office's defaults.

mod xml;

use std::collections::HashMap;
use std::io::{Read, Seek};
use std::sync::Arc;

use drawingml::Theme;
use opc::{Limits, Package};

use crate::xml::{El, attr, bool_attr, child, children, f64_attr, rel_id};

pub const EMU_PER_POINT: f64 = 12700.0;

/// `ST_SlideSizeCoordinate`: 1" to 56", in EMU.
const SLIDE_MIN: f64 = 914_400.0;
const SLIDE_MAX: f64 = 51_206_400.0;

/// The slots a colour map assigns, in `p:clrMap` attribute order.
pub const COLOR_MAP_SLOTS: [&str; 12] = [
    "bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

/// `p:clrMap` (or an `a:overrideClrMapping`): which colour-scheme slot each
/// of [`COLOR_MAP_SLOTS`] stands for.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct ColorMap {
    targets: [String; 12],
}

impl Default for ColorMap {
    /// The mapping of Office's default masters.
    fn default() -> Self {
        let targets = [
            "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5",
            "accent6", "hlink", "folHlink",
        ];
        Self {
            targets: targets.map(String::from),
        }
    }
}

impl ColorMap {
    /// Read the attributes of a `clrMap` or `overrideClrMapping`; a missing
    /// or unknown one keeps the default.
    pub fn parse(node: El) -> Self {
        let mut map = Self::default();
        for (i, slot) in COLOR_MAP_SLOTS.iter().enumerate() {
            if let Some(v) = attr(node, slot).map(str::trim)
                && is_scheme_slot(v)
            {
                map.targets[i] = v.to_string();
            }
        }
        map
    }

    /// The colour-scheme slot a `schemeClr @val` names: mapped for the
    /// twelve slots above (`tx1` → `dk1` …), else itself (`dk1`, `phClr` …).
    pub fn slot<'a>(&'a self, name: &'a str) -> &'a str {
        COLOR_MAP_SLOTS
            .iter()
            .position(|s| *s == name)
            .map_or(name, |i| self.targets[i].as_str())
    }
}

/// The slots of `a:clrScheme`.
fn is_scheme_slot(v: &str) -> bool {
    matches!(
        v,
        "dk1"
            | "lt1"
            | "dk2"
            | "lt2"
            | "accent1"
            | "accent2"
            | "accent3"
            | "accent4"
            | "accent5"
            | "accent6"
            | "hlink"
            | "folHlink"
    )
}

/// A slide master (`p:sldMaster`).
#[derive(Clone, Debug)]
pub struct Master {
    pub part: String,
    pub theme: Arc<Theme>,
    pub color_map: ColorMap,
    /// Its layouts, as indices into [`Presentation::layouts`], in the
    /// master's order.
    pub layouts: Vec<usize>,
    /// The part's XML (empty when it could not be read).
    pub xml: Arc<str>,
    pub error: Option<String>,
}

/// A slide layout (`p:sldLayout`).
#[derive(Clone, Debug)]
pub struct Layout {
    pub part: String,
    /// Index into [`Presentation::masters`].
    pub master: Option<usize>,
    /// `p:sldLayout @type` (`title`, `obj`, `blank` …).
    pub kind: Option<String>,
    pub name: String,
    /// `a:overrideClrMapping`; `None` follows the master.
    pub color_map: Option<ColorMap>,
    /// `showMasterSp`: whether the master's shapes show under this layout.
    pub show_master_shapes: bool,
    pub xml: Arc<str>,
    pub error: Option<String>,
}

/// A slide (`p:sld`), in show order.
#[derive(Clone, Debug)]
pub struct Slide {
    pub part: String,
    /// Index into [`Presentation::layouts`].
    pub layout: Option<usize>,
    /// `show="0"`: a hidden slide.
    pub hidden: bool,
    pub color_map: Option<ColorMap>,
    /// `showMasterSp`: whether the layout's and master's shapes show.
    pub show_master_shapes: bool,
    pub xml: Arc<str>,
    pub error: Option<String>,
}

#[derive(Clone, Debug)]
pub struct Presentation {
    /// `p:sldSz`, in points (width, height).
    pub slide_size: (f32, f32),
    pub slides: Vec<Slide>,
    pub layouts: Vec<Layout>,
    pub masters: Vec<Master>,
}

#[derive(Debug)]
pub enum Error {
    Package(opc::Error),
    /// The package is not a presentation (no `presentation` root).
    NotAPresentation(String),
}

impl std::fmt::Display for Error {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            Error::Package(e) => e.fmt(f),
            Error::NotAPresentation(part) => {
                write!(f, "{part} is not a PresentationML presentation")
            }
        }
    }
}

impl std::error::Error for Error {}

impl From<opc::Error> for Error {
    fn from(e: opc::Error) -> Self {
        Self::Package(e)
    }
}

/// The last segment of a relationship type, which transitional
/// (`schemas.openxmlformats.org`) and strict (`purl.oclc.org`) share.
fn rel_kind(rel_type: &str) -> &str {
    rel_type.rsplit('/').next().unwrap_or(rel_type)
}

/// A part's text (checked to be XML), or why it could not be read. Only a size
/// limit is an error for the whole presentation.
enum PartXml {
    Read(Arc<str>),
    Failed(String),
}

fn read_xml<R: Read + Seek>(pkg: &Package<R>, part: &str) -> Result<PartXml, Error> {
    let xml = match pkg.text(part) {
        Ok(Some(xml)) => xml,
        Ok(None) => return Ok(PartXml::Failed(format!("missing part {part}"))),
        Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
        Err(e) => return Ok(PartXml::Failed(e.to_string())),
    };
    Ok(match opc::parse_xml(part, &xml) {
        Ok(_) => PartXml::Read(Arc::from(xml)),
        Err(e) => PartXml::Failed(e.to_string()),
    })
}

/// `p:clrMapOvr`: `Some` only with an `a:overrideClrMapping`.
fn color_map_override(root: El) -> Option<ColorMap> {
    child(root, "clrMapOvr")
        .and_then(|o| child(o, "overrideClrMapping"))
        .map(ColorMap::parse)
}

/// Reads masters, layouts and themes once each, by part name.
struct Reader<'p, R: Read + Seek> {
    pkg: &'p Package<R>,
    masters: Vec<Master>,
    layouts: Vec<Layout>,
    master_index: HashMap<String, usize>,
    layout_index: HashMap<String, usize>,
    themes: HashMap<String, Arc<Theme>>,
}

impl<R: Read + Seek> Reader<'_, R> {
    fn theme(&mut self, part: Option<String>) -> Result<Arc<Theme>, Error> {
        let Some(part) = part else {
            return Ok(Arc::new(Theme::default()));
        };
        if let Some(t) = self.themes.get(&part) {
            return Ok(t.clone());
        }
        let theme = match self.pkg.text(&part) {
            Ok(Some(xml)) => Theme::parse(&xml, None, None),
            Ok(None) => Theme::default(),
            Err(e @ opc::Error::TooLarge { .. }) => return Err(e.into()),
            Err(_) => Theme::default(),
        };
        let theme = Arc::new(theme);
        self.themes.insert(part, theme.clone());
        Ok(theme)
    }

    fn master(&mut self, part: &str) -> Result<usize, Error> {
        if let Some(&i) = self.master_index.get(part) {
            return Ok(i);
        }
        let index = self.masters.len();
        self.master_index.insert(part.to_string(), index);
        self.masters.push(Master {
            part: part.to_string(),
            theme: Arc::new(Theme::default()),
            color_map: ColorMap::default(),
            layouts: Vec::new(),
            xml: Arc::from(""),
            error: None,
        });
        let rels = self.pkg.relationships(part).unwrap_or_default();
        let theme_part = rels
            .iter()
            .find(|r| !r.external && rel_kind(&r.rel_type) == "theme")
            .map(|r| r.target.clone());
        self.masters[index].theme = self.theme(theme_part)?;
        let xml = match read_xml(self.pkg, part)? {
            PartXml::Read(xml) => xml,
            PartXml::Failed(e) => {
                self.masters[index].error = Some(e);
                return Ok(index);
            }
        };
        let mut layout_parts = Vec::new();
        if let Ok(doc) = roxmltree::Document::parse(&xml) {
            let root = doc.root_element();
            if let Some(map) = child(root, "clrMap") {
                self.masters[index].color_map = ColorMap::parse(map);
            }
            for id in child(root, "sldLayoutIdLst")
                .into_iter()
                .flat_map(|l| children(l, "sldLayoutId"))
                .filter_map(rel_id)
            {
                if let Some(r) = rels.iter().find(|r| r.id == id && !r.external) {
                    layout_parts.push(r.target.clone());
                }
            }
        }
        self.masters[index].xml = xml;
        for layout in layout_parts {
            let l = self.layout(&layout, Some(index))?;
            if !self.masters[index].layouts.contains(&l) {
                self.masters[index].layouts.push(l);
            }
        }
        Ok(index)
    }

    /// A layout; `master` when the caller already knows it (the master's
    /// own list), else the layout's `slideMaster` relationship.
    fn layout(&mut self, part: &str, master: Option<usize>) -> Result<usize, Error> {
        if let Some(&i) = self.layout_index.get(part) {
            return Ok(i);
        }
        let index = self.layouts.len();
        self.layout_index.insert(part.to_string(), index);
        self.layouts.push(Layout {
            part: part.to_string(),
            master,
            kind: None,
            name: String::new(),
            color_map: None,
            show_master_shapes: true,
            xml: Arc::from(""),
            error: None,
        });
        if master.is_none() {
            let target = self
                .pkg
                .relationships(part)
                .unwrap_or_default()
                .into_iter()
                .find(|r| !r.external && rel_kind(&r.rel_type) == "slideMaster")
                .map(|r| r.target);
            if let Some(target) = target {
                let m = self.master(&target)?;
                self.layouts[index].master = Some(m);
                if !self.masters[m].layouts.contains(&index) {
                    self.masters[m].layouts.push(index);
                }
            }
        }
        let xml = match read_xml(self.pkg, part)? {
            PartXml::Read(xml) => xml,
            PartXml::Failed(e) => {
                self.layouts[index].error = Some(e);
                return Ok(index);
            }
        };
        if let Ok(doc) = roxmltree::Document::parse(&xml) {
            let root = doc.root_element();
            let l = &mut self.layouts[index];
            l.kind = attr(root, "type").map(String::from);
            l.name = child(root, "cSld")
                .and_then(|c| attr(c, "name"))
                .unwrap_or("")
                .to_string();
            l.color_map = color_map_override(root);
            l.show_master_shapes = bool_attr(root, "showMasterSp").unwrap_or(true);
        }
        self.layouts[index].xml = xml;
        Ok(index)
    }
}

impl Presentation {
    /// Read a presentation from the bytes of a `.pptx`.
    pub fn from_bytes(bytes: Vec<u8>, limits: Limits) -> Result<Self, Error> {
        Self::read(&Package::from_bytes(bytes, limits)?)
    }

    /// Read a presentation from an open package.
    pub fn read<R: Read + Seek>(pkg: &Package<R>) -> Result<Self, Error> {
        let main = pkg.main_part()?;
        let xml = pkg.required_text(&main)?;
        let doc = opc::parse_xml(&main, &xml)?;
        let root = doc.root_element();
        if root.tag_name().name() != "presentation" {
            return Err(Error::NotAPresentation(main));
        }
        let rels = pkg.relationships(&main)?;
        let target = |id: &str| {
            rels.iter()
                .find(|r| r.id == id && !r.external)
                .map(|r| r.target.clone())
        };

        let size = |name: &str, default: f64| {
            child(root, "sldSz")
                .and_then(|s| f64_attr(s, name))
                .unwrap_or(default)
                .clamp(SLIDE_MIN, SLIDE_MAX)
                / EMU_PER_POINT
        };
        // Without `sldSz` (it is required), PowerPoint's 16:9 default.
        let slide_size = (
            size("cx", 12_192_000.0) as f32,
            size("cy", 6_858_000.0) as f32,
        );

        let mut reader = Reader {
            pkg,
            masters: Vec::new(),
            layouts: Vec::new(),
            master_index: HashMap::new(),
            layout_index: HashMap::new(),
            themes: HashMap::new(),
        };
        for id in child(root, "sldMasterIdLst")
            .into_iter()
            .flat_map(|l| children(l, "sldMasterId"))
            .filter_map(rel_id)
        {
            if let Some(part) = target(id) {
                reader.master(&part)?;
            }
        }

        let mut slides = Vec::new();
        for id in child(root, "sldIdLst")
            .into_iter()
            .flat_map(|l| children(l, "sldId"))
            .filter_map(rel_id)
        {
            let Some(part) = target(id) else {
                continue;
            };
            let mut slide = Slide {
                part: part.clone(),
                layout: None,
                hidden: false,
                color_map: None,
                show_master_shapes: true,
                xml: Arc::from(""),
                error: None,
            };
            let layout = pkg
                .relationships(&part)
                .unwrap_or_default()
                .into_iter()
                .find(|r| !r.external && rel_kind(&r.rel_type) == "slideLayout")
                .map(|r| r.target);
            if let Some(layout) = layout {
                slide.layout = Some(reader.layout(&layout, None)?);
            }
            match read_xml(pkg, &part)? {
                PartXml::Read(xml) => {
                    if let Ok(doc) = roxmltree::Document::parse(&xml) {
                        let root = doc.root_element();
                        slide.hidden = bool_attr(root, "show") == Some(false);
                        slide.color_map = color_map_override(root);
                        slide.show_master_shapes = bool_attr(root, "showMasterSp").unwrap_or(true);
                    }
                    slide.xml = xml;
                }
                PartXml::Failed(e) => slide.error = Some(e),
            }
            slides.push(slide);
        }

        Ok(Self {
            slide_size,
            slides,
            layouts: reader.layouts,
            masters: reader.masters,
        })
    }

    pub fn layout_of(&self, slide: &Slide) -> Option<&Layout> {
        self.layouts.get(slide.layout?)
    }

    pub fn master_of(&self, slide: &Slide) -> Option<&Master> {
        self.masters.get(self.layout_of(slide)?.master?)
    }

    /// The slide's colour map: its own override, else its layout's, else
    /// its master's.
    pub fn color_map(&self, slide: &Slide) -> ColorMap {
        slide
            .color_map
            .clone()
            .or_else(|| self.layout_of(slide).and_then(|l| l.color_map.clone()))
            .or_else(|| self.master_of(slide).map(|m| m.color_map.clone()))
            .unwrap_or_default()
    }

    /// The slide's theme (its master's), or Office's defaults.
    pub fn theme(&self, slide: &Slide) -> Arc<Theme> {
        self.master_of(slide)
            .map(|m| m.theme.clone())
            .unwrap_or_else(|| Arc::new(Theme::default()))
    }
}

#[cfg(test)]
mod tests;
