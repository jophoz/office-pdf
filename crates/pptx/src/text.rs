//! Text inheritance (roadmap P3): the properties a paragraph and a run of a
//! slide's shape end up with.
//!
//! Measured in probe-text-inheritance (PowerPoint's export), nearest first:
//!
//! 1. the run's `a:rPr`, then the paragraph's `a:pPr` (and its `a:defRPr`);
//! 2. the shape's own `a:lstStyle`, at the paragraph's level;
//! 3. the layout placeholder's `a:lstStyle`;
//! 4. the master placeholder's `a:lstStyle`;
//! 5. for a title (`title`, `ctrTitle`) the master's `p:titleStyle`, for any
//!    other placeholder but the date, footer, slide number and header its
//!    `p:bodyStyle`; that is where a title or body stops;
//! 6. for the date, footer, slide number and header, and for shapes that
//!    are not placeholders, the presentation's `p:defaultTextStyle`; above
//!    it, a shape's `p:style/a:fontRef` gives the font and colour (white
//!    text on a theme-styled rectangle; a placeholder's font reference is
//!    put at the same place, unmeasured). The master's `p:otherStyle` is
//!    used by no shape on a slide, only by tables (below);
//! 7. the theme: `+mj-lt`, `+mn-lt` … become its fonts here; colours stay
//!    unresolved for the slide's colour map.
//!
//! Inside one list style a level's properties lie over its `a:defPPr`. The
//! body properties (`a:bodyPr`) come from the shape, then the layout's and
//! the master's placeholder.
//!
//! A table cell's text (P6, probe-tables) inherits from the cell's own
//! `a:lstStyle`, then the table style's `a:tcTxStyle` for the cell, then the
//! master's `p:otherStyle`: there, not in `p:defaultTextStyle`, PowerPoint
//! finds a table's size. Its insets and anchor are the cell's.
//!
//! A SmartArt node's text (P7, probe-smartart) inherits from its own
//! `a:lstStyle`, then its `a:fontRef`, then nothing of the presentation:
//! neither `p:defaultTextStyle` nor `p:otherStyle` reaches it, and text the
//! font reference leaves uncoloured is `tx1`.

use drawingml::Theme;
use drawingml::props::{BaseColor, Color, Fill, ShapeStyle};
use drawingml::text::{BodyProps, ListStyle, ParaProps, Run, RunProps, TextBody};

use crate::shapes::{Shape, ShapeKind, ShapeProps};
use crate::xml::{El, child};
use crate::{Presentation, Slide};

/// The master's `p:txStyles`.
#[derive(Clone, Debug, Default)]
pub struct TextStyles {
    pub title: ListStyle,
    pub body: ListStyle,
    /// `p:otherStyle`: on slides, only table cells use it.
    pub other: ListStyle,
}

impl TextStyles {
    pub fn parse(tx_styles: El) -> Self {
        let list = |name| {
            child(tx_styles, name)
                .map(ListStyle::parse)
                .unwrap_or_default()
        };
        Self {
            title: list("titleStyle"),
            body: list("bodyStyle"),
            other: list("otherStyle"),
        }
    }
}

/// Which list style closes a shape's chain.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum TextClass {
    Title,
    Body,
    /// The presentation's `p:defaultTextStyle`.
    Default,
}

/// The class of a placeholder of kind `kind` (`p:ph @type`; None for
/// `obj`); shapes that are not placeholders are [`TextClass::Default`].
pub fn text_class(kind: Option<&str>) -> TextClass {
    match kind {
        Some("title" | "ctrTitle") => TextClass::Title,
        Some("dt" | "ftr" | "sldNum" | "hdr") => TextClass::Default,
        _ => TextClass::Body,
    }
}

/// A paragraph with every property it inherits.
#[derive(Clone, Debug)]
pub struct ResolvedParagraph {
    pub level: usize,
    /// The paragraph's properties; `run` is what its runs start from.
    pub props: ParaProps,
    /// The runs, each with its full properties.
    pub runs: Vec<Run>,
    /// The paragraph mark's properties.
    pub end: RunProps,
}

/// A text body with every property it inherits.
#[derive(Clone, Debug)]
pub struct ResolvedText {
    pub body: BodyProps,
    pub paragraphs: Vec<ResolvedParagraph>,
}

/// The list styles a shape's text inherits, nearest first.
#[derive(Clone, Debug)]
pub struct TextChain<'a> {
    pub lists: Vec<&'a ListStyle>,
    pub bodies: Vec<&'a BodyProps>,
}

impl TextChain<'_> {
    /// The properties of a level, through the chain.
    pub fn level(&self, level: usize) -> ParaProps {
        self.lists
            .iter()
            .rev()
            .fold(ParaProps::default(), |base, list| {
                list.level(level).over(&base)
            })
    }

    pub fn body(&self) -> BodyProps {
        self.bodies
            .iter()
            .rev()
            .fold(BodyProps::default(), |base, b| b.over(&base))
    }

    /// `text` with every paragraph and run resolved; theme fonts named.
    pub fn resolve(&self, text: &TextBody, theme: &Theme) -> ResolvedText {
        let mut levels: [Option<ParaProps>; 9] = Default::default();
        let paragraphs = text
            .paragraphs
            .iter()
            .map(|p| {
                let level = p.level.min(8);
                let inherited = levels[level].get_or_insert_with(|| self.level(level));
                let props = p.props.over(inherited);
                let runs = p
                    .runs
                    .iter()
                    .map(|r| Run {
                        kind: r.kind.clone(),
                        props: theme_fonts(r.props.over(&props.run), theme),
                    })
                    .collect();
                let end = theme_fonts(p.end.over(&props.run), theme);
                ResolvedParagraph {
                    level,
                    props: ParaProps {
                        run: theme_fonts(props.run.clone(), theme),
                        ..props
                    },
                    runs,
                    end,
                }
            })
            .collect();
        ResolvedText {
            body: self.body(),
            paragraphs,
        }
    }
}

/// `+mj-lt`, `+mn-ea` … as the theme's typefaces (None when the theme has
/// none for that slot); an empty `ea` slot names the theme's font for the
/// run's language.
fn theme_fonts(mut run: RunProps, theme: &Theme) -> RunProps {
    if let Some(f) = run.east_asian.as_deref()
        && f.starts_with('+')
    {
        run.east_asian = theme
            .east_asian_typeface(f, run.lang.as_deref())
            .map(str::to_string);
    }
    for face in [&mut run.latin, &mut run.complex, &mut run.symbol] {
        if let Some(f) = face.as_deref()
            && f.starts_with('+')
        {
            *face = theme.typeface(f).map(str::to_string);
        }
    }
    run
}

impl Presentation {
    /// The chain `shape` (one of `slide`'s, or a master's or layout's shape
    /// shown on it) inherits its text from. `font_ref` holds the shape's
    /// `a:fontRef` as a list style.
    pub fn text_chain<'a>(
        &'a self,
        slide: &Slide,
        shape: &'a Shape,
        font_ref: &'a ListStyle,
    ) -> TextChain<'a> {
        let mut lists = Vec::new();
        let mut bodies = Vec::new();
        let sources = self.sources(slide, shape);
        for s in std::iter::once(shape).chain(sources.iter()) {
            if let Some(t) = &s.text {
                lists.push(&t.list);
                bodies.push(&t.body);
            }
        }
        let class = shape
            .placeholder
            .as_ref()
            .map_or(TextClass::Default, |ph| text_class(ph.kind.as_deref()));
        // Measured only on shapes that are not placeholders: there the
        // font reference lies right over the default text style.
        lists.push(font_ref);
        let master = self.master_of(slide);
        match class {
            TextClass::Title => lists.extend(master.map(|m| &m.text_styles.title)),
            TextClass::Body => lists.extend(master.map(|m| &m.text_styles.body)),
            TextClass::Default => lists.push(&self.default_text_style),
        }
        TextChain { lists, bodies }
    }

    /// A table cell's text on `slide`: `style` is what the table style
    /// gives the cell (bold, italic, font, colour).
    pub fn resolve_cell_text(
        &self,
        slide: &Slide,
        text: &TextBody,
        style: &RunProps,
    ) -> ResolvedText {
        let style = ListStyle {
            default: Some(ParaProps {
                run: style.clone(),
                ..ParaProps::default()
            }),
            levels: Default::default(),
        };
        let mut lists = vec![&text.list, &style];
        lists.extend(self.master_of(slide).map(|m| &m.text_styles.other));
        let chain = TextChain {
            lists,
            bodies: Vec::new(),
        };
        chain.resolve(text, &self.theme(slide))
    }

    /// `shape`'s text on `slide`, with what it inherits; None without a
    /// text body.
    pub fn resolve_text(&self, slide: &Slide, shape: &Shape) -> Option<ResolvedText> {
        let text = shape.text.as_ref()?;
        if shape.diagram {
            let font_ref = font_ref_list(shape_props(shape).and_then(|p| p.style.as_ref()));
            let base = ListStyle {
                default: Some(ParaProps {
                    run: RunProps {
                        fill: Some(Fill::Solid(Color {
                            base: BaseColor::Scheme("tx1".into()),
                            transforms: Default::default(),
                            alpha: 1.0,
                        })),
                        ..RunProps::default()
                    },
                    ..ParaProps::default()
                }),
                levels: Default::default(),
            };
            let chain = TextChain {
                lists: vec![&text.list, &font_ref, &base],
                bodies: vec![&text.body],
            };
            return Some(chain.resolve(text, &self.theme(slide)));
        }
        let style = std::iter::once(shape)
            .chain(self.sources(slide, shape).iter())
            .find_map(|s| shape_props(s).and_then(|p| p.style.as_ref()));
        let font_ref = font_ref_list(style);
        let chain = self.text_chain(slide, shape, &font_ref);
        Some(chain.resolve(text, &self.theme(slide)))
    }
}

fn shape_props(shape: &Shape) -> Option<&ShapeProps> {
    match &shape.kind {
        ShapeKind::Shape { props }
        | ShapeKind::Connector { props }
        | ShapeKind::Picture { props, .. } => Some(props),
        _ => None,
    }
}

/// A shape's `p:style/a:fontRef` (`major`, `minor` or `none`, and a colour)
/// as a list style whose default paragraph gives them.
pub fn font_ref_list(style: Option<&ShapeStyle>) -> ListStyle {
    let Some((index, color)) = style.and_then(|s| s.font.as_ref()) else {
        return ListStyle::default();
    };
    let fonts: Option<[&str; 3]> = match index.as_str() {
        "major" => Some(["+mj-lt", "+mj-ea", "+mj-cs"]),
        "minor" => Some(["+mn-lt", "+mn-ea", "+mn-cs"]),
        _ => None,
    };
    let face = |i: usize| fonts.map(|f| f[i].to_string());
    ListStyle {
        default: Some(ParaProps {
            run: RunProps {
                latin: face(0),
                east_asian: face(1),
                complex: face(2),
                fill: color.clone().map(Fill::Solid),
                ..RunProps::default()
            },
            ..ParaProps::default()
        }),
        levels: Default::default(),
    }
}
