use std::collections::HashSet;

use crate::geometry::{Point, Rect, Size};
use crate::meta::Metadata;
use crate::style::{ShapeStyle, TextBoxStyle};
use crate::units::Length;

#[derive(Clone, Debug, PartialEq)]
pub struct TextBox {
    pub frame: Rect,
    pub text: String,
    pub style: TextBoxStyle,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Shape {
    pub frame: Rect,
    pub style: ShapeStyle,
    pub kind: ShapeKind,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum ShapeKind {
    Rectangle,
    Ellipse,
    Line,
}

#[derive(Clone, Debug, PartialEq)]
pub struct ImageElement {
    pub name: String,
    pub mime_type: String,
    pub data: Vec<u8>,
    pub frame: Rect,
    pub alt: String,
}

#[derive(Clone, Debug, PartialEq)]
pub enum SlideElement {
    TextBox(TextBox),
    Shape(Shape),
    Image(ImageElement),
}

/// A placeholder geometry definition on a slide layout (ODF
/// `<presentation:placeholder>` / OOXML `<p:ph>`).
#[derive(Clone, Debug, PartialEq)]
pub struct LayoutPlaceholder {
    /// Semantic ODF placeholder object kind (`"title"`, `"subtitle"`,
    /// `"outline"`, `"graphic"`, `"chart"`, `"table"`, `"object"`, `"footer"`,
    /// `"date-time"`, `"page-number"`).
    pub object: String,
    /// Optional OOXML placeholder index (`idx`).
    pub idx: Option<u32>,
    pub frame: Rect,
}

/// A named presentation slide layout (ODF `<style:presentation-page-layout>` /
/// OOXML `<p:sldLayout>`).
#[derive(Clone, Debug, PartialEq, Default)]
pub struct SlideLayout {
    pub name: String,
    pub display_name: String,
    pub placeholders: Vec<LayoutPlaceholder>,
}

/// A slide master page (ODF `<style:master-page>` / OOXML `<p:sldMaster>`
/// merged with any layout-level background or static elements).
#[derive(Clone, Debug, PartialEq, Default)]
pub struct SlideMaster {
    pub name: String,
    /// Optional hex background color (`"#RRGGBB"`).
    pub background: Option<String>,
    /// Static shapes, text boxes, and images drawn behind every slide that uses
    /// this master.
    pub elements: Vec<SlideElement>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Slide {
    pub name: String,
    pub elements: Vec<SlideElement>,
    pub notes: Vec<String>,
    /// Token lists harvested from chart parts (`<c:v>`, `<a:t>`) plus
    /// synthesized axis tick labels. The PDF/raster backends render
    /// each token as its own positioned text-show operator so
    /// `pdftotext` and pixel-diff tools see the same content the
    /// LibreOffice chart engine would draw.
    pub chart_tokens: Vec<Vec<String>>,
    /// Name of the [`SlideMaster`] in [`Presentation::masters`] applied to this
    /// slide. An empty string selects `"Default"`.
    pub master_name: String,
    /// Optional name of the [`SlideLayout`] in [`Presentation::layouts`]
    /// applied to this slide.
    pub layout_name: Option<String>,
    /// Optional per-slide hex background fill override (`"#RRGGBB"`).
    pub background: Option<String>,
}

impl Default for Slide {
    fn default() -> Self {
        Self {
            name: "Slide".to_string(),
            elements: Vec::new(),
            notes: Vec::new(),
            chart_tokens: Vec::new(),
            master_name: String::new(),
            layout_name: None,
            background: None,
        }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct Presentation {
    pub meta: Metadata,
    pub page_size: Size,
    pub slides: Vec<Slide>,
    /// Slide masters defining backgrounds and shared master shapes/textboxes.
    pub masters: Vec<SlideMaster>,
    /// Named slide layouts defining placeholder geometry.
    pub layouts: Vec<SlideLayout>,
}

impl Default for Presentation {
    fn default() -> Self {
        Self {
            meta: Metadata::default(),
            page_size: Size::new(Length::mm(280.0), Length::mm(157.5)),
            slides: Vec::new(),
            masters: Vec::new(),
            layouts: Vec::new(),
        }
    }
}

impl Presentation {
    pub fn new(title: impl Into<String>) -> Self {
        Self {
            meta: Metadata::titled(title),
            ..Self::default()
        }
    }

    pub fn title_slide(title: &str, subtitle: &str) -> Slide {
        Slide {
            name: title.to_string(),
            elements: vec![
                SlideElement::TextBox(TextBox {
                    frame: Rect::new(
                        Length::mm(20.0),
                        Length::mm(25.0),
                        Length::mm(220.0),
                        Length::mm(25.0),
                    ),
                    text: title.to_string(),
                    style: TextBoxStyle::default(),
                }),
                SlideElement::TextBox(TextBox {
                    frame: Rect::new(
                        Length::mm(20.0),
                        Length::mm(60.0),
                        Length::mm(220.0),
                        Length::mm(15.0),
                    ),
                    text: subtitle.to_string(),
                    style: TextBoxStyle::default(),
                }),
            ],
            ..Slide::default()
        }
    }

    /// Look up the [`SlideMaster`] referenced by `slide`, falling back to
    /// `"Default"` when `slide.master_name` is empty.
    pub fn master_for_slide(&self, slide: &Slide) -> Option<&SlideMaster> {
        let target = if slide.master_name.is_empty() {
            "Default"
        } else {
            slide.master_name.as_str()
        };
        self.masters.iter().find(|master| master.name == target)
    }

    /// Resolve the effective background fill color (`"#RRGGBB"`) for `slide`,
    /// preferring a slide-specific override over its master's background.
    pub fn effective_background<'a>(&'a self, slide: &'a Slide) -> Option<&'a str> {
        slide
            .background
            .as_deref()
            .filter(|s| !s.trim().is_empty())
            .or_else(|| {
                self.master_for_slide(slide)
                    .and_then(|master| master.background.as_deref())
                    .filter(|s| !s.trim().is_empty())
            })
    }

    pub fn embedded_images(&self) -> Vec<(String, String, Vec<u8>)> {
        let mut images = Vec::new();
        let mut seen = HashSet::new();
        for master in &self.masters {
            for element in &master.elements {
                if let SlideElement::Image(image) = element {
                    if seen.insert(image.name.clone()) {
                        images.push((
                            image.name.clone(),
                            image.mime_type.clone(),
                            image.data.clone(),
                        ));
                    }
                }
            }
        }
        for slide in &self.slides {
            for element in &slide.elements {
                if let SlideElement::Image(image) = element {
                    if seen.insert(image.name.clone()) {
                        images.push((
                            image.name.clone(),
                            image.mime_type.clone(),
                            image.data.clone(),
                        ));
                    }
                }
            }
        }
        images
    }
}

#[allow(dead_code)]
fn _origin() -> Point {
    Point::new(Length::mm(0.0), Length::mm(0.0))
}
