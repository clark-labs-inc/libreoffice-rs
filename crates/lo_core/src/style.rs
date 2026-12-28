use crate::units::Length;

#[derive(Clone, Debug, PartialEq, Eq)]
pub enum Alignment {
    Start,
    Center,
    End,
    Justify,
}

impl Default for Alignment {
    fn default() -> Self {
        Self::Start
    }
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct TextStyle {
    pub font_family: String,
    pub font_size_pt: u16,
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub color: String,
    pub background: String,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ParagraphStyle {
    pub alignment: Alignment,
    pub margin_top_mm: u16,
    pub margin_bottom_mm: u16,
    pub margin_left_mm: u16,
    pub margin_right_mm: u16,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct PageStyle {
    pub width_mm: u16,
    pub height_mm: u16,
    pub margin_mm: u16,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct CellStyle {
    pub format_code: String,
    pub background: String,
    pub foreground: String,
    pub alignment: Alignment,
}

#[derive(Clone, Debug, Default, PartialEq, Eq)]
pub struct ShapeStyle {
    pub fill: String,
    pub stroke: String,
    pub stroke_width_mm: u16,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum VerticalAlignment {
    #[default]
    Top,
    Middle,
    Bottom,
}

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub enum TextBoxShape {
    #[default]
    Rectangle,
    Ellipse,
}

#[derive(Clone, Debug, PartialEq)]
pub struct TextBoxStyle {
    pub padding: Length,
    pub background: String,
    pub foreground: String,
    pub font_size_pt: Option<f32>,
    pub bold: bool,
    pub italic: bool,
    pub alignment: Alignment,
    pub vertical_alignment: VerticalAlignment,
    pub rtl: Option<bool>,
    pub stroke: String,
    pub stroke_width_pt: f32,
    pub shape: TextBoxShape,
    /// Optional explicit per-side inner text insets in points `(left, right, top, bottom)`.
    pub insets_pt: Option<(f32, f32, f32, f32)>,
    /// Optional line-height multiplier (e.g., `1.0`, `1.2`).
    pub line_spacing: Option<f32>,
    /// Extra vertical spacing (in points) added after each paragraph.
    pub space_after_pt: f32,
}

impl Default for TextBoxStyle {
    fn default() -> Self {
        Self {
            padding: Length::mm(1.5),
            background: String::new(),
            foreground: String::new(),
            font_size_pt: None,
            bold: false,
            italic: false,
            alignment: Alignment::Start,
            vertical_alignment: VerticalAlignment::Top,
            rtl: None,
            stroke: String::new(),
            stroke_width_pt: 0.0,
            shape: TextBoxShape::Rectangle,
            insets_pt: None,
            line_spacing: None,
            space_after_pt: 0.0,
        }
    }
}
