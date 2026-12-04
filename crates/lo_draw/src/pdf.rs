//! PDF export of a `Drawing`. Each page is summarized as text lines.

use lo_core::{try_write_text_pdf, units::Length, DrawElement, Drawing, Result, ShapeKind};

/// Render the drawing to PDF bytes.
///
/// # Panics
///
/// Panics if the drawing contains Unicode text that no installed font can
/// preserve. Prefer [`try_to_pdf`] or [`crate::save_as`] when handling
/// untrusted or arbitrary documents.
pub fn to_pdf(drawing: &Drawing) -> Vec<u8> {
    try_to_pdf(drawing)
        .expect("PDF text contains Unicode that no installed font can preserve")
}

/// Fallible PDF export used by conversion APIs that must reject Unicode text
/// when no installed font can preserve every character.
pub fn try_to_pdf(drawing: &Drawing) -> Result<Vec<u8>> {
    let mut lines = Vec::new();
    lines.push(drawing.meta.title.clone());
    lines.push(String::new());
    for (idx, page) in drawing.pages.iter().enumerate() {
        lines.push(format!("Page {} — {}", idx + 1, page.name));
        for element in &page.elements {
            match element {
                DrawElement::TextBox(tb) => {
                    for line in tb.text.lines() {
                        lines.push(format!("  text: {line}"));
                    }
                }
                DrawElement::Shape(shape) => {
                    let kind = match shape.kind {
                        ShapeKind::Rectangle => "rect",
                        ShapeKind::Ellipse => "ellipse",
                        ShapeKind::Line => "line",
                    };
                    lines.push(format!(
                        "  shape: {kind} {}x{}",
                        shape.frame.size.width, shape.frame.size.height
                    ));
                }
                DrawElement::Image(image) => lines.push(format!("  image: {}", image.alt)),
            }
        }
        lines.push(String::new());
    }
    try_write_text_pdf(&lines, Length::pt(842.0), Length::pt(595.0))
}
