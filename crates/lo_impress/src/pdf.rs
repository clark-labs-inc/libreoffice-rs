//! PDF export of a `Presentation`.
//!
//! Each slide is rendered onto its own page using the shared pure-Rust
//! PDF canvas. The renderer now respects shape fill/stroke colors,
//! textbox padding/backgrounds, and wraps textbox content to the frame.

use lo_core::{PdfDocument, PdfFont, Presentation, Result, ShapeKind, SlideElement, TextBoxStyle};

use crate::chart::render_chart_rows_pdf;

/// Render the presentation to PDF bytes.
///
/// # Panics
///
/// Panics if the presentation contains Unicode text that no installed font can
/// preserve. Prefer [`try_to_pdf`] or [`crate::save_as`] when handling
/// untrusted or arbitrary documents.
pub fn to_pdf(presentation: &Presentation) -> Vec<u8> {
    try_to_pdf(presentation)
        .expect("PDF text contains Unicode that no installed font can preserve")
}

/// Fallible PDF export used by conversion APIs that must reject Unicode text
/// when no installed font can preserve every character.
pub fn try_to_pdf(presentation: &Presentation) -> Result<Vec<u8>> {
    let slide_w = presentation.page_size.width.as_pt().max(320.0);
    let slide_h = presentation.page_size.height.as_pt().max(180.0);
    let mut pdf = PdfDocument::new();

    if presentation.slides.is_empty() {
        let page_index = pdf.add_page(slide_w, slide_h);
        if let Ok(page) = pdf.page_mut(page_index) {
            page.rect_fill_rgb(0.0, 0.0, slide_w, slide_h, 1.0, 1.0, 1.0);
            page.text(24.0, slide_h - 32.0, 24.0, PdfFont::HelveticaBold, &presentation.meta.title);
        }
        return pdf.try_finish();
    }

    // Cache decoded PDF image XObject names by raw image bytes across the entire
    // deck so slide-master logos/backgrounds and repeated slide images are decoded
    // and embedded once instead of once per slide.
    let mut image_cache: std::collections::HashMap<&[u8], Option<String>> =
        std::collections::HashMap::new();

    for slide in &presentation.slides {
        let page_index = pdf.add_page(slide_w, slide_h);
        let master_elements: &[SlideElement] = presentation
            .master_for_slide(slide)
            .map(|m| m.elements.as_slice())
            .unwrap_or(&[]);
        let master_picture_resources =
            resolve_picture_resources(&mut pdf, master_elements, &mut image_cache);
        let picture_resources =
            resolve_picture_resources(&mut pdf, &slide.elements, &mut image_cache);
        let bg_rgb = presentation
            .effective_background(slide)
            .and_then(parse_color)
            .unwrap_or((1.0, 1.0, 1.0));
        let page = pdf.page_mut(page_index)?;
        page.rect_fill_rgb(0.0, 0.0, slide_w, slide_h, bg_rgb.0, bg_rgb.1, bg_rgb.2);

        for (elements, resources) in [
            (master_elements, master_picture_resources.as_slice()),
            (slide.elements.as_slice(), picture_resources.as_slice()),
        ] {
            for (element_index, element) in elements.iter().enumerate() {
                match element {
                    SlideElement::TextBox(text_box) => {
                        render_text_box(page, slide_h, text_box);
                    }
                    SlideElement::Shape(shape) => {
                        let x = shape.frame.origin.x.as_pt();
                        let y_top = shape.frame.origin.y.as_pt();
                        let w = shape.frame.size.width.as_pt().max(1.0);
                        let h = shape.frame.size.height.as_pt().max(0.75);
                        let y_bottom = slide_h - y_top - h;
                        let fill = parse_color(&shape.style.fill);
                        let stroke = parse_color(&shape.style.stroke);
                        let stroke_width =
                            (shape.style.stroke_width_mm as f32 * 72.0 / 25.4).max(0.75);
                        page.line_width(stroke_width);
                        match shape.kind {
                            ShapeKind::Rectangle => match (fill, stroke) {
                                (Some(f), Some(s)) => {
                                    page.rect_fill_stroke_rgb(x, y_bottom, w, h, f, s);
                                }
                                (Some(f), None) => {
                                    page.rect_fill_rgb(x, y_bottom, w, h, f.0, f.1, f.2);
                                }
                                (None, Some(s)) => {
                                    page.rect_stroke_rgb(x, y_bottom, w, h, s.0, s.1, s.2);
                                }
                                (None, None) => {}
                            },
                            ShapeKind::Ellipse => {
                                let f = fill.unwrap_or((1.0, 1.0, 1.0));
                                let s = stroke.unwrap_or(f);
                                page.ellipse_fill_stroke_rgb(
                                    x + w / 2.0,
                                    y_bottom + h / 2.0,
                                    w / 2.0,
                                    h / 2.0,
                                    f,
                                    s,
                                );
                            }
                            ShapeKind::Line => {
                                let s = stroke.unwrap_or((0.0, 0.0, 0.0));
                                page.line_rgb(
                                    x,
                                    slide_h - y_top,
                                    x + w,
                                    slide_h - y_top - h,
                                    s.0,
                                    s.1,
                                    s.2,
                                );
                            }
                        }
                        page.line_width(1.0);
                    }
                    SlideElement::Image(image) => {
                        if let Some(resource) = &resources[element_index] {
                            let width = image.frame.size.width.as_pt();
                            let height = image.frame.size.height.as_pt();
                            page.image(
                                resource,
                                image.frame.origin.x.as_pt(),
                                slide_h - image.frame.origin.y.as_pt() - height,
                                width,
                                height,
                            );
                        }
                    }
                }
            }
        }

        if !slide.chart_tokens.is_empty() {
            render_chart_rows_pdf(page, slide_h, slide_w, &slide.chart_tokens);
        }
    }

    pdf.try_finish()
}

fn resolve_picture_resources<'a>(
    pdf: &mut PdfDocument,
    elements: &'a [SlideElement],
    image_cache: &mut std::collections::HashMap<&'a [u8], Option<String>>,
) -> Vec<Option<String>> {
    elements
        .iter()
        .map(|element| {
            let SlideElement::Image(picture) = element else {
                return None;
            };
            if let Some(cached) = image_cache.get(picture.data.as_slice()) {
                return cached.clone();
            }
            let resource = crate::pictures::decode(&picture.data)
                .ok()
                .and_then(|pixels| {
                    if picture.data.starts_with(&[0xff, 0xd8, 0xff]) {
                        Some(pdf.add_jpeg_image(
                            pixels.width(),
                            pixels.height(),
                            picture.data.clone(),
                        ))
                    } else {
                        pdf.add_rgba_image(pixels.width(), pixels.height(), pixels.as_raw())
                            .ok()
                    }
                });
            image_cache.insert(picture.data.as_slice(), resource.clone());
            resource
        })
        .collect()
}

fn render_text_box(page: &mut lo_core::PdfPage, slide_h: f32, text_box: &lo_core::TextBox) {
    let x = text_box.frame.origin.x.as_pt();
    let y_top = text_box.frame.origin.y.as_pt();
    let w = text_box.frame.size.width.as_pt().max(16.0);
    let h = text_box.frame.size.height.as_pt().max(10.0);
    let y_bottom = slide_h - y_top - h;
    let style = &text_box.style;
    let padding = style.padding.as_pt().min(h * 0.12).min(4.0).max(1.0);
    if let Some(background) = parse_color(&style.background) {
        page.rect_fill_rgb(x, y_bottom, w, h, background.0, background.1, background.2);
    }
    let (default_font, default_size) =
        pick_text_box_font(text_box.text.lines().next().unwrap_or(""), y_top, h);
    let font = if style.bold {
        PdfFont::HelveticaBold
    } else if style.font_size_pt.is_some() {
        PdfFont::Helvetica
    } else {
        default_font
    };
    let mut size = style
        .font_size_pt
        .filter(|v| v.is_finite() && *v > 0.0)
        .map(|v| v.clamp(6.0, 96.0))
        .unwrap_or(default_size);
    let color = parse_color(&style.foreground).unwrap_or((0.0, 0.0, 0.0));
    let avail_w = (w - padding * 2.0).max(12.0);
    let avail_h = (h - padding * 2.0).max(6.0);
    let mut lines = wrap_text_lines(&text_box.text, avail_w, size);
    // Shrink font size smoothly when wrapped text would otherwise clip out of
    // compact text boxes (e.g. 8-12pt labels, captions, or multi-bullet cards).
    while size > 6.5 {
        let needed_h = lines.len() as f32 * size * 1.15;
        if needed_h <= avail_h + size * 0.35 {
            break;
        }
        size = (size * 0.88).max(6.5);
        lines = wrap_text_lines(&text_box.text, avail_w, size);
    }
    let line_step = size * 1.15;
    let mut line_y = (slide_h - y_top - padding - size * 0.85).max(y_bottom);
    for (idx, line) in lines.iter().enumerate() {
        if idx > 0 && line_y < y_bottom - size * 0.25 {
            break;
        }
        page.text_rgb(x + padding, line_y, size, font, line, color.0, color.1, color.2);
        line_y -= line_step;
    }
}

fn pick_text_box_font(first_line: &str, y_top: f32, height: f32) -> (PdfFont, f32) {
    if height < 24.0 {
        let fitted = (height * 0.68).clamp(7.0, 14.0);
        return (PdfFont::Helvetica, fitted);
    }
    if y_top < 70.0 && height >= 36.0 && height <= 115.0 && first_line.chars().count() <= 80 {
        (PdfFont::HelveticaBold, 26.0)
    } else {
        (PdfFont::Helvetica, 16.0)
    }
}

fn approx_text_width(text: &str, font_size: f32) -> f32 {
    let mut units = 0.0f32;
    for ch in text.chars() {
        units += match ch {
            ' ' => 0.28,
            'i' | 'l' | 'I' | '!' | '|' | '.' | ',' | ':' | ';' | '\'' | '`' => 0.28,
            'f' | 'j' | 'r' | 't' | '(' | ')' | '[' | ']' | '-' => 0.34,
            'm' | 'w' | 'M' | 'W' | '@' | '%' => 0.82,
            c if c.is_ascii_uppercase() => 0.66,
            _ => 0.54,
        };
    }
    units * font_size
}

fn wrap_text_lines(text: &str, width: f32, font_size: f32) -> Vec<String> {
    let max_width = width.max(font_size * 4.0);
    let mut out = Vec::new();
    for raw_line in text.split('\n') {
        let mut current = String::new();
        for word in raw_line.split_whitespace() {
            let candidate = if current.is_empty() {
                word.to_string()
            } else {
                format!("{current} {word}")
            };
            if approx_text_width(&candidate, font_size) <= max_width {
                current = candidate;
            } else {
                if !current.is_empty() {
                    out.push(current);
                }
                current = word.to_string();
            }
        }
        if !current.is_empty() {
            out.push(current);
        } else if raw_line.is_empty() {
            out.push(String::new());
        }
    }
    if out.is_empty() {
        out.push(String::new());
    }
    out
}

fn parse_color(input: &str) -> Option<(f32, f32, f32)> {
    let trimmed = input.trim().trim_start_matches('#');
    if trimmed.len() != 6 {
        return None;
    }
    let r = u8::from_str_radix(&trimmed[0..2], 16).ok()? as f32 / 255.0;
    let g = u8::from_str_radix(&trimmed[2..4], 16).ok()? as f32 / 255.0;
    let b = u8::from_str_radix(&trimmed[4..6], 16).ok()? as f32 / 255.0;
    Some((r, g, b))
}

#[allow(dead_code)]
fn _style(_style: &TextBoxStyle) {}
