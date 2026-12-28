//! PDF export of a `Presentation`.
//!
//! Each slide is rendered onto its own page using the shared pure-Rust
//! PDF canvas. Respects shape geometry/fill/stroke, textbox shapes/insets,
//! RTL/BiDi alignment, vertical anchoring, and real shaped font metrics.

use lo_core::{
    contains_rtl_char, measure_pdf_text_width, Alignment, PdfDocument, PdfFont, PdfTextAlign,
    Presentation, Result, ShapeKind, SlideElement, TextBoxShape, TextBoxStyle, VerticalAlignment,
};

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
            page.text(
                24.0,
                slide_h - 32.0,
                24.0,
                PdfFont::HelveticaBold,
                &presentation.meta.title,
            );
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
                        let raw_w = shape.frame.size.width.as_pt();
                        let raw_h = shape.frame.size.height.as_pt();
                        let fill = parse_color(&shape.style.fill);
                        let stroke = parse_color(&shape.style.stroke);
                        let stroke_width =
                            (shape.style.stroke_width_mm as f32 * 72.0 / 25.4).max(0.75);
                        page.line_width(stroke_width);
                        match shape.kind {
                            ShapeKind::Rectangle => {
                                let w = raw_w.max(1.0);
                                let h = raw_h.max(0.75);
                                let y_bottom = slide_h - y_top - h;
                                match (fill, stroke) {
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
                                }
                            }
                            ShapeKind::Ellipse => {
                                let w = raw_w.max(1.0);
                                let h = raw_h.max(1.0);
                                let y_bottom = slide_h - y_top - h;
                                let cx = x + w / 2.0;
                                let cy = y_bottom + h / 2.0;
                                match (fill, stroke) {
                                    (Some(f), Some(s)) => {
                                        page.ellipse_fill_stroke_rgb(cx, cy, w / 2.0, h / 2.0, f, s);
                                    }
                                    (Some(f), None) => {
                                        page.ellipse_fill_rgb(
                                            cx,
                                            cy,
                                            w / 2.0,
                                            h / 2.0,
                                            f.0,
                                            f.1,
                                            f.2,
                                        );
                                    }
                                    (None, Some(s)) => {
                                        page.ellipse_stroke_rgb(
                                            cx,
                                            cy,
                                            w / 2.0,
                                            h / 2.0,
                                            s.0,
                                            s.1,
                                            s.2,
                                        );
                                    }
                                    (None, None) => {}
                                }
                            }
                            ShapeKind::Line => {
                                if let Some(s) = stroke {
                                    page.line_rgb(
                                        x,
                                        slide_h - y_top,
                                        x + raw_w,
                                        slide_h - y_top - raw_h,
                                        s.0,
                                        s.1,
                                        s.2,
                                    );
                                }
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
    let w = text_box.frame.size.width.as_pt().max(12.0);
    let h = text_box.frame.size.height.as_pt().max(10.0);
    let y_bottom = slide_h - y_top - h;
    let style = &text_box.style;

    let (pad_l, pad_r, pad_t, pad_b) = match style.insets_pt {
        Some((l, r, t, b)) => (l, r, t, b),
        None => {
            let p = style.padding.as_pt().min(h * 0.12).min(4.0).max(1.0);
            (p, p, p, p)
        }
    };

    let background = parse_color(&style.background);
    let stroke = parse_color(&style.stroke);
    if background.is_some() || stroke.is_some() {
        let stroke_w = style.stroke_width_pt.max(0.5);
        if stroke.is_some() {
            page.line_width(stroke_w);
        }
        match style.shape {
            TextBoxShape::Rectangle => match (background, stroke) {
                (Some(bg), Some(st)) => page.rect_fill_stroke_rgb(x, y_bottom, w, h, bg, st),
                (Some(bg), None) => page.rect_fill_rgb(x, y_bottom, w, h, bg.0, bg.1, bg.2),
                (None, Some(st)) => page.rect_stroke_rgb(x, y_bottom, w, h, st.0, st.1, st.2),
                (None, None) => {}
            },
            TextBoxShape::Ellipse => {
                let cx = x + w * 0.5;
                let cy = y_bottom + h * 0.5;
                match (background, stroke) {
                    (Some(bg), Some(st)) => {
                        page.ellipse_fill_stroke_rgb(cx, cy, w * 0.5, h * 0.5, bg, st)
                    }
                    (Some(bg), None) => {
                        page.ellipse_fill_rgb(cx, cy, w * 0.5, h * 0.5, bg.0, bg.1, bg.2)
                    }
                    (None, Some(st)) => {
                        page.ellipse_stroke_rgb(cx, cy, w * 0.5, h * 0.5, st.0, st.1, st.2)
                    }
                    (None, None) => {}
                }
            }
        }
        if stroke.is_some() {
            page.line_width(1.0);
        }
    }

    let (default_font, default_size) =
        pick_text_box_font(text_box.text.lines().next().unwrap_or(""), y_top, h);
    let font = match (style.bold, style.italic) {
        (true, true) => PdfFont::HelveticaBoldOblique,
        (true, false) => PdfFont::HelveticaBold,
        (false, true) => PdfFont::HelveticaOblique,
        (false, false) => {
            if style.font_size_pt.is_some() {
                PdfFont::Helvetica
            } else {
                default_font
            }
        }
    };
    let mut size = style
        .font_size_pt
        .filter(|v| v.is_finite() && *v > 0.0)
        .map(|v| v.clamp(6.0, 96.0))
        .unwrap_or(default_size);
    let color = parse_color(&style.foreground).unwrap_or((0.0, 0.0, 0.0));
    let avail_w = (w - pad_l - pad_r).max(8.0);
    let avail_h = (h - pad_t - pad_b).max(6.0);
    let line_mult = style.line_spacing.unwrap_or(1.18).clamp(1.0, 2.2);
    let rtl_hint = style.rtl;

    let mut wrapped = wrap_paragraphs(&text_box.text, avail_w, size, font, rtl_hint);
    while size > 6.5 {
        let total_h = measure_wrapped_height(&wrapped, size, line_mult, style.space_after_pt);
        let max_line_w = wrapped
            .iter()
            .flat_map(|p| p.iter())
            .map(|line| measure_pdf_text_width(line, size, font, rtl_hint))
            .fold(0.0f32, f32::max);
        let fits_h = total_h <= avail_h + size * 0.35;
        let fits_w = max_line_w <= avail_w + 1.5;
        if fits_h && fits_w {
            break;
        }
        size = (size * 0.90).max(6.5);
        wrapped = wrap_paragraphs(&text_box.text, avail_w, size, font, rtl_hint);
    }

    let line_step = size * line_mult;
    let total_h = measure_wrapped_height(&wrapped, size, line_mult, style.space_after_pt);

    let mut line_y = match style.vertical_alignment {
        VerticalAlignment::Top => slide_h - y_top - pad_t - size * 0.82,
        VerticalAlignment::Middle => {
            let block_top = y_bottom + pad_b + (avail_h + total_h) * 0.5;
            block_top - size * 0.82
        }
        VerticalAlignment::Bottom => y_bottom + pad_b + total_h - size * 0.82,
    };
    line_y = line_y.max(y_bottom + pad_b);

    let is_compact_badge = style.shape == TextBoxShape::Ellipse
        && text_box.text.chars().count() <= 4
        && (w - h).abs() <= 4.0;
    let effective_align = if is_compact_badge {
        PdfTextAlign::Center
    } else {
        match style.alignment {
            Alignment::Start => {
                if rtl_hint == Some(true) {
                    PdfTextAlign::Right
                } else {
                    PdfTextAlign::Left
                }
            }
            Alignment::Center => PdfTextAlign::Center,
            Alignment::End => PdfTextAlign::Right,
            Alignment::Justify => {
                if rtl_hint == Some(true) || contains_rtl_char(&text_box.text) {
                    PdfTextAlign::Right
                } else {
                    PdfTextAlign::Left
                }
            }
        }
    };

    let anchor_x = match effective_align {
        PdfTextAlign::Left => x + pad_l,
        PdfTextAlign::Center => x + pad_l + avail_w * 0.5,
        PdfTextAlign::Right => x + w - pad_r,
    };

    let mut rendered_lines = 0usize;
    for (p_idx, para_lines) in wrapped.iter().enumerate() {
        if p_idx > 0 && style.space_after_pt > 0.0 {
            line_y -= style.space_after_pt;
        }
        for line in para_lines {
            if rendered_lines > 0 && line_y < y_bottom - size * 0.25 {
                return;
            }
            if !line.is_empty() {
                page.text_aligned_rgb(
                    anchor_x,
                    line_y,
                    size,
                    font,
                    line,
                    color.0,
                    color.1,
                    color.2,
                    effective_align,
                    rtl_hint,
                );
            }
            line_y -= line_step;
            rendered_lines += 1;
        }
    }
}

fn measure_wrapped_height(
    paragraphs: &[Vec<String>],
    size: f32,
    line_mult: f32,
    space_after_pt: f32,
) -> f32 {
    let line_count: usize = paragraphs.iter().map(Vec::len).sum();
    if line_count == 0 {
        return size;
    }
    let para_gaps = paragraphs.len().saturating_sub(1) as f32 * space_after_pt;
    (line_count as f32) * size * line_mult + para_gaps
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

fn wrap_paragraphs(
    text: &str,
    width: f32,
    font_size: f32,
    font: PdfFont,
    rtl_hint: Option<bool>,
) -> Vec<Vec<String>> {
    let max_width = width.max(font_size * 1.5);
    let mut paragraphs = Vec::new();
    for raw_line in text.split('\n') {
        let mut lines = Vec::new();
        let mut current = String::new();
        for word in raw_line.split_whitespace() {
            let candidate = if current.is_empty() {
                word.to_string()
            } else {
                format!("{current} {word}")
            };
            if measure_pdf_text_width(&candidate, font_size, font, rtl_hint) <= max_width {
                current = candidate;
            } else {
                if !current.is_empty() {
                    lines.push(current);
                }
                current = word.to_string();
            }
        }
        if !current.is_empty() {
            lines.push(current);
        } else if raw_line.is_empty() {
            lines.push(String::new());
        }
        if !lines.is_empty() {
            paragraphs.push(lines);
        }
    }
    if paragraphs.is_empty() {
        paragraphs.push(vec![String::new()]);
    }
    paragraphs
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
