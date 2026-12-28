use lo_core::{parse_hex_color, Presentation, RasterImage, Rgba, ShapeKind, SlideElement};

use crate::chart::render_chart_rows_raster;

pub fn render_png_pages(presentation: &Presentation, dpi: u32) -> Vec<Vec<u8>> {
    render_pages(presentation, dpi)
        .into_iter()
        .map(|page| page.encode_png())
        .collect()
}

pub fn render_jpeg_pages(presentation: &Presentation, dpi: u32, quality: u8) -> Vec<Vec<u8>> {
    render_pages(presentation, dpi)
        .into_iter()
        .map(|page| page.encode_jpeg(quality))
        .collect()
}

pub fn render_pages(presentation: &Presentation, dpi: u32) -> Vec<RasterImage> {
    let width = mm_to_px(presentation.page_size.width.as_mm(), dpi).max(320) as u32;
    let height = mm_to_px(presentation.page_size.height.as_mm(), dpi).max(180) as u32;
    let mut pages = Vec::new();
    for slide in &presentation.slides {
        let bg = presentation
            .effective_background(slide)
            .map(|hex| parse_hex_color(hex, Rgba::WHITE))
            .unwrap_or(Rgba::WHITE);
        let mut page = RasterImage::new(width, height, bg);
        let master_elements: &[SlideElement] = presentation
            .master_for_slide(slide)
            .map(|m| m.elements.as_slice())
            .unwrap_or(&[]);
        for element in master_elements.iter().chain(slide.elements.iter()) {
            match element {
                SlideElement::TextBox(text_box) => {
                    let x = mm_to_px(text_box.frame.origin.x.as_mm(), dpi);
                    let y = mm_to_px(text_box.frame.origin.y.as_mm(), dpi);
                    let w = mm_to_px(text_box.frame.size.width.as_mm(), dpi).max(20);
                    let h = mm_to_px(text_box.frame.size.height.as_mm(), dpi).max(18);
                    let bg = if text_box.style.background.trim().is_empty() {
                        Rgba::rgba(255, 255, 255, 0)
                    } else {
                        parse_hex_color(&text_box.style.background, Rgba::rgba(245, 245, 245, 255))
                    };
                    if bg.a > 0 {
                        if text_box.style.shape == lo_core::TextBoxShape::Ellipse {
                            page.fill_ellipse(x + w / 2, y + h / 2, w / 2, h / 2, bg);
                        } else {
                            page.fill_rect(x, y, w, h, bg);
                        }
                    }
                    if !text_box.style.stroke.trim().is_empty() {
                        let st = parse_hex_color(&text_box.style.stroke, Rgba::rgba(190, 190, 190, 255));
                        let st_w = ((text_box.style.stroke_width_pt / 72.0) * dpi as f32)
                            .round()
                            .max(1.0) as i32;
                        if text_box.style.shape == lo_core::TextBoxShape::Ellipse {
                            page.stroke_ellipse(x + w / 2, y + h / 2, w / 2, h / 2, st_w, st);
                        } else {
                            page.stroke_rect(x, y, w, h, st_w, st);
                        }
                    }
                    let fg = if text_box.style.foreground.trim().is_empty() {
                        Rgba::BLACK
                    } else {
                        parse_hex_color(&text_box.style.foreground, Rgba::BLACK)
                    };
                    let pad = mm_to_px(text_box.style.padding.as_mm(), dpi).max(4);
                    let font_px = text_box
                        .style
                        .font_size_pt
                        .filter(|v| v.is_finite() && *v > 0.0)
                        .map(|pt| ((pt / 72.0) * dpi as f32).round().clamp(8.0, 96.0) as i32)
                        .unwrap_or(if h > 60 { 16 } else if h > 28 { 14 } else { 12 });
                    let lines = wrap_text(&page, &text_box.text, font_px, w - pad * 2);
                    let mut ty = y + pad;
                    for line in lines.into_iter().take(((h - pad * 2) / (font_px + 3)).max(1) as usize) {
                        page.draw_text(x + pad, ty, font_px, fg, &line, text_box.style.bold);
                        ty += font_px + 3;
                    }
                }
                SlideElement::Shape(shape) => {
                    let x = mm_to_px(shape.frame.origin.x.as_mm(), dpi);
                    let y = mm_to_px(shape.frame.origin.y.as_mm(), dpi);
                    let w = mm_to_px(shape.frame.size.width.as_mm(), dpi).max(2);
                    let h = mm_to_px(shape.frame.size.height.as_mm(), dpi).max(2);
                    let fill = parse_hex_color(&shape.style.fill, Rgba::rgba(240, 240, 240, 255));
                    let has_stroke = !shape.style.stroke.trim().is_empty();
                    let stroke = parse_hex_color(&shape.style.stroke, Rgba::rgba(100, 100, 100, 255));
                    let line_w = mm_to_px(shape.style.stroke_width_mm.max(1) as f32, dpi).max(1);
                    match shape.kind {
                        ShapeKind::Rectangle => {
                            if !shape.style.fill.trim().is_empty() {
                                page.fill_rect(x, y, w, h, fill);
                            }
                            if has_stroke {
                                page.stroke_rect(x, y, w, h, line_w, stroke);
                            }
                        }
                        ShapeKind::Ellipse => {
                            if !shape.style.fill.trim().is_empty() {
                                page.fill_ellipse(x + w / 2, y + h / 2, w / 2, h / 2, fill);
                            }
                            if has_stroke {
                                page.stroke_ellipse(x + w / 2, y + h / 2, w / 2, h / 2, line_w, stroke);
                            }
                        }
                        ShapeKind::Line => {
                            if has_stroke {
                                let raw_w = mm_to_px(shape.frame.size.width.as_mm(), dpi);
                                let raw_h = mm_to_px(shape.frame.size.height.as_mm(), dpi);
                                page.draw_line(x, y, x + raw_w, y + raw_h, line_w, stroke);
                            }
                        }
                    }
                }
                SlideElement::Image(image) => crate::pictures::paint(&mut page, image, dpi),
            }
        }
        if !slide.chart_tokens.is_empty() {
            render_chart_rows_raster(&mut page, dpi, &slide.chart_tokens);
        }
        pages.push(page);
    }
    pages
}

fn wrap_text(canvas: &RasterImage, text: &str, font_px: i32, max_width: i32) -> Vec<String> {
    let mut lines = Vec::new();
    for paragraph in text.lines() {
        let mut current = String::new();
        for word in paragraph.split_whitespace() {
            let candidate = if current.is_empty() { word.to_string() } else { format!("{} {}", current, word) };
            if !current.is_empty() && canvas.measure_text(&candidate, font_px) > max_width {
                lines.push(current);
                current = word.to_string();
            } else {
                current = candidate;
            }
        }
        if !current.is_empty() {
            lines.push(current);
        }
    }
    if lines.is_empty() {
        lines.push(String::new());
    }
    lines
}

fn mm_to_px(mm: f32, dpi: u32) -> i32 {
    ((mm / 25.4) * dpi as f32).round() as i32
}
