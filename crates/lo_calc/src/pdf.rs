//! Multi-page tabular PDF export of a `Workbook`.
//!
//! Each sheet is laid out on landscape A4 pages with auto-sized columns,
//! cell text wrapping, banner-row spanning, shaded headers repeated across
//! page breaks, zebra striping, subtle gridlines, and right-aligned numbers.

use lo_core::{CellAddr, CellValue, PdfDocument, PdfFont, Result, Sheet, Workbook};

use crate::{evaluate_formula, Value};

const PAGE_W: f32 = 842.0; // Landscape A4 width (pt)
const PAGE_H: f32 = 595.0; // Landscape A4 height (pt)
const MARGIN_X: f32 = 34.0;
const MARGIN_TOP: f32 = 34.0;
const MARGIN_BOTTOM: f32 = 34.0;
const CELL_FONT_SIZE: f32 = 9.0;
const BANNER_FONT_SIZE: f32 = 11.0;
const LINE_HEIGHT: f32 = 12.0;
const CELL_PAD_X: f32 = 6.0;
const CELL_PAD_Y: f32 = 4.0;
const MIN_COL_WIDTH: f32 = 34.0;

#[derive(Clone, Debug)]
struct FormattedCell {
    text: String,
    numeric: bool,
}

#[derive(Clone, Debug)]
struct RowGrid {
    cells: Vec<FormattedCell>,
    is_banner: bool,
}

fn format_number(n: f64) -> String {
    if !n.is_finite() {
        return "#NUM!".to_string();
    }
    if (n - n.round()).abs() < 1e-9 && n.abs() < 1e15 {
        format!("{}", n.round() as i64)
    } else {
        let s = format!("{n:.6}");
        s.trim_end_matches('0').trim_end_matches('.').to_string()
    }
}

fn format_cell(sheet: &Sheet, value: &CellValue) -> FormattedCell {
    match value {
        CellValue::Empty => FormattedCell {
            text: String::new(),
            numeric: false,
        },
        CellValue::Number(n) => FormattedCell {
            text: format_number(*n),
            numeric: true,
        },
        CellValue::Text(t) => FormattedCell {
            text: t.clone(),
            numeric: false,
        },
        CellValue::Bool(b) => FormattedCell {
            text: if *b { "TRUE" } else { "FALSE" }.to_string(),
            numeric: false,
        },
        CellValue::Formula(formula) => match evaluate_formula(formula, sheet) {
            Ok(Value::Number(n)) => FormattedCell {
                text: format_number(n),
                numeric: true,
            },
            Ok(Value::Text(t)) => FormattedCell {
                text: t,
                numeric: false,
            },
            Ok(Value::Bool(b)) => FormattedCell {
                text: if b { "TRUE" } else { "FALSE" }.to_string(),
                numeric: false,
            },
            Ok(Value::Blank) => FormattedCell {
                text: String::new(),
                numeric: false,
            },
            _ => FormattedCell {
                text: "#ERR".to_string(),
                numeric: false,
            },
        },
        CellValue::Error(e) => FormattedCell {
            text: if e.is_empty() {
                "#ERR".to_string()
            } else {
                e.clone()
            },
            numeric: false,
        },
    }
}

fn approx_text_width(text: &str, size: f32) -> f32 {
    let mut units = 0.0f32;
    for ch in text.chars() {
        units += match ch {
            ' ' => 0.28,
            'i' | 'l' | 'I' | '!' | '|' | '.' | ',' | ':' | ';' | '\'' | '`' => 0.28,
            'f' | 'j' | 'r' | 't' | '(' | ')' | '[' | ']' | '-' => 0.34,
            'm' | 'w' | 'M' | 'W' | '@' | '%' => 0.84,
            c if c.is_ascii_uppercase() => 0.68,
            c if c.is_ascii() => 0.55,
            // CJK / full-width characters are roughly 1em wide
            _ => 0.95,
        };
    }
    units * size
}

fn wrap_cell_text(text: &str, max_width: f32, size: f32) -> Vec<String> {
    if text.is_empty() {
        return vec![String::new()];
    }
    let limit = max_width.max(size * 2.5);
    let mut lines = Vec::new();
    for raw_line in text.split('\n') {
        if raw_line.trim().is_empty() {
            lines.push(String::new());
            continue;
        }
        let mut current = String::new();
        for word in raw_line.split_whitespace() {
            let candidate = if current.is_empty() {
                word.to_string()
            } else {
                format!("{current} {word}")
            };
            if approx_text_width(&candidate, size) <= limit {
                current = candidate;
            } else {
                if !current.is_empty() {
                    lines.push(std::mem::take(&mut current));
                }
                if approx_text_width(word, size) <= limit {
                    current = word.to_string();
                } else {
                    // Break long unbroken token cleanly at character boundaries.
                    let mut chunk = String::new();
                    for ch in word.chars() {
                        let mut next = chunk.clone();
                        next.push(ch);
                        if !chunk.is_empty() && approx_text_width(&next, size) > limit {
                            lines.push(std::mem::take(&mut chunk));
                        }
                        chunk.push(ch);
                    }
                    current = chunk;
                }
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

fn build_sheet_grid(sheet: &Sheet) -> (Vec<RowGrid>, usize, Option<usize>) {
    let (max_row, max_col) = sheet.max_extent();
    let cols = (max_col as usize + 1).max(1);
    let mut rows = Vec::new();
    for row_idx in 0..=max_row {
        let mut cells = Vec::with_capacity(cols);
        let mut non_empty = 0usize;
        for col_idx in 0..cols {
            let cell = sheet
                .get(CellAddr::new(row_idx, col_idx as u32))
                .map(|c| format_cell(sheet, &c.value))
                .unwrap_or(FormattedCell {
                    text: String::new(),
                    numeric: false,
                });
            if !cell.text.trim().is_empty() {
                non_empty += 1;
            }
            cells.push(cell);
        }
        if non_empty == 0 {
            continue;
        }
        let is_banner = cols >= 2
            && non_empty == 1
            && !cells[0].text.trim().is_empty()
            && !cells[0].numeric
            && cells[0].text.chars().count() >= 18;
        rows.push(RowGrid { cells, is_banner });
    }
    // Trim trailing completely empty columns (ignoring banner rows).
    let mut used_cols = 1usize;
    for row in &rows {
        if row.is_banner {
            continue;
        }
        for (idx, cell) in row.cells.iter().enumerate() {
            if !cell.text.trim().is_empty() {
                used_cols = used_cols.max(idx + 1);
            }
        }
    }
    for row in &mut rows {
        row.cells.truncate(used_cols);
    }
    let header_row = rows
        .iter()
        .position(|r| !r.is_banner)
        .filter(|&idx| {
            rows[idx]
                .cells
                .iter()
                .filter(|c| !c.text.trim().is_empty())
                .count()
                >= 2
                || rows.len() > idx + 1
        });
    (rows, used_cols, header_row)
}

fn compute_column_widths(rows: &[RowGrid], cols: usize, available_width: f32) -> Vec<f32> {
    let mut min_w = vec![MIN_COL_WIDTH; cols];
    let mut pref_w = vec![MIN_COL_WIDTH; cols];
    for row in rows {
        if row.is_banner {
            continue;
        }
        for (col, cell) in row.cells.iter().enumerate() {
            if cell.text.is_empty() {
                continue;
            }
            let longest_word = cell
                .text
                .split_whitespace()
                .map(|w| approx_text_width(w, CELL_FONT_SIZE))
                .fold(0.0f32, f32::max);
            let full_w = approx_text_width(&cell.text, CELL_FONT_SIZE);
            let cell_min = (longest_word + CELL_PAD_X * 2.0 + 4.0)
                .clamp(MIN_COL_WIDTH, available_width * 0.24);
            let cell_pref = (full_w + CELL_PAD_X * 2.0 + 6.0)
                .clamp(cell_min, available_width * 0.65);
            min_w[col] = min_w[col].max(cell_min);
            pref_w[col] = pref_w[col].max(cell_pref);
        }
    }

    let min_sum: f32 = min_w.iter().sum();
    if min_sum >= available_width {
        let scale = available_width / min_sum;
        return min_w.into_iter().map(|w| w * scale).collect();
    }
    let pref_sum: f32 = pref_w.iter().sum();
    if pref_sum <= available_width {
        // Distribute leftover space softly up to full width if narrow, or keep compact.
        let extra = (available_width - pref_sum) / cols as f32;
        return pref_w.into_iter().map(|w| w + extra).collect();
    }
    let remaining = available_width - min_sum;
    let needs: Vec<f32> = pref_w
        .iter()
        .zip(&min_w)
        .map(|(p, m)| (p - m).max(0.0))
        .collect();
    let total_need: f32 = needs.iter().sum();
    if total_need <= f32::EPSILON {
        let extra = remaining / cols as f32;
        return min_w.into_iter().map(|w| w + extra).collect();
    }
    min_w
        .into_iter()
        .zip(needs)
        .map(|(m, need)| m + remaining * need / total_need)
        .collect()
}

struct RenderedRow {
    cell_lines: Vec<Vec<String>>,
    height: f32,
    is_banner: bool,
}

fn layout_row(row: &RowGrid, col_widths: &[f32], table_width: f32) -> RenderedRow {
    if row.is_banner {
        let lines = wrap_cell_text(
            &row.cells[0].text,
            table_width - CELL_PAD_X * 2.0,
            BANNER_FONT_SIZE,
        );
        let height = (lines.len() as f32 * (BANNER_FONT_SIZE + 3.5) + CELL_PAD_Y * 2.0).max(22.0);
        return RenderedRow {
            cell_lines: vec![lines],
            height,
            is_banner: true,
        };
    }
    let mut cell_lines = Vec::with_capacity(col_widths.len());
    let mut max_lines = 1usize;
    for (col, width) in col_widths.iter().enumerate() {
        let text = row.cells.get(col).map(|c| c.text.as_str()).unwrap_or("");
        let lines = wrap_cell_text(text, (*width - CELL_PAD_X * 2.0).max(16.0), CELL_FONT_SIZE);
        max_lines = max_lines.max(lines.len());
        cell_lines.push(lines);
    }
    let height = (max_lines as f32 * LINE_HEIGHT + CELL_PAD_Y * 2.0).max(18.0);
    RenderedRow {
        cell_lines,
        height,
        is_banner: false,
    }
}

fn draw_sheet_header(page: &mut lo_core::PdfPage, title: &str, page_num: usize) -> f32 {
    let label = if page_num == 1 {
        title.to_string()
    } else {
        format!("{title} (cont.)")
    };
    let title_y = PAGE_H - MARGIN_TOP - 12.0;
    page.text_rgb(
        MARGIN_X,
        title_y,
        12.5,
        PdfFont::HelveticaBold,
        &label,
        0.12,
        0.18,
        0.30,
    );
    title_y - 10.0
}

fn draw_row(
    page: &mut lo_core::PdfPage,
    top_y: f32,
    col_widths: &[f32],
    table_width: f32,
    row: &RowGrid,
    layout: &RenderedRow,
    is_header: bool,
    zebra: bool,
) -> f32 {
    let bottom_y = top_y - layout.height;
    if layout.is_banner {
        page.rect_fill_stroke_rgb(
            MARGIN_X,
            bottom_y,
            table_width,
            layout.height,
            (0.93, 0.95, 0.98),
            (0.74, 0.78, 0.84),
        );
        let mut line_y = top_y - CELL_PAD_Y - BANNER_FONT_SIZE;
        for line in &layout.cell_lines[0] {
            if !line.is_empty() {
                page.text_rgb(
                    MARGIN_X + CELL_PAD_X,
                    line_y,
                    BANNER_FONT_SIZE,
                    PdfFont::HelveticaBold,
                    line,
                    0.10,
                    0.15,
                    0.26,
                );
            }
            line_y -= BANNER_FONT_SIZE + 3.5;
        }
        return bottom_y;
    }

    let mut x = MARGIN_X;
    for (col, &width) in col_widths.iter().enumerate() {
        if is_header {
            page.rect_fill_rgb(x, bottom_y, width, layout.height, 0.14, 0.21, 0.34);
        } else if zebra {
            page.rect_fill_rgb(x, bottom_y, width, layout.height, 0.965, 0.972, 0.984);
        }
        page.rect_stroke_rgb(x, bottom_y, width, layout.height, 0.76, 0.79, 0.84);

        let is_numeric = row.cells.get(col).map(|c| c.numeric).unwrap_or(false);
        let font = if is_header {
            PdfFont::HelveticaBold
        } else {
            PdfFont::Helvetica
        };
        let (r, g, b) = if is_header {
            (1.0, 1.0, 1.0)
        } else {
            (0.10, 0.10, 0.10)
        };
        let mut line_y = top_y - CELL_PAD_Y - CELL_FONT_SIZE;
        if let Some(lines) = layout.cell_lines.get(col) {
            for line in lines {
                if !line.is_empty() {
                    let text_x = if is_numeric && !is_header {
                        let w = approx_text_width(line, CELL_FONT_SIZE);
                        (x + width - CELL_PAD_X - w).max(x + CELL_PAD_X)
                    } else {
                        x + CELL_PAD_X
                    };
                    page.text_rgb(text_x, line_y, CELL_FONT_SIZE, font, line, r, g, b);
                }
                line_y -= LINE_HEIGHT;
            }
        }
        x += width;
    }
    bottom_y
}

/// Render the workbook to PDF bytes.
///
/// # Panics
///
/// Panics if the workbook contains Unicode text that no installed font can
/// preserve. Prefer [`try_to_pdf`] or [`crate::save_as`] when handling
/// untrusted or arbitrary documents.
pub fn to_pdf(workbook: &Workbook) -> Vec<u8> {
    try_to_pdf(workbook)
        .expect("PDF text contains Unicode that no installed font can preserve")
}

/// Fallible PDF export used by conversion APIs that must reject Unicode text
/// when no installed font can preserve every character.
pub fn try_to_pdf(workbook: &Workbook) -> Result<Vec<u8>> {
    let mut pdf = PdfDocument::new();
    let available_width = PAGE_W - MARGIN_X * 2.0;

    if workbook.sheets.is_empty() {
        let p = pdf.add_page(PAGE_W, PAGE_H);
        let page = pdf.page_mut(p)?;
        draw_sheet_header(page, "Sheet1", 1);
        return pdf.try_finish();
    }

    for sheet in &workbook.sheets {
        let (rows, cols, header_idx) = build_sheet_grid(sheet);
        let col_widths = compute_column_widths(&rows, cols, available_width);
        let table_width: f32 = col_widths.iter().sum();
        let layouts: Vec<RenderedRow> = rows
            .iter()
            .map(|r| layout_row(r, &col_widths, table_width))
            .collect();

        let mut sheet_page_num = 1usize;
        let mut page_index = pdf.add_page(PAGE_W, PAGE_H);
        let mut y = draw_sheet_header(pdf.page_mut(page_index)?, &sheet.name, sheet_page_num);

        let mut data_row_counter = 0usize;
        for (row_idx, (row, layout)) in rows.iter().zip(layouts.iter()).enumerate() {
            let is_header = header_idx == Some(row_idx);
            if y - layout.height < MARGIN_BOTTOM && y < PAGE_H - MARGIN_TOP - 30.0 {
                sheet_page_num += 1;
                page_index = pdf.add_page(PAGE_W, PAGE_H);
                y = draw_sheet_header(pdf.page_mut(page_index)?, &sheet.name, sheet_page_num);
                if let Some(h_idx) = header_idx {
                    if row_idx > h_idx {
                        y = draw_row(
                            pdf.page_mut(page_index)?,
                            y,
                            &col_widths,
                            table_width,
                            &rows[h_idx],
                            &layouts[h_idx],
                            true,
                            false,
                        );
                    }
                }
            }
            let zebra = !is_header && !row.is_banner && data_row_counter % 2 == 1;
            if !is_header && !row.is_banner {
                data_row_counter += 1;
            }
            y = draw_row(
                pdf.page_mut(page_index)?,
                y,
                &col_widths,
                table_width,
                row,
                layout,
                is_header,
                zebra,
            );
        }
    }

    pdf.try_finish()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn multi_page_calc_pdf_paginates_and_wraps_long_cells() {
        let mut wb = Workbook::new("Report");
        let sheet = wb.sheet_mut(0).unwrap();
        sheet.name = "Ledger".to_string();
        sheet.set(CellAddr::new(0, 0), CellValue::Text("ID".to_string()));
        sheet.set(CellAddr::new(0, 1), CellValue::Text("Description".to_string()));
        sheet.set(CellAddr::new(0, 2), CellValue::Text("Amount".to_string()));
        for row in 1..=60 {
            sheet.set(CellAddr::new(row, 0), CellValue::Number(row as f64));
            sheet.set(
                CellAddr::new(row, 1),
                CellValue::Text(format!(
                    "Detailed line item number {row} with enough descriptive words to verify wrapping inside the column width"
                )),
            );
            sheet.set(CellAddr::new(row, 2), CellValue::Number(row as f64 * 12.5));
        }
        let pdf = try_to_pdf(&wb).expect("tabular pdf");
        let parsed = lo_core::parse_pdf(&pdf).expect("parse pdf");
        assert!(parsed.pages.len() >= 2, "expected multiple pages for 60 rows, got {}", parsed.pages.len());
        let text = parsed.extract_text();
        assert!(text.contains("Ledger"));
        assert!(text.contains("Ledger (cont.)"));
        assert!(text.contains("line item number 60"));
        assert!(text.contains("750"));
    }
}
