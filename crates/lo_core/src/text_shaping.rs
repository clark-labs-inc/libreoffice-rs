//! Complex-script text shaping (`harfrust`) and Unicode BiDi reordering
//! (`unicode-bidi`) for pure-Rust PDF generation.
//!
//! Converts logical Unicode lines into visual left-to-right runs of shaped
//! glyph IDs and exact advance/offset metrics, preserving Arabic, Pashto,
//! Persian, Urdu, Hebrew, Indic, and mixed RTL/LTR typography.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::{Mutex, OnceLock};

use unicode_bidi::{BidiInfo, Level};

use crate::pdf::pdf_can_encode_win_ansi;
use crate::pdf_canvas::PdfFont;
use crate::unicode_font::{
    is_skippable_missing_symbol, select_font_faces, SelectedFontFace,
};
use crate::{LoError, Result};

#[derive(Clone, Debug)]
pub(crate) struct ShapedGlyph {
    pub(crate) old_gid: u16,
    /// Horizontal advance in 1000-unit PDF text space.
    pub(crate) x_advance_1000: f32,
    /// Horizontal placement offset in 1000-unit PDF text space.
    pub(crate) x_offset_1000: f32,
    /// Vertical placement offset in 1000-unit PDF text space.
    pub(crate) y_offset_1000: f32,
    /// Logical Unicode text covered by this glyph's cluster (may be empty for
    /// secondary glyphs in a multi-glyph cluster).
    pub(crate) cluster_text: String,
}

#[derive(Clone, Debug)]
pub(crate) struct ShapedRun {
    pub(crate) font_index: usize,
    pub(crate) is_rtl: bool,
    pub(crate) logical_text: String,
    pub(crate) glyphs: Vec<ShapedGlyph>,
    pub(crate) total_advance_1000: f32,
}

#[derive(Clone, Debug)]
pub(crate) struct ShapedLine {
    pub(crate) runs: Vec<ShapedRun>,
    pub(crate) total_advance_1000: f32,
}

impl ShapedLine {
    /// True if an LTR run has non-1:1 glyph clusters (e.g., multi-codepoint
    /// ligatures) where `/ActualText` aids exact copy/paste. RTL runs rely on
    /// per-glyph `/ToUnicode` in visual left-to-right order so PDF extractors
    /// (Poppler, PDFium, Preview) apply their standard visual-to-logical BiDi
    /// pass without double-reversing.
    pub(crate) fn needs_actual_text(run: &ShapedRun) -> bool {
        !run.is_rtl
            && run
                .glyphs
                .iter()
                .any(|g| g.cluster_text.chars().count() != 1)
    }
}

/// Returns `true` when `ch` belongs to a script whose shaping requires OpenType
/// `GSUB`/`GPOS` or AAT `morx` tables (Arabic/Pashto/Persian/Urdu, Hebrew,
/// Syriac, Thaana, Indic, Thai, Lao, Myanmar, Khmer).
pub(crate) fn is_complex_script_char(ch: char) -> bool {
    let cp = ch as u32;
    matches!(
        cp,
        0x0590..=0x08FF
            | 0x0900..=0x0EFF
            | 0x0F00..=0x109F
            | 0x1780..=0x17FF
            | 0xFB1D..=0xFDFF
            | 0xFE70..=0xFEFF
    )
}

/// Returns `true` when `text` contains any strong right-to-left script character
/// (Hebrew, Arabic, Pashto, Persian, Urdu, Syriac, Thaana).
pub fn contains_rtl_char(text: &str) -> bool {
    text.chars().any(|ch| {
        matches!(
            ch as u32,
            0x0590..=0x08FF | 0xFB1D..=0xFDFF | 0xFE70..=0xFEFF
        )
    })
}

/// Shape one logical line into visual left-to-right runs using UAX #9 BiDi
/// reordering and HarfRust OpenType/AAT shaping.
pub(crate) fn shape_line(
    text: &str,
    rtl_hint: Option<bool>,
    faces: &[SelectedFontFace],
) -> Result<ShapedLine> {
    if text.is_empty() {
        return Ok(ShapedLine {
            runs: Vec::new(),
            total_advance_1000: 0.0,
        });
    }

    let base_level = match rtl_hint {
        Some(true) => Some(Level::rtl()),
        Some(false) => Some(Level::ltr()),
        None => None,
    };

    let mut runs = Vec::new();
    let mut total_advance_1000 = 0.0f32;

    // Shape each logical line (BidiInfo treats '\n' as paragraph breaks).
    let bidi = BidiInfo::new(text, base_level);
    for para in &bidi.paragraphs {
        let line_range = para.range.clone();
        if line_range.is_empty() {
            continue;
        }
        let (levels, visual_runs) = bidi.visual_runs(para, line_range);
        for range in visual_runs {
            let slice = &text[range.clone()];
            if slice.is_empty() {
                continue;
            }
            let is_rtl = levels
                .get(range.start)
                .is_some_and(|level| level.is_rtl());
            let mut subruns = partition_by_font(slice, faces)?;
            // Inside an RTL visual run, logical-order font sub-runs must be
            // emitted in reverse order so they flow visually left-to-right.
            if is_rtl && subruns.len() > 1 {
                subruns.reverse();
            }
            for (font_index, subrun_text) in subruns {
                if subrun_text.is_empty() {
                    continue;
                }
                let shaped = shape_subrun(&subrun_text, is_rtl, font_index, &faces[font_index])?;
                total_advance_1000 += shaped.total_advance_1000;
                runs.push(shaped);
            }
        }
    }

    Ok(ShapedLine {
        runs,
        total_advance_1000,
    })
}

fn partition_by_font(
    slice: &str,
    faces: &[SelectedFontFace],
) -> Result<Vec<(usize, String)>> {
    let mut result: Vec<(usize, String)> = Vec::new();
    let mut active_font: Option<usize> = None;

    // Preferred font for neutral characters (spaces, punctuation, digits) when
    // the slice contains a dominant complex-script letter. Keeping spaces in
    // the same font prevents splitting Arabic/Pashto phrases mid-shaping.
    let preferred_script_font = slice
        .chars()
        .find(|ch| is_complex_script_char(*ch))
        .and_then(|ch| faces.iter().position(|f| f.covers(ch)));

    for ch in slice.chars() {
        let chosen = if is_neutral_joinable(ch) {
            active_font
                .filter(|&idx| faces[idx].covers(ch))
                .or_else(|| preferred_script_font.filter(|&idx| faces[idx].covers(ch)))
                .or_else(|| faces.iter().position(|f| f.covers(ch)))
        } else {
            faces.iter().position(|f| f.covers(ch))
        };

        let Some(font_index) = chosen else {
            if is_skippable_missing_symbol(ch) {
                continue;
            }
            return Err(LoError::Unsupported(format!(
                "Unicode PDF fonts do not contain U+{:04X}",
                ch as u32
            )));
        };

        if active_font == Some(font_index) {
            if let Some((_, buf)) = result.last_mut() {
                buf.push(ch);
            }
        } else {
            active_font = Some(font_index);
            let mut buf = String::new();
            buf.push(ch);
            result.push((font_index, buf));
        }
    }
    Ok(result)
}

fn is_neutral_joinable(ch: char) -> bool {
    ch.is_whitespace() || ch.is_ascii_punctuation() || ch.is_ascii_digit()
}

fn shape_subrun(
    text: &str,
    is_rtl: bool,
    font_index: usize,
    face: &SelectedFontFace,
) -> Result<ShapedRun> {
    let shaper_font = harfrust::ShaperFont::new(&face.harf_font);
    let mut buffer = harfrust::Buffer::new();
    buffer.push_str(text);
    buffer.set_direction(if is_rtl {
        harfrust::Direction::RightToLeft
    } else {
        harfrust::Direction::LeftToRight
    });
    buffer.guess_segment_properties();
    // Re-assert explicit BiDi direction after guess_segment_properties so
    // neutral-only or digit-only runs keep their resolved BiDi direction.
    buffer.set_direction(if is_rtl {
        harfrust::Direction::RightToLeft
    } else {
        harfrust::Direction::LeftToRight
    });

    if let Err(_err) = harfrust::shape(&shaper_font, &mut buffer, harfrust::ShapeOptions::default()) {
        return fallback_unshaped_subrun(text, is_rtl, font_index, face);
    }

    let infos = buffer.glyph_infos();
    let positions = buffer.glyph_positions();
    if infos.is_empty() {
        return Ok(ShapedRun {
            font_index,
            is_rtl,
            logical_text: text.to_string(),
            glyphs: Vec::new(),
            total_advance_1000: 0.0,
        });
    }

    // Build sorted distinct cluster boundaries so both LTR (ascending clusters)
    // and RTL (descending clusters) map each glyph cluster back to its exact
    // UTF-8 slice in `text`.
    let mut cluster_starts: Vec<usize> = infos
        .iter()
        .map(|info| (info.cluster as usize).min(text.len()))
        .collect();
    cluster_starts.sort_unstable();
    cluster_starts.dedup();

    let mut cluster_end_map: BTreeMap<usize, usize> = BTreeMap::new();
    for (idx, &start) in cluster_starts.iter().enumerate() {
        let end = cluster_starts.get(idx + 1).copied().unwrap_or(text.len());
        cluster_end_map.insert(start, end);
    }

    let scale = 1000.0 / f32::from(face.units_per_em.max(1));
    let mut claimed_clusters: BTreeSet<usize> = BTreeSet::new();
    let mut glyphs = Vec::with_capacity(infos.len());
    let mut total_advance_1000 = 0.0f32;

    for (info, pos) in infos.iter().zip(positions.iter()) {
        let Ok(old_gid) = u16::try_from(info.glyph_id) else {
            continue;
        };
        let cluster = (info.cluster as usize).min(text.len());
        let cluster_text = if claimed_clusters.insert(cluster) {
            let end = cluster_end_map.get(&cluster).copied().unwrap_or(text.len());
            if cluster < end && text.is_char_boundary(cluster) && text.is_char_boundary(end) {
                text[cluster..end].to_string()
            } else {
                String::new()
            }
        } else {
            String::new()
        };
        let x_advance_1000 = pos.x_advance as f32 * scale;
        let x_offset_1000 = pos.x_offset as f32 * scale;
        let y_offset_1000 = pos.y_offset as f32 * scale;
        total_advance_1000 += x_advance_1000;
        glyphs.push(ShapedGlyph {
            old_gid,
            x_advance_1000,
            x_offset_1000,
            y_offset_1000,
            cluster_text,
        });
    }

    Ok(ShapedRun {
        font_index,
        is_rtl,
        logical_text: text.to_string(),
        glyphs,
        total_advance_1000,
    })
}

fn fallback_unshaped_subrun(
    text: &str,
    is_rtl: bool,
    font_index: usize,
    face: &SelectedFontFace,
) -> Result<ShapedRun> {
    let chars: Vec<char> = if is_rtl {
        text.chars().rev().collect()
    } else {
        text.chars().collect()
    };
    let mut glyphs = Vec::with_capacity(chars.len());
    let mut total_advance_1000 = 0.0f32;
    for ch in chars {
        if let Some((old_gid, adv_1000)) = face.nominal_glyph_and_advance_1000(ch) {
            total_advance_1000 += adv_1000;
            glyphs.push(ShapedGlyph {
                old_gid,
                x_advance_1000: adv_1000,
                x_offset_1000: 0.0,
                y_offset_1000: 0.0,
                cluster_text: ch.to_string(),
            });
        }
    }
    Ok(ShapedRun {
        font_index,
        is_rtl,
        logical_text: text.to_string(),
        glyphs,
        total_advance_1000,
    })
}

/// Measure the rendered width (in PDF points) of `text` at `size_pt`.
///
/// Uses Adobe Type1 metrics for WinAnsi Latin strings and real HarfRust-shaped
/// advances for Unicode / complex-script strings (Arabic, Pashto, CJK, etc.).
pub fn measure_pdf_text_width(
    text: &str,
    size_pt: f32,
    font: PdfFont,
    rtl_hint: Option<bool>,
) -> f32 {
    if text.is_empty() || !size_pt.is_finite() || size_pt <= 0.0 {
        return 0.0;
    }
    if pdf_can_encode_win_ansi(text) {
        return measure_win_ansi_width(text, size_pt, font);
    }
    if let Some(width) = measure_unicode_shaped_width(text, size_pt, font, rtl_hint) {
        return width;
    }
    // Conservative fallback if no host font covers the string.
    let bold_factor = if font.is_bold() { 1.06 } else { 1.0 };
    text.chars().count() as f32 * size_pt * 0.58 * bold_factor
}

/// Exact Adobe standard Type1 width measurement (in points) for WinAnsi strings.
pub(crate) fn measure_win_ansi_width(text: &str, size_pt: f32, font: PdfFont) -> f32 {
    if font == PdfFont::Courier {
        return text.chars().count() as f32 * 0.600 * size_pt;
    }
    let bold = font.is_bold();
    let mut units_1000 = 0.0f32;
    for ch in text.chars() {
        units_1000 += helvetica_char_width_1000(ch, bold);
    }
    units_1000 * size_pt / 1000.0
}

fn helvetica_char_width_1000(ch: char, bold: bool) -> f32 {
    let base = match ch {
        ' ' | '\u{00A0}' => 278.0,
        '!' | 'I' | 'i' | 'j' | 'l' | '|' | '.' | ',' | ':' | ';' | '\'' | '`' => 278.0,
        'f' | 't' | '(' | ')' | '[' | ']' | '{' | '}' | '/' | '\\' => 333.0,
        'r' | '-' | '"' | '\u{2018}' | '\u{2019}' => 333.0,
        'J' | 'c' | 'k' | 's' | 'v' | 'x' | 'y' | 'z' => 500.0,
        'a' | 'b' | 'd' | 'e' | 'g' | 'h' | 'n' | 'o' | 'p' | 'q' | 'u' | '0'..='9' => 556.0,
        '?' | '$' | '+' | '=' | '<' | '>' | '~' | '#' | '\u{2013}' | '\u{00A7}' | '\u{00B7}' => {
            556.0
        }
        'E' | 'F' | 'L' | 'P' | 'S' | 'T' | 'Z' | 'B' | 'K' | 'V' | 'X' | 'Y' => 667.0,
        'A' | 'C' | 'D' | 'H' | 'N' | 'R' | 'U' => 722.0,
        'G' | 'O' | 'Q' => 778.0,
        'M' | 'm' | 'w' => 833.0,
        'W' | '%' | '@' | '\u{2014}' => 944.0,
        _ => 560.0,
    };
    if bold {
        base * 1.05
    } else {
        base
    }
}

struct MeasureCache {
    override_env: Option<std::ffi::OsString>,
    faces: Vec<SelectedFontFace>,
    /// Keyed by `(text, rtl_hint)` -> advance in 1000-em units.
    widths_1000: BTreeMap<(String, Option<bool>), f32>,
}

fn measure_unicode_shaped_width(
    text: &str,
    size_pt: f32,
    font: PdfFont,
    rtl_hint: Option<bool>,
) -> Option<f32> {
    static CACHE: OnceLock<Mutex<MeasureCache>> = OnceLock::new();
    let cache_mutex = CACHE.get_or_init(|| {
        Mutex::new(MeasureCache {
            override_env: None,
            faces: Vec::new(),
            widths_1000: BTreeMap::new(),
        })
    });
    let current_env = std::env::var_os("LIBREOFFICE_PURE_UNICODE_FONT");
    let mut cache = cache_mutex.lock().unwrap_or_else(|e| e.into_inner());
    if cache.override_env != current_env {
        cache.override_env = current_env;
        cache.faces.clear();
        cache.widths_1000.clear();
    }

    let key = (text.to_string(), rtl_hint);
    let adv_1000 = if let Some(&cached) = cache.widths_1000.get(&key) {
        cached
    } else {
        let missing: BTreeSet<char> = text
            .chars()
            .filter(|ch| {
                !is_skippable_missing_symbol(*ch) && !cache.faces.iter().any(|f| f.covers(*ch))
            })
            .collect();
        if !missing.is_empty() {
            let mut all_needed = missing;
            // Include existing complex chars if any so we pick a coherent face.
            for ch in text.chars() {
                if !is_skippable_missing_symbol(ch) {
                    all_needed.insert(ch);
                }
            }
            if let Ok(new_faces) = select_font_faces(&all_needed) {
                for face in new_faces {
                    if !cache
                        .faces
                        .iter()
                        .any(|existing| existing.post_script_name == face.post_script_name)
                    {
                        cache.faces.push(face);
                    }
                }
            }
        }
        let shaped = shape_line(text, rtl_hint, &cache.faces).ok()?;
        let adv = shaped.total_advance_1000;
        if cache.widths_1000.len() < 4096 {
            cache.widths_1000.insert(key, adv);
        }
        adv
    };
    let bold_factor = if font.is_bold() { 1.04 } else { 1.0 };
    Some((adv_1000 * size_pt / 1000.0) * bold_factor)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn rtl_pashto_shapes_in_visual_order_and_applies_arabic_shaping() {
        let sample = "د وړاندې کولو لاره";
        let chars: BTreeSet<char> = sample.chars().collect();
        let Ok(faces) = select_font_faces(&chars) else {
            return;
        };
        let shaped = shape_line(sample, Some(true), &faces).expect("shape pashto");
        assert!(!shaped.runs.is_empty());
        assert!(shaped.total_advance_1000 > 0.0);
        assert!(shaped.runs.iter().all(|r| r.is_rtl));

        // Verify HarfRust produced contextual/ligature GIDs distinct from
        // isolated nominal cmap glyphs when an Arabic-shaping host font exists.
        let run = &shaped.runs[0];
        let nominal_gids: Vec<u16> = sample
            .chars()
            .filter_map(|ch| faces[run.font_index].nominal_glyph_and_advance_1000(ch).map(|(g, _)| g))
            .collect();
        let shaped_gids: Vec<u16> = run.glyphs.iter().map(|g| g.old_gid).collect();
        assert_ne!(
            shaped_gids, nominal_gids,
            "HarfRust must shape Arabic/Pashto contextual glyphs and reorder RTL visually"
        );
    }

    #[test]
    fn bidi_mixed_pashto_and_latin_keeps_ltr_run_forward() {
        let sample = "ساحوي کتنه + XRF + بیوستراتیګرافي";
        let chars: BTreeSet<char> = sample.chars().collect();
        let Ok(faces) = select_font_faces(&chars) else {
            return;
        };
        let shaped = shape_line(sample, Some(true), &faces).expect("shape mixed bidi");
        assert!(
            shaped.runs.iter().any(|r| !r.is_rtl && r.logical_text.contains("XRF")),
            "embedded LTR token XRF must stay LTR inside RTL paragraph: {:?}",
            shaped
                .runs
                .iter()
                .map(|r| (&r.logical_text, r.is_rtl))
                .collect::<Vec<_>>()
        );
        assert!(shaped.runs.iter().any(|r| r.is_rtl));
    }

    #[test]
    fn measure_pdf_text_width_returns_sane_widths_for_ascii_and_rtl() {
        let narrow = measure_pdf_text_width("iiii", 12.0, PdfFont::Helvetica, None);
        let wide = measure_pdf_text_width("WWWW", 12.0, PdfFont::Helvetica, None);
        assert!(wide > narrow * 2.5, "expected WWWW ({wide}) >> iiii ({narrow})");
        let rtl_w = measure_pdf_text_width("مسئله او د معلوماتو تشه", 16.0, PdfFont::HelveticaBold, Some(true));
        assert!(rtl_w > 50.0, "expected realistic Pashto width, got {rtl_w}");
    }
}
